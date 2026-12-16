/**
 * Glyph subsetting with the HarfBuzz subset module. Pure bytes in, pure bytes
 * out, so it runs the same way in the editing worker and under Node. Only the
 * characters of one edit are kept, which is what lets a Chinese replacement
 * stay a few kilobytes instead of embedding a whole CJK font.
 */

export type FontSubsetter = {
	/** Code points the font's own character map maps to a glyph. */
	readonly covered: ReadonlySet<number>;
	/**
	 * A font holding the given characters (plus the glyphs layout rules pull
	 * in), or `null` when the module refuses this font.
	 */
	subset(text: string): Uint8Array | null;
	dispose(): void;
};

type SubsetExports = {
	memory: { buffer: ArrayBuffer };
	_initialize?: () => void;
	malloc: (size: number) => number;
	free: (pointer: number) => void;
	hb_blob_create: (data: number, length: number, mode: number, user: number, destroy: number) => number;
	hb_blob_destroy: (blob: number) => void;
	hb_blob_get_data: (blob: number, length: number) => number;
	hb_blob_get_length: (blob: number) => number;
	hb_face_create: (blob: number, index: number) => number;
	hb_face_destroy: (face: number) => void;
	hb_face_reference_blob: (face: number) => number;
	hb_set_add: (set: number, value: number) => void;
	hb_subset_input_create_or_fail: () => number;
	hb_subset_input_destroy: (input: number) => void;
	hb_subset_input_unicode_set: (input: number) => number;
	hb_subset_input_set_flags: (input: number, flags: number) => void;
	hb_subset_or_fail: (face: number, input: number) => number;
};

const HB_MEMORY_MODE_WRITABLE = 2;
const HB_SUBSET_FLAGS_NOTDEF_OUTLINE = 0x40;
const HB_SUBSET_FLAGS_GLYPH_NAMES = 0x80;

function u16(bytes: Uint8Array, at: number): number {
	return at + 2 <= bytes.length ? ((bytes[at] ?? 0) << 8) | (bytes[at + 1] ?? 0) : Number.NaN;
}

function u32(bytes: Uint8Array, at: number): number {
	return at + 4 <= bytes.length
		? (((bytes[at] ?? 0) << 24) | ((bytes[at + 1] ?? 0) << 16) | ((bytes[at + 2] ?? 0) << 8) | (bytes[at + 3] ?? 0)) >>> 0
		: Number.NaN;
}

const SUBTABLE_FORMATS = new Set([4, 12]);

/**
 * Code points the font maps to a glyph, read from its character map table.
 * Reading the table directly keeps coverage checks independent of any
 * renderer's fallback behaviour. `null` when the bytes are not a font this
 * reader understands.
 */
export function coveredCodePoints(font: Uint8Array): Set<number> | null {
	if (font.length < 12) return null;
	const signature = u32(font, 0);
	let base = 0;
	if (signature === 0x74746366) {
		// A collection: read its first face.
		base = u32(font, 12);
	}
	if (![0x00010000, 0x4f54544f, 0x74727565].includes(u32(font, base))) return null;
	const tableCount = u16(font, base + 4);
	let cmap: number | null = null;
	for (let i = 0; i < tableCount; i++) {
		const record = base + 12 + i * 16;
		if (record + 16 > font.length) return null;
		if (String.fromCharCode(font[record] ?? 0, font[record + 1] ?? 0, font[record + 2] ?? 0, font[record + 3] ?? 0) === 'cmap') {
			cmap = u32(font, record + 8);
			break;
		}
	}
	if (cmap === null || cmap + 4 > font.length) return null;
	const covered = new Set<number>();
	const subtables = u16(font, cmap + 2);
	for (let i = 0; i < subtables; i++) {
		const record = cmap + 4 + i * 8;
		if (record + 8 > font.length) break;
		const platform = u16(font, record);
		const encoding = u16(font, record + 2);
		// Unicode and the Windows Unicode encodings; a symbol font's (3, 0) maps
		// private codes and says nothing about characters.
		if (platform !== 0 && !(platform === 3 && (encoding === 1 || encoding === 10))) continue;
		const at = cmap + u32(font, record + 4);
		const format = u16(font, at);
		if (!SUBTABLE_FORMATS.has(format)) continue;
		if (format === 4) readSegmented(font, at, covered);
		else readGrouped(font, at, covered);
	}
	return covered;
}

/** Format 4: contiguous segments of code points, used for the Basic Multilingual Plane. */
function readSegmented(font: Uint8Array, at: number, into: Set<number>): void {
	const segments = u16(font, at + 6) / 2;
	if (!(segments > 0) || at + 14 + segments * 8 > font.length) return;
	const ends = at + 14;
	const starts = ends + segments * 2 + 2;
	for (let i = 0; i < segments; i++) {
		const end = Math.min(u16(font, ends + i * 2), 0xfffe);
		const start = u16(font, starts + i * 2);
		for (let code = start; code <= end; code++) into.add(code);
	}
}

/** Format 12: groups mapped to consecutive glyphs, used beyond the Basic Multilingual Plane. */
function readGrouped(font: Uint8Array, at: number, into: Set<number>): void {
	const groups = u32(font, at + 12);
	if (at + 16 + groups * 12 > font.length) return;
	for (let i = 0; i < groups; i++) {
		const record = at + 16 + i * 12;
		const start = u32(font, record);
		const end = Math.min(u32(font, record + 4), start + 0x20000);
		for (let code = start; code <= end; code++) into.add(code);
	}
}

/**
 * Instantiates the subset module over one full font. The module and the font
 * stay resident until `dispose()`, so a series of edits reuses them.
 */
export async function createFontSubsetter(
	wasmBytes: Uint8Array,
	font: Uint8Array,
): Promise<FontSubsetter | null> {
	const covered = coveredCodePoints(font);
	if (!covered) return null;
	let instance: WebAssemblyInstance;
	try {
		const instantiated = await WebAssembly.instantiate(wasmBytes.slice(0).buffer);
		instance = instantiated.instance;
	} catch {
		return null;
	}
	const hb = instance.exports as unknown as SubsetExports;
	hb._initialize?.();
	if (typeof hb.hb_subset_or_fail !== 'function') return null;
	const heap = (): Uint8Array => new Uint8Array(hb.memory.buffer);
	const buffer = hb.malloc(font.length);
	if (!buffer) return null;
	heap().set(font, buffer);
	const blob = hb.hb_blob_create(buffer, font.length, HB_MEMORY_MODE_WRITABLE, 0, 0);
	const face = hb.hb_face_create(blob, 0);
	hb.hb_blob_destroy(blob);
	let disposed = !face;
	return {
		covered,
		subset(text: string): Uint8Array | null {
			if (disposed || face === 0) return null;
			const input = hb.hb_subset_input_create_or_fail();
			if (!input) return null;
			let subsetFace = 0;
			try {
				const unicodes = hb.hb_subset_input_unicode_set(input);
				for (const character of text) {
					const code = character.codePointAt(0);
					if (code !== undefined) hb.hb_set_add(unicodes, code);
				}
				hb.hb_subset_input_set_flags(input, HB_SUBSET_FLAGS_NOTDEF_OUTLINE | HB_SUBSET_FLAGS_GLYPH_NAMES);
				subsetFace = hb.hb_subset_or_fail(face, input);
				if (!subsetFace) return null;
				const result = hb.hb_face_reference_blob(subsetFace);
				const at = hb.hb_blob_get_data(result, 0);
				const length = hb.hb_blob_get_length(result);
				const out = length > 0 ? heap().slice(at, at + length) : null;
				hb.hb_blob_destroy(result);
				return out;
			} finally {
				hb.hb_subset_input_destroy(input);
				if (subsetFace) hb.hb_face_destroy(subsetFace);
			}
		},
		dispose(): void {
			if (disposed) return;
			disposed = true;
			if (face) hb.hb_face_destroy(face);
			hb.free(buffer);
		},
	};
}

type WebAssemblyInstance = { exports: Record<string, unknown> };
