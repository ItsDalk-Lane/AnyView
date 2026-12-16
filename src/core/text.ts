/**
 * Encoding and line-ending helpers. The editor model always uses LF internally
 * and keeps the original endings separately so saving never rewrites unrelated
 * lines.
 */

export type Encoding =
	| 'utf-8'
	| 'utf-8-bom'
	| 'utf-16le'
	| 'utf-16be'
	| 'gb18030'
	| 'big5'
	| 'utf-16le-nobom'
	| 'utf-16be-nobom';

export type DecodedText = {
	text: string;
	encoding: Encoding;
	/** Bytes of the original signature, kept separately from the text. */
	bom: Uint8Array;
	/** False when the runtime can only decode this encoding. */
	canEncode: boolean;
	/** True when the user must confirm before using the guess. */
	ambiguous: boolean;
};

const UTF8_LABELS = ['utf-8', 'utf8'];
const UTF16LE_LABELS = ['utf-16le', 'utf-16'];
const UTF16BE_LABELS = ['utf-16be'];
const OTHER_LABELS: Record<string, Encoding> = {
	gb18030: 'gb18030',
	gbk: 'gb18030',
	gb2312: 'gb18030',
	big5: 'big5',
};

function firstBytes(bytes: Uint8Array, count: number): Uint8Array {
	return bytes.subarray(0, Math.min(count, bytes.length));
}

function startsWith(bytes: Uint8Array, prefix: readonly number[]): boolean {
	if (bytes.length < prefix.length) return false;
	for (let i = 0; i < prefix.length; i++) {
		if (bytes[i] !== prefix[i]) return false;
	}
	return true;
}

export type DetectResult =
	| { kind: 'ok'; decoded: DecodedText }
	| { kind: 'unsupported'; reason: string; encoding?: Encoding }
	| { kind: 'unknown'; reason: string };

/**
 * Detects a text encoding. UTF-32 is refused before UTF-16 so its LE signature
 * is never mistaken for a UTF-16 file. Unknown encodings stay unknown and are
 * never silently replaced with question marks.
 */
export function detectText(bytes: Uint8Array, requested?: string): DetectResult {
	const head = firstBytes(bytes, 4);
	if (startsWith(head, [0x00, 0x00, 0xfe, 0xff]) || startsWith(head, [0xff, 0xfe, 0x00, 0x00])) {
		return { kind: 'unsupported', reason: 'UTF-32 暂不支持，请先另存为 UTF-8', encoding: 'utf-8' };
	}
	let encoding: Encoding | null = null;
	let bomLength = 0;
	if (startsWith(head, [0xef, 0xbb, 0xbf])) {
		encoding = 'utf-8-bom';
		bomLength = 3;
	} else if (startsWith(head, [0xff, 0xfe])) {
		encoding = 'utf-16le';
		bomLength = 2;
	} else if (startsWith(head, [0xfe, 0xff])) {
		encoding = 'utf-16be';
		bomLength = 2;
	}
	if (requested) {
		const label = requested.toLowerCase();
		if (UTF8_LABELS.includes(label)) {
			encoding = encoding === 'utf-8-bom' ? encoding : 'utf-8';
			bomLength = encoding === 'utf-8-bom' ? 3 : 0;
		} else if (UTF16LE_LABELS.includes(label)) {
			if (encoding !== 'utf-16le') {
				encoding = 'utf-16le-nobom';
				bomLength = 0;
			}
		} else if (UTF16BE_LABELS.includes(label)) {
			if (encoding !== 'utf-16be') {
				encoding = 'utf-16be-nobom';
				bomLength = 0;
			}
		} else if (label in OTHER_LABELS) {
			encoding = OTHER_LABELS[label]!;
			bomLength = 0;
		} else {
			return { kind: 'unknown', reason: `无法识别的编码：${requested}` };
		}
	}
	const body = bytes.subarray(bomLength);
	const bom = bytes.slice(0, bomLength);
	const strict = (label: string, fatal: boolean) => new TextDecoder(label, { fatal });
	try {
		if (!encoding) {
			// No signature: strict UTF-8 is the only safe default.
			const text = strict('utf-8', true).decode(body);
			return {
				kind: 'ok',
				decoded: { text, encoding: 'utf-8', bom: new Uint8Array(0), canEncode: true, ambiguous: false },
			};
		}
		if (encoding === 'utf-8' || encoding === 'utf-8-bom') {
			const text = strict('utf-8', true).decode(body);
			return {
				kind: 'ok',
				decoded: { text, encoding, bom, canEncode: true, ambiguous: false },
			};
		}
		if (encoding === 'utf-16le' || encoding === 'utf-16le-nobom') {
			const text = strict('utf-16le', true).decode(body);
			return {
				kind: 'ok',
				decoded: { text, encoding, bom, canEncode: true, ambiguous: encoding === 'utf-16le-nobom' },
			};
		}
		if (encoding === 'utf-16be' || encoding === 'utf-16be-nobom') {
			const text = strict('utf-16be', true).decode(body);
			return {
				kind: 'ok',
				decoded: { text, encoding, bom, canEncode: true, ambiguous: encoding === 'utf-16be-nobom' },
			};
		}
		const text = strict(encoding === 'big5' ? 'big5' : 'gb18030', true).decode(body);
		return {
			kind: 'ok',
			decoded: { text, encoding, bom: new Uint8Array(0), canEncode: false, ambiguous: false },
		};
	} catch {
		return { kind: 'unknown', reason: '按当前编码无法解码，请选择其他编码' };
	}
}

/**
 * The encodings a user may choose for a file that is text, each with what it is
 * called. The empty one is what is made out of the bytes: a signature, strict
 * UTF-8, and then a guess among the two below it.
 */
export const CHOOSABLE_ENCODINGS: ReadonlyArray<readonly [string, string]> = [
	['', '自动检测'],
	['utf-8', 'UTF-8'],
	['utf-16le', 'UTF-16 LE'],
	['utf-16be', 'UTF-16 BE'],
	['gb18030', 'GB18030'],
	['big5', 'Big5'],
];

/** Heuristic used only to suggest an encoding; callers must get confirmation. */
export function guessLegacyEncoding(bytes: Uint8Array): Encoding | null {
	for (const candidate of ['gb18030', 'big5'] as const) {
		try {
			new TextDecoder(candidate, { fatal: true }).decode(bytes);
			return candidate;
		} catch {
			// Try the next candidate.
		}
	}
	return null;
}

export type EncodeResult =
	| { ok: true; bytes: Uint8Array }
	| { ok: false; reason: string };

function hasLoneSurrogate(text: string): boolean {
	for (let i = 0; i < text.length; i++) {
		const code = text.charCodeAt(i);
		if (code >= 0xd800 && code <= 0xdbff) {
			const next = text.charCodeAt(i + 1);
			if (!(next >= 0xdc00 && next <= 0xdfff)) return true;
			i++;
		} else if (code >= 0xdc00 && code <= 0xdfff) {
			return true;
		}
	}
	return false;
}

export function encodeText(text: string, encoding: Encoding, originalBom?: Uint8Array): EncodeResult {
	if (encoding === 'gb18030' || encoding === 'big5') {
		return { ok: false, reason: '当前编码只能读取，可另存为 UTF-8 副本' };
	}
	if (encoding === 'utf-8' || encoding === 'utf-8-bom') {
		const body = new TextEncoder().encode(text);
		if (encoding === 'utf-8') return { ok: true, bytes: body };
		const bytes = new Uint8Array(body.length + 3);
		bytes.set(originalBom?.length === 3 ? originalBom : Uint8Array.of(0xef, 0xbb, 0xbf));
		bytes.set(body, 3);
		return { ok: true, bytes };
	}
	const littleEndian = encoding === 'utf-16le' || encoding === 'utf-16le-nobom';
	const withBom = encoding === 'utf-16le' || encoding === 'utf-16be';
	if (hasLoneSurrogate(text)) {
		return { ok: false, reason: '文本包含孤立代理项，无法安全写成 UTF-16' };
	}
	const bytes = new Uint8Array(text.length * 2 + (withBom ? 2 : 0));
	const view = new DataView(bytes.buffer);
	let offset = 0;
	if (withBom) {
		if (originalBom?.length === 2) bytes.set(originalBom);
		else if (littleEndian) { bytes[0] = 0xff; bytes[1] = 0xfe; }
		else { bytes[0] = 0xfe; bytes[1] = 0xff; }
		offset = 2;
	}
	for (let i = 0; i < text.length; i++) {
		if (littleEndian) view.setUint16(offset, text.charCodeAt(i), true);
		else view.setUint16(offset, text.charCodeAt(i), false);
		offset += 2;
	}
	return { ok: true, bytes };
}

export type LineSplit = {
	lines: string[];
	/** One ending for every newline; the last line never has an ending. */
	endings: string[];
	display: string;
};

export const NEWLINE = /\r\n|\n|\r/g;

export function splitLines(raw: string): LineSplit {
	const endings = raw.match(NEWLINE) ?? [];
	const lines = raw.split(NEWLINE);
	return { lines, endings, display: lines.join('\n') };
}

export function endingsOf(text: string): string[] {
	return text.match(NEWLINE) ?? [];
}

/** Most frequent ending; ties keep the first seen; empty input yields LF. */
export function dominantEnding(endings: readonly string[]): string {
	if (endings.length === 0) return '\n';
	const counts = new Map<string, number>();
	let best = endings[0]!;
	let bestCount = 0;
	for (const ending of endings) {
		const count = (counts.get(ending) ?? 0) + 1;
		counts.set(ending, count);
		if (count > bestCount) {
			best = ending;
			bestCount = count;
		}
	}
	return best;
}

function nearestEnding(
	position: number,
	oldText: string,
	oldEndings: readonly string[],
	shiftAfter: number,
	insertLength: number,
	fallback: string,
): string {
	const newlinePositions: Array<{ pos: number; ending: string }> = [];
	let index = 0;
	for (let i = 0; i < oldText.length; i++) {
		if (oldText.charCodeAt(i) === 10) {
			const ending = oldEndings[index];
			if (ending) newlinePositions.push({ pos: i, ending });
			index++;
		}
	}
	let best = fallback;
	let bestDistance = Number.POSITIVE_INFINITY;
	for (const item of newlinePositions) {
		let mapped = item.pos < position ? item.pos : item.pos + shiftAfter;
		if (mapped === position && insertLength === 0) mapped -= 1;
		const distance = Math.abs(mapped - position);
		if (distance < bestDistance) {
			best = item.ending;
			bestDistance = distance;
		}
	}
	return best;
}

/**
 * Maps line endings from an old string to a new string after one replacement.
 * Retained prefix/suffix newlines keep their exact original markers; inserted
 * newlines borrow from the nearest original marker, then from the majority.
 */
export function mapLineEndings(
	oldText: string,
	oldEndings: readonly string[],
	newText: string,
): string[] {
	if (oldText === newText) return [...oldEndings];
	let prefix = 0;
	const maxPrefix = Math.min(oldText.length, newText.length);
	while (prefix < maxPrefix && oldText[prefix] === newText[prefix]) prefix++;
	let suffix = 0;
	const maxSuffix = Math.min(oldText.length - prefix, newText.length - prefix);
	while (
		suffix < maxSuffix &&
		oldText[oldText.length - 1 - suffix] === newText[newText.length - 1 - suffix]
	) {
		suffix++;
	}
	const oldStart = prefix;
	const oldEnd = oldText.length - suffix;
	const inserted = newText.slice(prefix, newText.length - suffix);
	const delta = inserted.length - (oldEnd - oldStart);
	const fallback = dominantEnding(oldEndings);
	const result: string[] = [];
	let oldIndex = 0;
	for (let i = 0; i < oldText.length; i++) {
		if (oldText.charCodeAt(i) !== 10) continue;
		const original = oldEndings[oldIndex];
		oldIndex++;
		if (i < oldStart) result.push(original ?? fallback);
	}
	for (let i = 0; i < inserted.length; i++) {
		if (inserted.charCodeAt(i) !== 10) continue;
		const position = oldStart + i;
		result.push(nearestEnding(position, oldText, oldEndings, delta, inserted.length, fallback));
	}
	oldIndex = 0;
	for (let i = 0; i < oldText.length; i++) {
		if (oldText.charCodeAt(i) !== 10) continue;
		const original = oldEndings[oldIndex];
		oldIndex++;
		if (i >= oldEnd) result.push(original ?? fallback);
	}
	// Reorder: prefix, inserted, suffix must follow the new text order, which
	// the loops above already produce because prefix newlines come first.
	const newlineCount = newText.length - newText.replace(/\n/g, '').length;
	if (result.length > newlineCount) result.length = newlineCount;
	while (result.length < newlineCount) result.push(fallback);
	return result;
}

/** Rebuilds the file text from the LF display form and its ending markers. */
export function joinDisplay(display: string, endings: readonly string[]): string {
	const lines = display.split('\n');
	let result = '';
	for (let i = 0; i < lines.length; i++) {
		result += lines[i]!;
		if (i < lines.length - 1) {
			result += endings[i] ?? dominantEnding(endings);
		}
	}
	return result;
}

export function countNewlines(text: string): number {
	let count = 0;
	for (let i = 0; i < text.length; i++) {
		if (text.charCodeAt(i) === 10) count++;
	}
	return count;
}

/** True when a file is mostly NULs after decoding; such files must not auto-save. */
export function looksBinary(text: string): boolean {
	if (text.length === 0) return false;
	let nul = 0;
	for (let i = 0; i < text.length; i++) {
		if (text.charCodeAt(i) === 0) nul++;
	}
	return nul / text.length > 0.1;
}

export function encodingLabel(encoding: Encoding): string {
	switch (encoding) {
		case 'utf-8': return 'UTF-8';
		case 'utf-8-bom': return 'UTF-8 BOM';
		case 'utf-16le': return 'UTF-16 LE';
		case 'utf-16be': return 'UTF-16 BE';
		case 'utf-16le-nobom': return 'UTF-16 LE（无标记）';
		case 'utf-16be-nobom': return 'UTF-16 BE（无标记）';
		case 'gb18030': return 'GB18030（只读）';
		case 'big5': return 'Big5（只读）';
	}
}
