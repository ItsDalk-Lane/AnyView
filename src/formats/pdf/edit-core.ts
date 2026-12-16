/**
 * Low-level rewriting of existing page content with PDFium. It runs inside the
 * dedicated editing worker (and directly under Node in tests); nothing here
 * touches the DOM or the high-level engine.
 *
 * Call shapes below were established by running each function against the
 * shipped build. Several differ from the upstream headers, and the unit tests
 * pin every one of them to an independently read-back result:
 *   FPDFPageObj_GetMatrix / SetMatrix         take a pointer to six floats
 *   FPDFTextObj_GetText(obj, textPage, buffer, length)
 *   FPDFPage_RemoveObject(page, object)       takes the object, not its index
 *   FPDFImageObj_SetBitmap(pages*, count, object, bitmap)
 */
import type { WrappedPdfiumModule } from '@embedpdf/pdfium';
import type { FontSubsetter } from './font-subset';

export type Pdfium = WrappedPdfiumModule;
type Heap = WrappedPdfiumModule['pdfium'] & { HEAPU8: Uint8Array };

export type PdfEditCode =
	| 'target-changed'
	| 'glyph-missing'
	| 'encoding-unverified'
	| 'clipped-object'
	| 'out-of-page'
	| 'overlaps-object'
	| 'unsupported'
	| 'verification-failed'
	| 'too-large'
	| 'engine-failed';

export class PdfEditError extends Error {
	constructor(
		readonly code: PdfEditCode,
		message: string,
		readonly detail?: unknown,
	) {
		super(message);
		this.name = 'PdfEditError';
	}
}

/** Corners in PDF page space: origin at the media box's bottom-left, y up, 1/72 inch. */
export type PdfBox = { left: number; bottom: number; right: number; top: number };
export type PdfMatrix = [number, number, number, number, number, number];
export type PdfColor = [number, number, number, number];
export type Raster = { width: number; height: number; rgba: Uint8Array | Uint8ClampedArray };

export type PdfObjectKind = 'text' | 'image' | 'path' | 'shading' | 'form' | 'unknown';

export type PdfObjectInfo = {
	/** Position in the page's drawing order at the time of reading. */
	index: number;
	kind: PdfObjectKind;
	bounds: PdfBox;
	matrix: PdfMatrix;
	/** The object sits inside a clipping path; its drawn area is not its bounds. */
	clipped: boolean;
	transparent: boolean;
	text: string | null;
	font: string | null;
	fontSize: number | null;
	embeddedFont: boolean;
	fill: PdfColor | null;
	image: { width: number; height: number } | null;
};

export type PdfPageFingerprint = {
	pageCount: number;
	media: PdfBox;
	crop: PdfBox;
	rotation: number;
	objectCount: number;
	annotationCount: number;
};

export type PdfPageInfo = PdfPageFingerprint & { index: number; objects: PdfObjectInfo[] };

/** What the user saw when they chose an object; a stale choice is refused. */
export type PdfObjectExpect = Pick<PdfObjectInfo, 'kind' | 'bounds' | 'matrix' | 'text' | 'font' | 'fontSize'>;

/** `object` is the index from the inspection the choice was made on. */
export type PdfEditOp =
	| { kind: 'replace-text'; object: number; expect: PdfObjectExpect; text: string }
	| { kind: 'insert-text'; origin: { x: number; y: number }; fontSize: number; color: [number, number, number]; text: string }
	| { kind: 'set-text-size'; object: number; expect: PdfObjectExpect; fontSize: number }
	| { kind: 'set-color'; object: number; expect: PdfObjectExpect; color: [number, number, number] }
	| { kind: 'move-object'; object: number; expect: PdfObjectExpect; dx: number; dy: number }
	| { kind: 'delete-object'; object: number; expect: PdfObjectExpect }
	| { kind: 'replace-image'; object: number; expect: PdfObjectExpect; raster: Raster; fit: 'contain' | 'cover' }
	| { kind: 'insert-image'; rect: PdfBox; raster: Raster; fit: 'contain' | 'cover'; index: number | null }
	| { kind: 'scale-image'; object: number; expect: PdfObjectExpect; factor: number }
	| { kind: 'rotate-image'; object: number; expect: PdfObjectExpect; degrees: number };

export type PdfEditResult = {
	bytes: Uint8Array;
	page: PdfPageInfo;
};

const OBJECT_PATH = 2;
const OBJECT_TEXT = 1;
const OBJECT_IMAGE = 3;
const BITMAP_BGRA = 4;
/** Largest pixel buffer accepted from the host, before any cropping. */
export const MAX_RASTER_PIXELS = 4096 * 4096;
const POSITION_TOLERANCE = 0.05;
const MATRIX_TOLERANCE = 0.0005;
/** Overlap smaller than this on either axis is touching, not covering. */
const OVERLAP_TOLERANCE = 0.75;

function round(value: number, digits = 3): number {
	const scale = 10 ** digits;
	return Math.round(value * scale) / scale;
}

function near(a: number, b: number, tolerance: number): boolean {
	return Math.abs(a - b) <= tolerance;
}

function sameBox(a: PdfBox, b: PdfBox): boolean {
	return near(a.left, b.left, POSITION_TOLERANCE) && near(a.bottom, b.bottom, POSITION_TOLERANCE)
		&& near(a.right, b.right, POSITION_TOLERANCE) && near(a.top, b.top, POSITION_TOLERANCE);
}

function sameMatrix(a: PdfMatrix, b: PdfMatrix): boolean {
	return a.every((value, i) => near(value, b[i] ?? 0, MATRIX_TOLERANCE));
}

export function matchesExpectation(info: PdfObjectInfo, expect: PdfObjectExpect): boolean {
	const sameSize = (info.fontSize === null && expect.fontSize === null)
		|| (info.fontSize !== null && expect.fontSize !== null && near(info.fontSize, expect.fontSize, 0.01));
	return info.kind === expect.kind
		&& sameBox(info.bounds, expect.bounds)
		&& sameMatrix(info.matrix, expect.matrix)
		&& info.text === expect.text
		&& info.font === expect.font
		&& sameSize;
}

/** The unit square of an object mapped through its matrix. */
export function matrixBounds(matrix: PdfMatrix): PdfBox {
	const xs: number[] = [];
	const ys: number[] = [];
	const corners: ReadonlyArray<readonly [number, number]> = [[0, 0], [1, 0], [0, 1], [1, 1]];
	for (const [x, y] of corners) {
		xs.push(matrix[0] * x + matrix[2] * y + matrix[4]);
		ys.push(matrix[1] * x + matrix[3] * y + matrix[5]);
	}
	return { left: Math.min(...xs), bottom: Math.min(...ys), right: Math.max(...xs), top: Math.max(...ys) };
}

export function translateMatrix(matrix: PdfMatrix, dx: number, dy: number): PdfMatrix {
	return [matrix[0], matrix[1], matrix[2], matrix[3], matrix[4] + dx, matrix[5] + dy];
}

/** Scales an object's placement about a pivot in page space without moving the pivot. */
export function scaleMatrixAbout(matrix: PdfMatrix, factor: number, cx: number, cy: number): PdfMatrix {
	return [
		matrix[0] * factor,
		matrix[1] * factor,
		matrix[2] * factor,
		matrix[3] * factor,
		cx + (matrix[4] - cx) * factor,
		cy + (matrix[5] - cy) * factor,
	];
}

/** Rotates an object's placement clockwise about a pivot in page space (y up). */
export function rotateMatrixAbout(matrix: PdfMatrix, degrees: number, cx: number, cy: number): PdfMatrix {
	const radians = (-degrees * Math.PI) / 180;
	const cos = Math.cos(radians);
	const sin = Math.sin(radians);
	const px = matrix[4] - cx;
	const py = matrix[5] - cy;
	return [
		matrix[0] * cos - matrix[1] * sin,
		matrix[0] * sin + matrix[1] * cos,
		matrix[2] * cos - matrix[3] * sin,
		matrix[2] * sin + matrix[3] * cos,
		cx + px * cos - py * sin,
		cy + px * sin + py * cos,
	];
}

export type Placement = {
	matrix: PdfMatrix;
	/** Source pixels to drop for a "fill the area" fit, as a centered rectangle. */
	crop: { x: number; y: number; width: number; height: number } | null;
};

/**
 * Places a pixel image into a page rectangle. `contain` shows the whole image
 * with margins; `cover` fills the rectangle by trimming the longer dimension
 * of the pixels themselves, so no clipping path is written to the page.
 */
export function placeRaster(
	raster: Pick<Raster, 'width' | 'height'>,
	rect: PdfBox,
	fit: 'contain' | 'cover',
): Placement {
	const rectWidth = rect.right - rect.left;
	const rectHeight = rect.top - rect.bottom;
	const ratio = raster.width / raster.height;
	if (fit === 'cover') {
		const cropRatio = rectWidth / rectHeight;
		let width = raster.width;
		let height = raster.height;
		if (ratio > cropRatio) width = Math.max(1, Math.round(height * cropRatio));
		else height = Math.max(1, Math.round(width / cropRatio));
		return {
			matrix: [rectWidth, 0, 0, rectHeight, rect.left, rect.bottom],
			crop: { x: (raster.width - width) / 2, y: (raster.height - height) / 2, width, height },
		};
	}
	const width = ratio > rectWidth / rectHeight ? rectWidth : rectHeight * ratio;
	const height = width / ratio;
	return {
		matrix: [width, 0, 0, height, rect.left + (rectWidth - width) / 2, rect.bottom + (rectHeight - height) / 2],
		crop: null,
	};
}

/** Copies the kept rows and columns of a raster; the crop may start between pixels. */
export function cropRaster(raster: Raster, crop: NonNullable<Placement['crop']>): Raster {
	const x0 = Math.max(0, Math.floor(crop.x));
	const y0 = Math.max(0, Math.floor(crop.y));
	const width = Math.min(raster.width - x0, Math.ceil(crop.width));
	const height = Math.min(raster.height - y0, Math.ceil(crop.height));
	if (width <= 0 || height <= 0) throw new PdfEditError('too-large', '裁剪后的图片没有像素');
	const out = new Uint8Array(width * height * 4);
	for (let y = 0; y < height; y++) {
		const from = ((y0 + y) * raster.width + x0) * 4;
		out.set(raster.rgba.subarray(from, from + width * 4), y * width * 4);
	}
	return { width, height, rgba: out };
}

function intersects(a: PdfBox, b: PdfBox): boolean {
	const width = Math.min(a.right, b.right) - Math.max(a.left, b.left);
	const height = Math.min(a.top, b.top) - Math.max(a.bottom, b.bottom);
	return width > OVERLAP_TOLERANCE && height > OVERLAP_TOLERANCE;
}

function inside(inner: PdfBox, outer: PdfBox): boolean {
	return inner.left >= outer.left - POSITION_TOLERANCE && inner.bottom >= outer.bottom - POSITION_TOLERANCE
		&& inner.right <= outer.right + POSITION_TOLERANCE && inner.top <= outer.top + POSITION_TOLERANCE;
}

function intersectBoxes(a: PdfBox, b: PdfBox): PdfBox {
	return {
		left: Math.max(a.left, b.left),
		bottom: Math.max(a.bottom, b.bottom),
		right: Math.min(a.right, b.right),
		top: Math.min(a.top, b.top),
	};
}

export function normalizeBox(box: PdfBox): PdfBox {
	return {
		left: Math.min(box.left, box.right),
		bottom: Math.min(box.bottom, box.top),
		right: Math.max(box.left, box.right),
		top: Math.max(box.bottom, box.top),
	};
}

/** Splits new text into stretches the original font can and cannot draw. */
export function splitRuns(text: string, covered: (code: number) => boolean): Array<{ text: string; covered: boolean }> {
	const runs: Array<{ text: string; covered: boolean }> = [];
	for (const character of text) {
		// Whitespace has no outline in any font; it is always "covered".
		const usable = /\s/.test(character) || covered(character.codePointAt(0) ?? 0);
		const last = runs[runs.length - 1];
		if (last && last.covered === usable) last.text += character;
		else runs.push({ text: character, covered: usable });
	}
	return runs;
}

function checkRaster(raster: Raster): void {
	const pixels = raster.width * raster.height;
	if (!(raster.width > 0 && raster.height > 0) || pixels > MAX_RASTER_PIXELS) {
		throw new PdfEditError('too-large', `图片尺寸 ${raster.width}×${raster.height} 超出允许范围`);
	}
	if (raster.rgba.length < pixels * 4) throw new PdfEditError('too-large', '图片像素数据不完整');
}

type Digest = string;
type PageState = {
	/** Object handles in drawing order; stable for the life of the session. */
	handles: number[];
	digests: Map<number, Digest>;
	objects: PdfObjectInfo[];
};

/** What one edit is allowed to do; anything else in the page must come back identical. */
type Outcome = {
	changed: number[];
	removed: number[];
	added: number[];
	/** Text each resulting object must read back as. */
	expectText: Map<number, string>;
};

/**
 * One open document. A session either answers `inspect()` or applies one
 * batch with `apply()`. A batch is verified as a whole before it is saved,
 * and any refusal discards the in-memory document, never the caller's bytes.
 */
export class PdfEditSession {
	private readonly mem: Heap;
	private readonly blocks: number[] = [];
	private doc = 0;
	private fullFont = 0;
	private readonly subsetFonts = new Map<string, number>();
	private readonly font: Uint8Array | null;
	private readonly subsetter: FontSubsetter | null;

	constructor(
		readonly pdfium: Pdfium,
		private readonly bytes: Uint8Array,
		font: Uint8Array | null,
		subsetter: FontSubsetter | null,
	) {
		this.mem = pdfium.pdfium;
		this.font = font;
		this.subsetter = subsetter;
	}

	private malloc(size: number, what: string): number {
		const pointer = this.mem.wasmExports.malloc(size);
		if (!pointer) throw new PdfEditError('engine-failed', `底层引擎内存不足：${what}`);
		this.blocks.push(pointer);
		return pointer;
	}

	private release(pointer: number): void {
		const at = this.blocks.lastIndexOf(pointer);
		if (at >= 0) this.blocks.splice(at, 1);
		this.mem.wasmExports.free(pointer);
	}

	private float(pointer: number): number {
		return this.mem.getValue(pointer, 'float');
	}

	private int(pointer: number): number {
		return this.mem.getValue(pointer, 'i32');
	}

	private must(value: unknown, what: string): asserts value {
		if (!value) throw new PdfEditError('engine-failed', `底层引擎拒绝了操作：${what}`);
	}

	open(): void {
		const source = this.malloc(this.bytes.length, '文档');
		new Uint8Array(this.mem.HEAPU8.buffer, source, this.bytes.length).set(this.bytes);
		this.doc = this.pdfium.FPDF_LoadMemDocument(source, this.bytes.length, '');
		if (!this.doc) throw new PdfEditError('engine-failed', '底层引擎无法打开这份文件');
	}

	close(): void {
		this.subsetFonts.clear();
		this.fullFont = 0;
		if (this.doc) {
			this.pdfium.FPDF_CloseDocument(this.doc);
			this.doc = 0;
		}
		for (const block of this.blocks.reverse()) this.mem.wasmExports.free(block);
		this.blocks.length = 0;
	}

	private readRawBox(page: number, media: boolean): PdfBox | null {
		const out = this.malloc(16, '页面范围');
		const ok = media
			? this.pdfium.FPDFPage_GetMediaBox(page, out, out + 4, out + 8, out + 12)
			: this.pdfium.FPDFPage_GetCropBox(page, out, out + 4, out + 8, out + 12);
		const box = normalizeBox({ left: this.float(out), bottom: this.float(out + 4), right: this.float(out + 8), top: this.float(out + 12) });
		this.release(out);
		return ok ? box : null;
	}

	private fingerprint(page: number): PdfPageFingerprint {
		const media = this.readRawBox(page, true) ?? { left: 0, bottom: 0, right: 0, top: 0 };
		const cropRaw = this.readRawBox(page, false);
		const crop = cropRaw && cropRaw.right > cropRaw.left && cropRaw.top > cropRaw.bottom
			? intersectBoxes(cropRaw, media)
			: media;
		// PDFium returns 0..3 for 0°/90°/180°/270° clockwise.
		const rawRotation = this.pdfium.FPDFPage_GetRotation(page);
		const rotation = (((rawRotation % 4) + 4) % 4) * 90;
		return {
			pageCount: this.pdfium.FPDF_GetPageCount(this.doc),
			media,
			crop,
			rotation,
			objectCount: this.pdfium.FPDFPage_CountObjects(page),
			annotationCount: this.pdfium.FPDFPage_GetAnnotCount(page),
		};
	}

	private readText(object: number, textPage: number): string {
		const capacity = 8192;
		const buffer = this.malloc(capacity * 2, '文字');
		this.pdfium.FPDFTextObj_GetText(object, textPage, buffer, capacity);
		const text = this.mem.UTF16ToString(buffer);
		this.release(buffer);
		return text;
	}

	private describe(object: number, index: number, textPage: number): PdfObjectInfo {
		const values = this.malloc(64, '对象属性');
		try {
			const type = this.pdfium.FPDFPageObj_GetType(object);
			const kind: PdfObjectKind = type === OBJECT_TEXT ? 'text'
				: type === OBJECT_IMAGE ? 'image'
					: type === OBJECT_PATH ? 'path'
						: type === 4 ? 'shading'
							: type === 5 ? 'form' : 'unknown';
			const info: PdfObjectInfo = {
				index,
				kind,
				bounds: { left: 0, bottom: 0, right: 0, top: 0 },
				matrix: [1, 0, 0, 1, 0, 0],
				clipped: false,
				transparent: this.pdfium.FPDFPageObj_HasTransparency(object),
				text: null,
				font: null,
				fontSize: null,
				embeddedFont: false,
				fill: null,
				image: null,
			};
			if (this.pdfium.FPDFPageObj_GetBounds(object, values, values + 4, values + 8, values + 12)) {
				info.bounds = normalizeBox({
					left: this.float(values),
					bottom: this.float(values + 4),
					right: this.float(values + 8),
					top: this.float(values + 12),
				});
			}
			this.pdfium.FPDFPageObj_GetMatrix(object, values + 16);
			info.matrix = [0, 4, 8, 12, 16, 20].map((offset) => this.float(values + 16 + offset)) as PdfMatrix;
			const clip = this.pdfium.FPDFPageObj_GetClipPath(object);
			info.clipped = clip !== 0 && this.pdfium.FPDFClipPath_CountPaths(clip) > 0;
			if (kind === 'text') {
				// The text page appends a separator space when a neighbouring object starts
				// far enough away; it is not part of the object and must not reach the user
				// or a comparison. Leading whitespace is real content and is kept.
				info.text = this.readText(object, textPage).replace(/\s+$/, '');
				const font = this.pdfium.FPDFTextObj_GetFont(object);
				if (font) {
					const name = this.malloc(256, '字体名');
					this.pdfium.FPDFFont_GetBaseFontName(font, name, 256);
					info.font = this.mem.UTF8ToString(name);
					this.release(name);
					info.embeddedFont = this.pdfium.FPDFFont_GetIsEmbedded(font) !== 0;
				}
				this.pdfium.FPDFTextObj_GetFontSize(object, values + 40);
				info.fontSize = round(this.float(values + 40), 3);
				if (this.pdfium.FPDFPageObj_GetFillColor(object, values, values + 4, values + 8, values + 12)) {
					info.fill = [this.int(values), this.int(values + 4), this.int(values + 8), this.int(values + 12)];
				}
			} else if (kind === 'image') {
				this.pdfium.FPDFImageObj_GetImagePixelSize(object, values, values + 4);
				info.image = { width: this.int(values), height: this.int(values + 4) };
			}
			return info;
		} finally {
			this.release(values);
		}
	}

	private digest(info: PdfObjectInfo): Digest {
		return JSON.stringify([
			info.kind,
			info.bounds.left.toFixed(2), info.bounds.bottom.toFixed(2), info.bounds.right.toFixed(2), info.bounds.top.toFixed(2),
			info.matrix.map((value) => value.toFixed(4)),
			info.transparent,
			info.text,
			info.font,
			info.fontSize,
			info.fill,
			info.image,
		]);
	}

	private state(page: number, textPage: number): PageState {
		const handles: number[] = [];
		const digests = new Map<number, Digest>();
		const objects: PdfObjectInfo[] = [];
		const count = this.pdfium.FPDFPage_CountObjects(page);
		for (let index = 0; index < count; index++) {
			const object = this.pdfium.FPDFPage_GetObject(page, index);
			this.must(object, '读取页面对象');
			const info = this.describe(object, index, textPage);
			handles.push(object);
			digests.set(object, this.digest(info));
			objects.push(info);
		}
		return { handles, digests, objects };
	}

	inspect(pageIndex: number): PdfPageInfo {
		const page = this.pdfium.FPDF_LoadPage(this.doc, pageIndex);
		this.must(page, '加载页面');
		try {
			const textPage = this.pdfium.FPDFText_LoadPage(page);
			this.must(textPage, '加载页面文字');
			try {
				return { ...this.fingerprint(page), index: pageIndex, objects: this.state(page, textPage).objects };
			} finally {
				this.pdfium.FPDFText_ClosePage(textPage);
			}
		} finally {
			this.pdfium.FPDF_ClosePage(page);
		}
	}

	private setText(object: number, text: string): void {
		const size = 2 * (text.length + 1);
		const pointer = this.malloc(size, '新文字');
		try {
			this.mem.stringToUTF16(text, pointer, size);
			this.must(this.pdfium.FPDFText_SetText(object, pointer), '写入文字');
		} finally {
			this.release(pointer);
		}
	}

	private setMatrix(object: number, matrix: PdfMatrix, image: boolean): void {
		if (image) {
			this.must(this.pdfium.FPDFImageObj_SetMatrix(object, matrix[0], matrix[1], matrix[2], matrix[3], matrix[4], matrix[5]), '设置图片位置');
			return;
		}
		const values = this.malloc(24, '对象位置');
		try {
			matrix.forEach((value, i) => this.mem.setValue(values + i * 4, value, 'float'));
			this.must(this.pdfium.FPDFPageObj_SetMatrix(object, values), '设置对象位置');
		} finally {
			this.release(values);
		}
	}

	/** Loads a font program as a CID font, which is what lets PDFium map any Unicode character. */
	private loadFont(bytes: Uint8Array): number {
		const pointer = this.malloc(bytes.length, '字体');
		new Uint8Array(this.mem.HEAPU8.buffer, pointer, bytes.length).set(bytes);
		// 'OTTO' is CFF outlines; the TrueType signatures are glyf outlines.
		const cff = bytes[0] === 0x4f && bytes[1] === 0x54 && bytes[2] === 0x54 && bytes[3] === 0x4f;
		const handle = this.pdfium.FPDFText_LoadFont(this.doc, pointer, bytes.length, cff ? 1 : 2, true);
		this.release(pointer);
		this.must(handle, '载入本地字体');
		return handle;
	}

	/** The local font cut down to the characters of `text`. */
	private fontFor(text: string): number {
		if (!this.font || !this.subsetter) throw new PdfEditError('glyph-missing', '没有可用的本地字体来绘制这些字符');
		const key = [...new Set(text)].sort().join('');
		const cached = this.subsetFonts.get(key);
		if (cached) return cached;
		const missing = [...key].filter((character) => !/\s/.test(character) && !this.subsetter!.covered.has(character.codePointAt(0) ?? 0));
		if (missing.length > 0) throw new PdfEditError('glyph-missing', `本地字体不含字符：${missing.join(' ')}`, missing);
		const small = this.subsetter.subset(text);
		const handle = this.loadFont(small ?? this.font);
		this.subsetFonts.set(key, handle);
		return handle;
	}

	private hasGlyph(font: number, code: number): boolean {
		return this.pdfium.FPDFFont_GetGlyphPath(font, code, 12) !== 0;
	}

	private advance(font: number, text: string, fontSize: number): number {
		const out = this.malloc(4, '字宽');
		let total = 0;
		try {
			for (const character of text) {
				if (this.pdfium.FPDFFont_GetGlyphWidth(font, character.codePointAt(0) ?? 0, fontSize, out)) {
					total += this.float(out);
				}
			}
		} finally {
			this.release(out);
		}
		return total;
	}

	private regenerate(page: number): void {
		this.must(this.pdfium.FPDFPage_GenerateContent(page), '重新生成页面内容');
	}

	private removeObject(page: number, object: number): void {
		this.must(this.pdfium.FPDFPage_RemoveObject(page, object), '移除旧对象');
		this.pdfium.FPDFPageObj_Destroy(object);
	}

	private createText(page: number, font: number, fontSize: number, text: string, matrix: PdfMatrix, color: PdfColor, at: number): number {
		const object = this.pdfium.FPDFPageObj_CreateTextObj(this.doc, font, fontSize);
		this.must(object, '新建文字对象');
		this.setText(object, text);
		this.setMatrix(object, matrix, false);
		this.must(this.pdfium.FPDFPageObj_SetFillColor(object, color[0], color[1], color[2], color[3]), '设置文字颜色');
		this.must(this.pdfium.FPDFPage_InsertObjectAtIndex(page, object, at), '插入文字对象');
		return object;
	}

	private objectWidth(object: number, fallback: number): number {
		const out = this.malloc(16, '对象宽度');
		try {
			if (this.pdfium.FPDFPageObj_GetBounds(object, out, out + 4, out + 8, out + 12)) {
				const span = Math.abs(this.float(out + 8) - this.float(out));
				if (span > 0) return span;
			}
			return fallback;
		} finally {
			this.release(out);
		}
	}

	/**
	 * Rewrites one text object as stretches: those the original font can draw
	 * stay in that font, the rest use the local font, laid out end to end
	 * along the original baseline and in the original drawing position.
	 */
	private rewriteText(page: number, target: PdfObjectInfo, at: number, text: string, fontSize: number, keepOriginal: boolean): Outcome {
		if (target.kind !== 'text' || target.text === null || target.fontSize === null) {
			throw new PdfEditError('unsupported', '只有文字对象可以改写文字');
		}
		if (text.length === 0) throw new PdfEditError('unsupported', '文字不能为空，请改用删除对象');
		if (target.clipped) throw new PdfEditError('clipped-object', '这段文字位于剪裁区域内，改写后可能被裁掉，已停止覆盖');
		const original = this.pdfium.FPDFPage_GetObject(page, at);
		const originalFont = this.pdfium.FPDFTextObj_GetFont(original);
		this.must(originalFont, '读取原字体');
		const runs = splitRuns(text, (code) => this.hasGlyph(originalFont, code));
		for (const run of runs) {
			if (!run.covered) this.fontFor(run.text);
		}
		const color = target.fill ?? [0, 0, 0, 255];
		const outcome: Outcome = { changed: [], removed: [], added: [], expectText: new Map() };
		const reuseOriginal = keepOriginal && (runs[0]?.covered ?? false);
		let offset = 0;
		let insertAt = at + (reuseOriginal ? 1 : 0);
		for (const [runIndex, run] of runs.entries()) {
			let font = originalFont;
			let placed: number;
			if (runIndex === 0 && reuseOriginal) {
				this.setText(original, run.text);
				outcome.changed.push(original);
				outcome.expectText.set(original, run.text);
				placed = original;
			} else {
				font = run.covered ? originalFont : this.fontFor(run.text);
				// Text space runs along the matrix's first column; move the start by the widths so far.
				placed = this.createText(page, font, fontSize, run.text, translateMatrix(target.matrix, offset * target.matrix[0], offset * target.matrix[1]), color, insertAt);
				outcome.added.push(placed);
				outcome.expectText.set(placed, run.text);
				insertAt++;
			}
			const measured = this.advance(font, run.text, fontSize);
			offset += measured > 0 ? measured : this.objectWidth(placed, fontSize * run.text.length * 0.6);
		}
		if (!reuseOriginal) {
			this.removeObject(page, original);
			outcome.removed.push(original);
		}
		return outcome;
	}

	private createImage(page: number, raster: Raster, placement: Placement, at: number | null): number {
		const object = this.pdfium.FPDFPageObj_NewImageObj(this.doc);
		this.must(object, '新建图片对象');
		const kept = placement.crop ? cropRaster(raster, placement.crop) : raster;
		const stride = kept.width * 4;
		const pixels = this.malloc(stride * kept.height, '图片像素');
		const target = new Uint8Array(this.mem.HEAPU8.buffer, pixels, stride * kept.height);
		const source = kept.rgba;
		// The engine wants BGRA; the host decoded RGBA.
		for (let i = 0; i < stride * kept.height; i += 4) {
			target[i] = source[i + 2] ?? 0;
			target[i + 1] = source[i + 1] ?? 0;
			target[i + 2] = source[i] ?? 0;
			target[i + 3] = source[i + 3] ?? 255;
		}
		const bitmap = this.pdfium.FPDFBitmap_CreateEx(kept.width, kept.height, BITMAP_BGRA, pixels, stride);
		this.must(bitmap, '创建位图');
		try {
			const pages = this.malloc(4, '页面数组');
			try {
				this.mem.setValue(pages, page, 'i32');
				this.must(this.pdfium.FPDFImageObj_SetBitmap(pages, 1, object, bitmap), '写入图片像素');
			} finally {
				this.release(pages);
			}
		} finally {
			this.pdfium.FPDFBitmap_Destroy(bitmap);
			this.release(pixels);
		}
		this.setMatrix(object, placement.matrix, true);
		if (at === null) this.pdfium.FPDFPage_InsertObject(page, object);
		else this.must(this.pdfium.FPDFPage_InsertObjectAtIndex(page, object, at), '插入图片对象');
		return object;
	}

	/** Carries out one edit and returns what it was allowed to change. */
	private applyOne(page: number, target: PdfObjectInfo | null, at: number, op: PdfEditOp): Outcome {
		switch (op.kind) {
			case 'replace-text':
				return this.rewriteText(page, target!, at, op.text, target!.fontSize ?? 12, true);
			case 'set-text-size':
				return this.rewriteText(page, target!, at, target!.text ?? '', op.fontSize, false);
			case 'insert-text': {
				if (op.text.length === 0) throw new PdfEditError('unsupported', '插入的文字不能为空');
				const font = this.fontFor(op.text);
				const index = this.pdfium.FPDFPage_CountObjects(page);
				const object = this.createText(page, font, op.fontSize, op.text, [1, 0, 0, 1, op.origin.x, op.origin.y], [...op.color, 255], index);
				return { changed: [], removed: [], added: [object], expectText: new Map([[object, op.text]]) };
			}
			case 'set-color': {
				const object = this.pdfium.FPDFPage_GetObject(page, at);
				if (target!.kind !== 'text') throw new PdfEditError('unsupported', '只能修改文字对象的颜色');
				this.must(this.pdfium.FPDFPageObj_SetFillColor(object, op.color[0], op.color[1], op.color[2], 255), '设置颜色');
				return { changed: [object], removed: [], added: [], expectText: new Map() };
			}
			case 'move-object': {
				if (target!.kind !== 'text' && target!.kind !== 'image') throw new PdfEditError('unsupported', '只能移动文字和图片对象');
				const object = this.pdfium.FPDFPage_GetObject(page, at);
				this.setMatrix(object, translateMatrix(target!.matrix, op.dx, op.dy), target!.kind === 'image');
				return { changed: [object], removed: [], added: [], expectText: new Map() };
			}
			case 'delete-object': {
				if (target!.kind !== 'text' && target!.kind !== 'image') throw new PdfEditError('unsupported', '只能删除文字和图片对象');
				const original = this.pdfium.FPDFPage_GetObject(page, at);
				this.removeObject(page, original);
				return { changed: [], removed: [original], added: [], expectText: new Map() };
			}
			case 'replace-image': {
				if (target!.kind !== 'image') throw new PdfEditError('unsupported', '只能替换图片对象');
				checkRaster(op.raster);
				const original = this.pdfium.FPDFPage_GetObject(page, at);
				const object = this.createImage(page, op.raster, placeRaster(op.raster, matrixBounds(target!.matrix), op.fit), at);
				this.removeObject(page, original);
				return { changed: [], removed: [original], added: [object], expectText: new Map() };
			}
			case 'insert-image': {
				checkRaster(op.raster);
				const object = this.createImage(page, op.raster, placeRaster(op.raster, normalizeBox(op.rect), op.fit), op.index);
				return { changed: [], removed: [], added: [object], expectText: new Map() };
			}
			case 'scale-image': {
				if (target!.kind !== 'image') throw new PdfEditError('unsupported', '只能缩放图片对象');
				if (!(op.factor > 0.05 && op.factor < 20)) throw new PdfEditError('too-large', '缩放倍数超出允许范围');
				const rect = matrixBounds(target!.matrix);
				const object = this.pdfium.FPDFPage_GetObject(page, at);
				this.setMatrix(object, scaleMatrixAbout(target!.matrix, op.factor, (rect.left + rect.right) / 2, (rect.bottom + rect.top) / 2), true);
				return { changed: [object], removed: [], added: [], expectText: new Map() };
			}
			case 'rotate-image': {
				if (target!.kind !== 'image') throw new PdfEditError('unsupported', '只能旋转图片对象');
				const rect = matrixBounds(target!.matrix);
				const object = this.pdfium.FPDFPage_GetObject(page, at);
				this.setMatrix(object, rotateMatrixAbout(target!.matrix, op.degrees, (rect.left + rect.right) / 2, (rect.bottom + rect.top) / 2), true);
				return { changed: [object], removed: [], added: [], expectText: new Map() };
			}
		}
	}

	/** Confirms an edit changed only what it meant to, and that new text really reads back. */
	private verify(before: PageState, after: PageState, outcome: Outcome): void {
		const allowed = new Set(outcome.changed);
		const gone = new Set(outcome.removed);
		const indexOf = (state: PageState, handle: number): number => {
			const index = state.handles.indexOf(handle);
			return index >= 0 ? index + 1 : 0;
		};
		for (const [handle, digest] of before.digests) {
			if (gone.has(handle)) {
				if (after.digests.has(handle)) throw new PdfEditError('verification-failed', '应当移除的对象仍在页面上');
				continue;
			}
			const now = after.digests.get(handle);
			if (now === undefined) throw new PdfEditError('verification-failed', `未被修改的对象 ${indexOf(before, handle)} 消失了`);
			if (!allowed.has(handle) && now !== digest) {
				throw new PdfEditError('verification-failed', `未被修改的对象 ${indexOf(before, handle)} 发生了变化`, { before: digest, after: now });
			}
		}
		let fresh = 0;
		for (const handle of after.digests.keys()) {
			if (!before.digests.has(handle)) fresh++;
		}
		if (fresh !== outcome.added.length) throw new PdfEditError('verification-failed', '页面上的对象数量与预期不一致');
		for (const [handle, text] of outcome.expectText) {
			const index = after.handles.indexOf(handle);
			const obj = index >= 0 ? after.objects[index] : undefined;
			if (!obj) throw new PdfEditError('verification-failed', '写入的文字对象不见了');
			if (obj.text !== text) {
				throw new PdfEditError('encoding-unverified', `文字写入后无法原样读回（期望“${text}”，读回“${obj.text ?? ''}”）`);
			}
		}
	}

	/**
	 * Refuses a result that leaves the visible page or starts covering a
	 * neighbouring text or image it did not cover before.
	 */
	private checkPlacement(page: PdfBox, before: PdfObjectInfo, after: PageState, outcome: Outcome): void {
		const touched = new Set([...outcome.changed, ...outcome.added]);
		for (const [index, handle] of after.handles.entries()) {
			if (!touched.has(handle)) continue;
			const info = after.objects[index];
			if (!info) continue;
			if (!inside(info.bounds, page)) {
				throw new PdfEditError('out-of-page', `改动后的对象超出页面可见范围（对象 ${index + 1}）`);
			}
			if (info.kind !== 'text' && info.kind !== 'image') continue;
			for (const [otherIndex, otherHandle] of after.handles.entries()) {
				if (otherHandle === handle || touched.has(otherHandle)) continue;
				const other = after.objects[otherIndex];
				if (!other || (other.kind !== 'text' && other.kind !== 'image') || !intersects(info.bounds, other.bounds)) continue;
				if (!intersects(before.bounds, other.bounds)) {
					throw new PdfEditError('overlaps-object', `改动后的对象会覆盖相邻内容（对象 ${index + 1} 与 ${otherIndex + 1}）`);
				}
			}
		}
	}

	apply(pageIndex: number, expect: PdfPageFingerprint, ops: readonly PdfEditOp[]): PdfEditResult {
		if (ops.length === 0) throw new PdfEditError('unsupported', '没有要应用的原内容修改');
		const page = this.pdfium.FPDF_LoadPage(this.doc, pageIndex);
		this.must(page, '加载页面');
		let textPage = 0;
		try {
			textPage = this.pdfium.FPDFText_LoadPage(page);
			this.must(textPage, '加载页面文字');
			const fingerprint = this.fingerprint(page);
			if (fingerprint.pageCount !== expect.pageCount || fingerprint.rotation !== expect.rotation
				|| fingerprint.objectCount !== expect.objectCount || fingerprint.annotationCount !== expect.annotationCount
				|| !sameBox(fingerprint.crop, expect.crop) || !sameBox(fingerprint.media, expect.media)) {
				throw new PdfEditError('target-changed', '页面在读取之后发生了变化，请刷新后重试');
			}
			// Every `object` in the batch names a handle of the page as the user saw it.
			const seen = this.state(page, textPage);
			this.pdfium.FPDFText_ClosePage(textPage);
			textPage = 0;
			const used = new Set<number>();
			let current = seen;
			for (const op of ops) {
				if (!('object' in op)) {
					current = this.run(page, current, null, -1, op, fingerprint.crop);
					continue;
				}
				const seenInfo = seen.objects[op.object];
				const handle = seen.handles[op.object];
				if (!seenInfo || handle === undefined) throw new PdfEditError('target-changed', '目标对象不存在，请刷新后重试');
				if (used.has(handle)) throw new PdfEditError('target-changed', '同一对象不能在同一批修改中出现两次');
				if (!matchesExpectation(seenInfo, op.expect)) {
					throw new PdfEditError('target-changed', '目标对象在读取之后发生了变化，请刷新后重试');
				}
				const at = current.handles.indexOf(handle);
				if (at < 0) throw new PdfEditError('target-changed', '目标对象已被移除，请刷新后重试');
				used.add(handle);
				current = this.run(page, current, seenInfo, at, op, fingerprint.crop);
			}
			if (this.pdfium.FPDFPage_GetAnnotCount(page) !== fingerprint.annotationCount) {
				throw new PdfEditError('verification-failed', '页面上的批注或表单控件数量发生了变化');
			}
			const bytes = this.save();
			return { bytes, page: { ...this.fingerprint(page), index: pageIndex, objects: current.objects } };
		} finally {
			if (textPage) this.pdfium.FPDFText_ClosePage(textPage);
			this.pdfium.FPDF_ClosePage(page);
		}
	}

	/** Applies one edit, regenerates the page and verifies the outcome; returns the new page state. */
	private run(page: number, before: PageState, seenInfo: PdfObjectInfo | null, at: number, op: PdfEditOp, visible: PdfBox): PageState {
		const outcome = this.applyOne(page, seenInfo, at, op);
		this.regenerate(page);
		const fresh = this.pdfium.FPDFText_LoadPage(page);
		this.must(fresh, '重新加载页面文字');
		let after: PageState;
		try {
			after = this.state(page, fresh);
		} finally {
			this.pdfium.FPDFText_ClosePage(fresh);
		}
		this.verify(before, after, outcome);
		if (seenInfo && (op.kind === 'replace-text' || op.kind === 'replace-image' || op.kind === 'move-object' || op.kind === 'scale-image' || op.kind === 'rotate-image')) {
			this.checkPlacement(visible, seenInfo, after, outcome);
		}
		if (!seenInfo && (op.kind === 'insert-text' || op.kind === 'insert-image')) {
			this.checkPlacement(visible, {
				index: -1, kind: 'text', bounds: { left: -1e9, bottom: -1e9, right: -1e9, top: -1e9 },
				matrix: [1, 0, 0, 1, 0, 0], clipped: false, transparent: false,
				text: null, font: null, fontSize: null, embeddedFont: false, fill: null, image: null,
			}, after, outcome);
		}
		return after;
	}

	private save(): Uint8Array {
		const writer = this.pdfium.PDFiumExt_OpenFileWriter();
		this.must(writer, '打开写出器');
		try {
			this.must(this.pdfium.FPDF_SaveAsCopy(this.doc, writer, 2), '保存文件');
			const size = this.pdfium.PDFiumExt_GetFileWriterSize(writer);
			this.must(size > 0, '读取写出长度');
			const pointer = this.malloc(size, '导出文件');
			try {
				if (this.pdfium.PDFiumExt_GetFileWriterData(writer, pointer, size) !== size) {
					throw new PdfEditError('engine-failed', '导出文件不完整');
				}
				return new Uint8Array(this.mem.HEAPU8.buffer, pointer, size).slice();
			} finally {
				this.release(pointer);
			}
		} finally {
			this.pdfium.PDFiumExt_CloseFileWriter(writer);
		}
	}
}

/** Opens the bytes, inspects one page, and closes again. */
export function inspectPdfPage(pdfium: Pdfium, bytes: Uint8Array, pageIndex: number): PdfPageInfo {
	const session = new PdfEditSession(pdfium, bytes, null, null);
	try {
		session.open();
		return session.inspect(pageIndex);
	} finally {
		session.close();
	}
}

/** Applies one verified batch of original-content edits and returns the rewritten file. */
export function applyPdfEdits(
	pdfium: Pdfium,
	bytes: Uint8Array,
	pageIndex: number,
	expect: PdfPageFingerprint,
	ops: readonly PdfEditOp[],
	font: { bytes: Uint8Array; subsetter: FontSubsetter | null } | null,
): PdfEditResult {
	const session = new PdfEditSession(pdfium, bytes, font?.bytes ?? null, font?.subsetter ?? null);
	try {
		session.open();
		return session.apply(pageIndex, expect, ops);
	} finally {
		session.close();
	}
}
