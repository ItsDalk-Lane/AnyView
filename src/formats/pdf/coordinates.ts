/**
 * Coordinate conversions between the screen, EmbedPDF's visible page space
 * (origin at the visible crop box's top-left, y down, unrotated points) and
 * PDFium's raw PDF page space (origin at the page coordinate origin, y up).
 *
 * Every conversion accounts for non-zero crop-box origins and all four quarter
 * turns (0, 90, 180, 270 degrees clockwise). Never use a shortcut like
 * `pageHeight - y`.
 */
import type { PdfBox, Pdfium } from './edit-core';

export type QuarterTurn = 0 | 90 | 180 | 270;
export type Point2D = { x: number; y: number };
export type PageRect = { x: number; y: number; width: number; height: number };
export type ClientRect = { left: number; top: number; width: number; height: number };

export function normalizeRotation(degrees: number): QuarterTurn {
	const turn = (((Math.round(degrees / 90) % 4) + 4) % 4) * 90;
	return turn as QuarterTurn;
}

/**
 * Visible page dimensions after applying display rotation (width and height
 * swap on 90° and 270°).
 */
export function rotatedSize(crop: PdfBox, rotation: number): { width: number; height: number } {
	const width = crop.right - crop.left;
	const height = crop.top - crop.bottom;
	const turn = normalizeRotation(rotation);
	return turn === 90 || turn === 270 ? { width: height, height: width } : { width, height };
}

/**
 * Maps a point in raw PDF page space (y up, arbitrary crop origin) to EmbedPDF's
 * unrotated visible page space (origin at crop top-left, y down).
 */
export function pdfPointToPagePoint(point: Point2D, pdfCropBox: PdfBox): Point2D {
	return {
		x: point.x - pdfCropBox.left,
		y: pdfCropBox.top - point.y,
	};
}

/** Exact inverse of `pdfPointToPagePoint`. */
export function pagePointToPdfPoint(point: Point2D, pdfCropBox: PdfBox): Point2D {
	return {
		x: point.x + pdfCropBox.left,
		y: pdfCropBox.top - point.y,
	};
}

/** Maps a raw PDF bounding box into EmbedPDF's unrotated visible page space. */
export function pdfBoxToPageRect(box: PdfBox, pdfCropBox: PdfBox): PageRect {
	const topLeft = pdfPointToPagePoint({ x: box.left, y: box.top }, pdfCropBox);
	const bottomRight = pdfPointToPagePoint({ x: box.right, y: box.bottom }, pdfCropBox);
	return {
		x: Math.min(topLeft.x, bottomRight.x),
		y: Math.min(topLeft.y, bottomRight.y),
		width: Math.abs(bottomRight.x - topLeft.x),
		height: Math.abs(bottomRight.y - topLeft.y),
	};
}

/** Exact inverse of `pdfBoxToPageRect`. */
export function pageRectToPdfBox(rect: PageRect, pdfCropBox: PdfBox): PdfBox {
	const topLeft = pagePointToPdfPoint({ x: rect.x, y: rect.y }, pdfCropBox);
	const bottomRight = pagePointToPdfPoint({ x: rect.x + rect.width, y: rect.y + rect.height }, pdfCropBox);
	return {
		left: Math.min(topLeft.x, bottomRight.x),
		bottom: Math.min(topLeft.y, bottomRight.y),
		right: Math.max(topLeft.x, bottomRight.x),
		top: Math.max(topLeft.y, bottomRight.y),
	};
}

/**
 * Maps an unrotated visible-page point (top-left origin, y down) into a
 * clockwise-rotated display viewport of pixel dimensions `(pixelWidth, pixelHeight)`.
 */
export function pagePointToDisplay(
	point: Point2D,
	crop: PdfBox,
	rotation: number,
	pixelWidth: number,
	pixelHeight: number,
): Point2D {
	const pageW = crop.right - crop.left;
	const pageH = crop.top - crop.bottom;
	const turn = normalizeRotation(rotation);
	let rx: number;
	let ry: number;
	let rw: number;
	let rh: number;
	if (turn === 90) {
		rx = pageH - point.y;
		ry = point.x;
		rw = pageH;
		rh = pageW;
	} else if (turn === 180) {
		rx = pageW - point.x;
		ry = pageH - point.y;
		rw = pageW;
		rh = pageH;
	} else if (turn === 270) {
		rx = point.y;
		ry = pageW - point.x;
		rw = pageH;
		rh = pageW;
	} else {
		rx = point.x;
		ry = point.y;
		rw = pageW;
		rh = pageH;
	}
	return {
		x: (rx / rw) * pixelWidth,
		y: (ry / rh) * pixelHeight,
	};
}

/**
 * Inverse transform from a rendered CSS element's client pointer coordinates
 * back to unrotated visible page space (EmbedPDF coordinates).
 */
export function clientPointToPage(
	clientX: number,
	clientY: number,
	elementRect: ClientRect,
	crop: PdfBox,
	rotation: number,
): Point2D {
	const localX = clientX - elementRect.left;
	const localY = clientY - elementRect.top;
	const pageW = crop.right - crop.left;
	const pageH = crop.top - crop.bottom;
	const turn = normalizeRotation(rotation);
	const rw = turn === 90 || turn === 270 ? pageH : pageW;
	const rh = turn === 90 || turn === 270 ? pageW : pageH;
	const rx = (localX / Math.max(elementRect.width, 1e-6)) * rw;
	const ry = (localY / Math.max(elementRect.height, 1e-6)) * rh;
	if (turn === 90) return { x: ry, y: pageH - rx };
	if (turn === 180) return { x: pageW - rx, y: pageH - ry };
	if (turn === 270) return { x: pageW - ry, y: rx };
	return { x: rx, y: ry };
}

/**
 * Maps an unrotated visible-page rectangle into CSS overlay coordinates inside
 * a displayed element of `(displayWidth, displayHeight)` at `rotation`.
 */
export function pageRectToDisplay(
	rect: PageRect,
	crop: PdfBox,
	rotation: number,
	displayWidth: number,
	displayHeight: number,
): PageRect {
	const corners = [
		pagePointToDisplay({ x: rect.x, y: rect.y }, crop, rotation, displayWidth, displayHeight),
		pagePointToDisplay({ x: rect.x + rect.width, y: rect.y }, crop, rotation, displayWidth, displayHeight),
		pagePointToDisplay({ x: rect.x, y: rect.y + rect.height }, crop, rotation, displayWidth, displayHeight),
		pagePointToDisplay({ x: rect.x + rect.width, y: rect.y + rect.height }, crop, rotation, displayWidth, displayHeight),
	];
	const xs = corners.map((c) => c.x);
	const ys = corners.map((c) => c.y);
	const left = Math.min(...xs);
	const top = Math.min(...ys);
	return {
		x: left,
		y: top,
		width: Math.max(...xs) - left,
		height: Math.max(...ys) - top,
	};
}

/**
 * Uses PDFium's own `FPDF_DeviceToPage` to convert a display pixel coordinate
 * into PDF page coordinates. `rotate` is an additional quarter-turn (0..3)
 * beyond the page's intrinsic `/Rotate`.
 */
export function devicePointToPdf(
	pdfium: Pdfium,
	page: number,
	viewport: { startX: number; startY: number; width: number; height: number; rotate: 0 | 1 | 2 | 3 },
	deviceX: number,
	deviceY: number,
): Point2D | null {
	const mem = pdfium.pdfium;
	const { malloc, free } = mem.wasmExports;
	// FPDF_DeviceToPage writes two IEEE 754 doubles (8 bytes each).
	const out = malloc(16);
	if (!out) return null;
	try {
		const ok = pdfium.FPDF_DeviceToPage(
			page,
			viewport.startX,
			viewport.startY,
			viewport.width,
			viewport.height,
			viewport.rotate,
			deviceX,
			deviceY,
			out,
			out + 8,
		);
		if (!ok) return null;
		return {
			x: mem.getValue(out, 'double'),
			y: mem.getValue(out + 8, 'double'),
		};
	} finally {
		free(out);
	}
}
