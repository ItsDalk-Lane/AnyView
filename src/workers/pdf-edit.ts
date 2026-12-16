/**
 * Dedicated Web Worker for PDFium original-content inspection and editing.
 * Loaded lazily only when the user edits existing page text or images.
 * No internal handles or addresses cross the worker boundary: only raw PDF
 * bytes and plain JSON descriptions travel in postMessage.
 *
 * Messages (both ways, matched by `id`); see content-editor.ts for the shapes.
 */
import { init, type WrappedPdfiumModule } from '@embedpdf/pdfium';
import { createFontSubsetter, type FontSubsetter } from '../formats/pdf/font-subset';
import {
	PdfEditError,
	applyPdfEdits,
	inspectPdfPage,
	type PdfEditOp,
	type PdfPageFingerprint,
	type PdfPageInfo,
} from '../formats/pdf/edit-core';

type WireOp = Omit<PdfEditOp, 'raster'> & { raster?: { width: number; height: number } };

type Request =
	| { id: number; kind: 'init'; wasmBinary: ArrayBuffer; hbWasm: ArrayBuffer; fontBytes: ArrayBuffer }
	| { id: number; kind: 'inspect'; bytes: ArrayBuffer; pageIndex: number }
	| { id: number; kind: 'apply'; bytes: ArrayBuffer; pageIndex: number; expect: PdfPageFingerprint; ops: WireOp[]; pixels: ArrayBuffer[] };

type Response =
	| { id: number; ok: true; page?: PdfPageInfo; bytes?: ArrayBuffer }
	| { id: number; ok: false; code: string; message: string; detail?: unknown };

const scope = globalThis as unknown as {
	onmessage: ((event: MessageEvent<Request>) => void) | null;
	postMessage(message: Response, transfer?: Transferable[]): void;
};

let pdfium: WrappedPdfiumModule | null = null;
let fontBytes: Uint8Array | null = null;
let subsetter: FontSubsetter | null = null;

function reply(message: Response, transfer?: Transferable[]): void {
	if (transfer && transfer.length > 0) scope.postMessage(message, transfer);
	else scope.postMessage(message);
}

/** Puts each transferred pixel buffer back on its image edit, in order. */
function restoreRasters(ops: WireOp[], pixels: ArrayBuffer[]): PdfEditOp[] {
	let next = 0;
	return ops.map((op) => {
		if (op.kind !== 'replace-image' && op.kind !== 'insert-image') return op as PdfEditOp;
		const buffer = pixels[next++];
		if (!buffer || !op.raster) throw new PdfEditError('too-large', '图片像素数据没有到达编辑线程');
		return { ...op, raster: { width: op.raster.width, height: op.raster.height, rgba: new Uint8Array(buffer) } } as PdfEditOp;
	});
}

scope.onmessage = (event: MessageEvent<Request>) => {
	void handle(event.data);
};

async function handle(request: Request): Promise<void> {
	try {
		if (request.kind === 'init') {
			if (!pdfium) {
				pdfium = await init({ wasmBinary: request.wasmBinary });
				pdfium.PDFiumExt_Init();
			}
			fontBytes = new Uint8Array(request.fontBytes);
			subsetter?.dispose();
			subsetter = await createFontSubsetter(new Uint8Array(request.hbWasm), fontBytes);
			reply({ id: request.id, ok: true });
			return;
		}
		if (!pdfium) {
			reply({ id: request.id, ok: false, code: 'engine-unavailable', message: '底层编辑引擎尚未初始化' });
			return;
		}
		if (request.kind === 'inspect') {
			const page = inspectPdfPage(pdfium, new Uint8Array(request.bytes), request.pageIndex);
			reply({ id: request.id, ok: true, page });
			return;
		}
		const result = applyPdfEdits(
			pdfium,
			new Uint8Array(request.bytes),
			request.pageIndex,
			request.expect,
			restoreRasters(request.ops, request.pixels),
			fontBytes ? { bytes: fontBytes, subsetter } : null,
		);
		const out = new Uint8Array(result.bytes);
		reply({ id: request.id, ok: true, page: result.page, bytes: out.buffer }, [out.buffer]);
	} catch (error) {
		if (error instanceof PdfEditError) {
			reply({ id: request.id, ok: false, code: error.code, message: error.message, detail: error.detail });
			return;
		}
		reply({
			id: request.id,
			ok: false,
			code: 'engine-failed',
			message: error instanceof Error ? error.message : String(error),
		});
	}
}
