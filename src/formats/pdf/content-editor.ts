/**
 * Access to the dedicated PDFium editing worker. The worker is started only
 * when the user chooses to edit existing page content, and is terminated when
 * the last editor closes. Only bytes and plain descriptions cross the boundary.
 *
 * Messages (both ways, matched by `id`):
 *   init    { wasmBinary, hbWasm, fontBytes }              → ok
 *   inspect { bytes, pageIndex }                           → { page }
 *   apply   { bytes, pageIndex, expect, ops, pixels[] }    → { page, bytes }
 * Image edits name their pixel buffers through `pixels`, transferred in order.
 */
import { AppError } from '../../core/contracts';
import { PDF_EDIT_WORKER_SOURCE, readPdfAsset } from './assets';
import { startWebWorker } from './web-worker';
import {
	PdfEditError,
	type PdfEditCode,
	type PdfEditOp,
	type PdfEditResult,
	type PdfPageFingerprint,
	type PdfPageInfo,
} from './edit-core';

export interface PdfContentBackend {
	inspect(bytes: Uint8Array, pageIndex: number): Promise<PdfPageInfo>;
	apply(bytes: Uint8Array, pageIndex: number, expect: PdfPageFingerprint, ops: readonly PdfEditOp[]): Promise<PdfEditResult>;
	dispose(): void;
}

type WireOp = Omit<PdfEditOp, 'raster'> & { raster?: { width: number; height: number } };

type Request =
	| { kind: 'init'; wasmBinary: ArrayBuffer; hbWasm: ArrayBuffer; fontBytes: ArrayBuffer }
	| { kind: 'inspect'; bytes: ArrayBuffer; pageIndex: number }
	| { kind: 'apply'; bytes: ArrayBuffer; pageIndex: number; expect: PdfPageFingerprint; ops: WireOp[]; pixels: ArrayBuffer[] };

type Success = { id: number; ok: true; page?: PdfPageInfo; bytes?: ArrayBuffer };
type Failure = { id: number; ok: false; code: string; message: string; detail?: unknown };
type Response = Success | Failure;

type Pending = {
	resolve(value: Success): void;
	reject(error: unknown): void;
	timer: number;
};

/** A hung edit must not block saving forever; the thread is then replaced. */
const REQUEST_TIMEOUT_MS = 120_000;

function copy(bytes: Uint8Array | Uint8ClampedArray): ArrayBuffer {
	const out = new Uint8Array(bytes.length);
	out.set(bytes);
	return out.buffer;
}

class WorkerContentBackend implements PdfContentBackend {
	private worker: Worker | null = null;
	private starting: Promise<void> | null = null;
	private nextId = 1;
	private readonly pending = new Map<number, Pending>();
	private disposed = false;

	async inspect(bytes: Uint8Array, pageIndex: number): Promise<PdfPageInfo> {
		await this.ensureStarted();
		const buffer = copy(bytes);
		const response = await this.send({ kind: 'inspect', bytes: buffer, pageIndex }, [buffer]);
		if (!response.page) throw new AppError('engine-unavailable', 'PDF 编辑线程没有返回页面信息');
		return response.page;
	}

	async apply(bytes: Uint8Array, pageIndex: number, expect: PdfPageFingerprint, ops: readonly PdfEditOp[]): Promise<PdfEditResult> {
		await this.ensureStarted();
		const buffer = copy(bytes);
		const pixels: ArrayBuffer[] = [];
		const wire: WireOp[] = ops.map((op) => {
			if (op.kind === 'replace-image' || op.kind === 'insert-image') {
				pixels.push(copy(op.raster.rgba));
				const { raster, ...rest } = op;
				return { ...rest, raster: { width: raster.width, height: raster.height } };
			}
			return op;
		});
		const response = await this.send({ kind: 'apply', bytes: buffer, pageIndex, expect, ops: wire, pixels }, [buffer, ...pixels]);
		if (!response.bytes || !response.page) throw new AppError('export-failed', 'PDF 编辑线程没有返回文件');
		return { bytes: new Uint8Array(response.bytes), page: response.page };
	}

	dispose(): void {
		if (this.disposed) return;
		this.disposed = true;
		const error = new AppError('cancelled', 'PDF 编辑线程已关闭');
		this.failAll(error, false);
		this.teardown();
	}

	private async ensureStarted(): Promise<void> {
		if (this.disposed) throw new AppError('cancelled', 'PDF 编辑线程已关闭');
		if (this.worker) return;
		this.starting ??= this.boot();
		await this.starting;
	}

	private async boot(): Promise<void> {
		try {
			if (typeof Worker === 'undefined' || typeof Blob === 'undefined') {
				throw new AppError('engine-unavailable', '当前设备不支持原内容编辑所需的后台线程');
			}
			const [wasm, hbWasm, font] = await Promise.all([
				readPdfAsset('pdfium.wasm'),
				readPdfAsset('harfbuzz-subset.wasm'),
				readPdfAsset('NotoSansSC-Regular.otf'),
			]);
			const buffers = [copy(wasm), copy(hbWasm), copy(font)];
			// Started as a worker of the web alone: its PDFium module, like the display engine's, refuses a worker
			// that looks like Node, and Obsidian lets Node into every worker it starts.
			this.worker = startWebWorker(PDF_EDIT_WORKER_SOURCE, 'anyview-pdf-edit');
			this.worker.onmessage = (event: MessageEvent<Response>) => this.onMessage(event.data);
			this.worker.onerror = (event) => this.failAll(new AppError('engine-unavailable', event.message || 'PDF 编辑线程异常退出'), true);
			this.worker.onmessageerror = () => this.failAll(new AppError('engine-unavailable', 'PDF 编辑线程消息无法解析'), true);
			const [wasmBuffer, hbBuffer, fontBuffer] = buffers as [ArrayBuffer, ArrayBuffer, ArrayBuffer];
			await this.send({ kind: 'init', wasmBinary: wasmBuffer, hbWasm: hbBuffer, fontBytes: fontBuffer }, buffers);
		} catch (error) {
			this.failAll(error instanceof Error ? error : new AppError('engine-unavailable', String(error)), true);
			throw error;
		}
	}

	private onMessage(message: Response): void {
		const pending = this.pending.get(message.id);
		if (!pending) return;
		this.pending.delete(message.id);
		window.clearTimeout(pending.timer);
		if (message.ok) pending.resolve(message);
		else pending.reject(new PdfEditError(message.code as PdfEditCode, message.message, message.detail));
	}

	private failAll(error: unknown, teardown: boolean): void {
		for (const pending of this.pending.values()) {
			window.clearTimeout(pending.timer);
			pending.reject(error);
		}
		this.pending.clear();
		if (teardown) this.teardown();
	}

	private send(request: Request, transfer: ArrayBuffer[]): Promise<Success> {
		const worker = this.worker;
		if (!worker) return Promise.reject(new AppError('engine-unavailable', 'PDF 编辑线程未启动'));
		return new Promise<Success>((resolve, reject) => {
			const id = this.nextId++;
			const timer = window.setTimeout(() => {
				this.pending.delete(id);
				reject(new AppError('engine-unavailable', 'PDF 原内容编辑超时，线程已终止'));
				this.teardown();
			}, REQUEST_TIMEOUT_MS);
			this.pending.set(id, { resolve, reject, timer });
			try {
				worker.postMessage({ ...request, id }, transfer);
			} catch (error) {
				window.clearTimeout(timer);
				this.pending.delete(id);
				reject(new AppError('engine-unavailable', `无法与 PDF 编辑线程通信：${error instanceof Error ? error.message : String(error)}`));
			}
		});
	}

	private teardown(): void {
		const worker = this.worker;
		this.worker = null;
		this.starting = null;
		worker?.terminate();
	}
}

let factory: (() => PdfContentBackend) | null = () => new WorkerContentBackend();

/** The host (or a test) decides how the backend is produced. */
export function setPdfContentBackendFactory(fn: (() => PdfContentBackend) | null): void {
	factory = fn;
}

export function createPdfContentBackend(): PdfContentBackend {
	if (!factory) throw new AppError('engine-unavailable', '原内容编辑不可用');
	return factory();
}
