/**
 * The one high-level PDF engine shared by every view. It is created on first
 * use and kept for the application session: PDFium runs in the engine's own
 * Web Worker, the runtime binary comes from the shipped assets, and the local
 * Chinese font is the glyph fallback for annotation and form appearances.
 */
import { localEngine } from '@embedpdf/engine/portable';
import type { LocalEngine, LocalEngineRecipeOptions } from '@embedpdf/engine/portable';
import { AppError } from '../../core/contracts';
import { readPdfAsset } from './assets';
import { startWebWorker } from './web-worker';

export const PDF_FALLBACK_FONT_KEY = 'noto-cjk';
export const PDF_FALLBACK_FONT_FAMILY = 'Noto Sans SC';

let enginePromise: Promise<LocalEngine> | null = null;

/**
 * Where there are workers to start, the engine's own is started by this plugin rather than by its
 * portable entry: the same script, run as a worker of the web alone. Where there are none — under
 * Node, as in tests — the engine runs in this thread and nothing is started.
 */
async function engineWorker(): Promise<Pick<LocalEngineRecipeOptions, 'worker'>> {
	if (typeof Worker === 'undefined' || typeof Blob === 'undefined') return {};
	const { default: source } = await import('@embedpdf/engine/worker-source');
	return { worker: () => startWebWorker(source, 'anyview-pdf-engine') };
}

export function pdfEngine(): Promise<LocalEngine> {
	enginePromise ??= (async () => {
		let font: Uint8Array;
		try {
			font = await readPdfAsset('NotoSansSC-Regular.otf');
		} catch (error) {
			enginePromise = null;
			throw error;
		}
		const worker = await engineWorker().catch((error: unknown) => {
			enginePromise = null;
			throw error;
		});
		const engine = localEngine({
			defaultFallbackFonts: false,
			fallbackFonts: [{ key: PDF_FALLBACK_FONT_KEY, familyName: PDF_FALLBACK_FONT_FAMILY, data: font.slice(0) }],
			wasmLoader: async () => {
				const wasm = await readPdfAsset('embedpdf.wasm');
				return wasm.slice(0);
			},
			...worker,
		});
		// The engine comes up on its first request otherwise: it is started as soon as there is one, so that a
		// start that fails is known by the time a file is opened, and is said of the engine and not of the file.
		engine.warmup();
		return engine;
	})().catch((error: unknown) => {
		enginePromise = null;
		throw error;
	});
	return enginePromise;
}

/**
 * Lets go of the shared engine without waiting for it to be gone. For one whose start failed: the engine
 * keeps that failure and refuses every request the same way from then on, so the next file to need an
 * engine is given a new one, and the start is tried again from the beginning.
 */
export function forgetPdfEngine(): void {
	const current = enginePromise;
	enginePromise = null;
	if (!current) return;
	void current.then(
		(engine) => engine.destroy().catch(() => undefined),
		() => undefined,
	);
}

/**
 * Whether a failure is the engine's own not coming up, as opposed to anything a file did. The engine
 * reports it under its code for a runtime that is not there, and keeps it.
 */
export function isEngineBootFailure(error: unknown): boolean {
	const said = (one: unknown): string => (one instanceof Error ? one.message : typeof one === 'string' ? one : '');
	let at: unknown = error;
	for (let depth = 0; depth < 5 && at !== undefined && at !== null; depth++) {
		if ((at as { code?: unknown } | null)?.code === 'RuntimeUnavailable' || said(at).includes('engine failed to boot')) return true;
		const cause = (at as { cause?: unknown }).cause;
		at = cause ?? (at as { detail?: unknown }).detail;
	}
	return false;
}

/** For tests and shutdown: destroys the shared engine and forgets it. */
export async function destroyPdfEngine(): Promise<void> {
	const current = enginePromise;
	enginePromise = null;
	if (!current) return;
	const engine = await current.catch(() => null);
	await engine?.destroy();
}

/** Engine failure categories, mapped onto the project's stable error codes. */
const ERROR_CODES: Record<string, AppError['code']> = {
	DocPasswordRequired: 'encrypted',
	DocPasswordIncorrect: 'permission',
	Forbidden: 'permission',
	ProtectedDocument: 'permission',
	Unauthenticated: 'permission',
	PayloadTooLarge: 'resource-limit',
	LayerFull: 'resource-limit',
	InvalidArg: 'unsupported',
	NotImplemented: 'unsupported',
	ObjectNumberUnavailable: 'unsupported',
	NotFound: 'not-found',
	Aborted: 'cancelled',
	AbortError: 'cancelled',
	DocNotOpen: 'cancelled',
	ChangeConflict: 'conflict',
	UndoUnavailable: 'conflict',
	LayerVersionConflict: 'conflict',
	MalformedPdf: 'format-mismatch',
	DocOpenFailed: 'format-mismatch',
};

/** Maps engine failures to the project's stable error categories. */
export function toPdfAppError(error: unknown, fallback: string): AppError {
	if (error instanceof AppError) return error;
	if (isEngineBootFailure(error)) return bootFailure(error);
	const code = (error as { code?: unknown } | null)?.code;
	const message = error instanceof Error ? error.message : String(error);
	if (code === 'DocOpenFailed') return new AppError('format-mismatch', '无法打开这份 PDF：文件损坏、格式不符或密码错误', error);
	if (code === 'MalformedPdf') return new AppError('format-mismatch', '这份 PDF 的结构不符合规范，引擎无法安全处理', error);
	const mapped = typeof code === 'string' ? ERROR_CODES[code] : undefined;
	if (mapped) return new AppError(mapped, message, error);
	return new AppError('engine-unavailable', `${fallback}：${message}`, error);
}

/**
 * An engine that did not come up, said as what it is: not this file's doing, and the same for any file
 * until it can. The engine that failed is let go of here, wherever the failure surfaces.
 */
export function bootFailure(error: unknown): AppError {
	forgetPdfEngine();
	const message = error instanceof Error ? error.message : String(error);
	return new AppError('engine-unavailable', `文档引擎没有启动（与这份文件无关）：${message}`, error);
}
