/**
 * Offline runtime resources for the PDF engines. The build copies them under
 * assets/pdf/ (see scripts/pdf-assets-plugin.mjs); the host adapter supplies
 * the reader. Nothing is fetched from the network and no path outside the
 * plugin's own assets directory is ever read.
 */
import editWorkerSource from 'virtual:pdf-edit-worker';
import { AppError } from '../../core/contracts';

export type PdfAssetName = 'embedpdf.wasm' | 'pdfium.wasm' | 'harfbuzz-subset.wasm' | 'NotoSansSC-Regular.otf';

/** Source of the dedicated PDFium editing worker, bundled at build time. */
export const PDF_EDIT_WORKER_SOURCE: string = editWorkerSource;

let reader: ((path: string) => Promise<Uint8Array>) | null = null;
const cache = new Map<PdfAssetName, Uint8Array>();

/** The host adapter supplies bytes from the plugin's own assets directory. */
export function configurePdfAssetReader(fn: ((path: string) => Promise<Uint8Array>) | null): void {
	reader = fn;
	cache.clear();
}

export function pdfAssetReader(): ((path: string) => Promise<Uint8Array>) | null {
	return reader;
}

/** Each asset is read once per application session and shared by every view. */
export async function readPdfAsset(name: PdfAssetName): Promise<Uint8Array> {
	const cached = cache.get(name);
	if (cached) return cached;
	if (!reader) throw new AppError('engine-unavailable', '没有配置 PDF 引擎的离线资源读取器');
	try {
		const bytes = new Uint8Array(await reader(`pdf/${name}`));
		if (bytes.length === 0) throw new Error('empty asset');
		cache.set(name, bytes);
		return bytes;
	} catch {
		throw new AppError('engine-unavailable', `PDF 引擎资源缺失：${name}。请从完整离线包重新安装插件。`);
	}
}

export function releasePdfAssets(): void {
	cache.clear();
}
