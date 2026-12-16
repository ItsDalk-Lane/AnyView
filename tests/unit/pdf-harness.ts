/**
 * Shared PDF test resources: the shipped binaries read straight from
 * node_modules, an initialised PDFium and an in-process stand-in for the
 * editing worker.
 */
import { readFile } from 'node:fs/promises';
import { zstdDecompressSync } from 'node:zlib';
import { init, type WrappedPdfiumModule } from '@embedpdf/pdfium';
import { configurePdfAssetReader, releasePdfAssets } from '../../src/formats/pdf/assets';
import { destroyPdfEngine, pdfEngine } from '../../src/formats/pdf/engine';
import { createFontSubsetter, type FontSubsetter } from '../../src/formats/pdf/font-subset';
import {
	applyPdfEdits,
	inspectPdfPage,
	type PdfEditOp,
	type PdfEditResult,
	type PdfPageFingerprint,
	type PdfPageInfo,
} from '../../src/formats/pdf/edit-core';
import type { PdfContentBackend } from '../../src/formats/pdf/content-editor';

const at = (relative: string) => new URL(`../../node_modules/${relative}`, import.meta.url);

export const binaryPath = {
	'pdf/embedpdf.wasm': at('@embedpdf/engine-runtime-wasm32/lib/embedpdf.wasm'),
	'pdf/pdfium.wasm': at('@embedpdf/pdfium/dist/pdfium.wasm'),
	'pdf/harfbuzz-subset.wasm': at('harfbuzzjs/dist/harfbuzz-subset.wasm'),
};

/** Route the plugin's own asset reader at the installed packages, plus the unpacked CJK font. */
export function installNodePdfAssets(): void {
	const fonts = new Map<string, Uint8Array>();
	configurePdfAssetReader(async (path: string) => {
		if (path === 'pdf/NotoSansSC-Regular.otf') {
			let font = fonts.get(path);
			if (!font) {
				font = new Uint8Array(zstdDecompressSync(await readFile(at('@betteroffice/fonts-cjk/assets/NotoSansSC-Regular.otf.zst'))));
				fonts.set(path, font);
			}
			return font;
		}
		const url = binaryPath[path as keyof typeof binaryPath];
		if (!url) throw new Error(`unknown pdf asset ${path}`);
		return new Uint8Array(await readFile(url));
	});
}

export async function resetPdfRuntime(): Promise<void> {
	releasePdfAssets();
	await destroyPdfEngine();
}

let pdfiumPromise: Promise<WrappedPdfiumModule> | null = null;

export function nodePdfium(): Promise<WrappedPdfiumModule> {
	pdfiumPromise ??= (async () => {
		const pdfium = await init({ wasmBinary: Uint8Array.from(await readFile(binaryPath['pdf/pdfium.wasm'])).buffer });
		pdfium.PDFiumExt_Init();
		return pdfium;
	})();
	return pdfiumPromise;
}

let subsetterPromise: Promise<FontSubsetter | null> | null = null;

export async function nodeSubsetter(): Promise<FontSubsetter | null> {
	subsetterPromise ??= (async () => {
		const font = new Uint8Array(zstdDecompressSync(await readFile(at('@betteroffice/fonts-cjk/assets/NotoSansSC-Regular.otf.zst'))));
		return createFontSubsetter(new Uint8Array(await readFile(binaryPath['pdf/harfbuzz-subset.wasm'])), font);
	})();
	return subsetterPromise;
}

export async function nodeFont(): Promise<Uint8Array> {
	return new Uint8Array(zstdDecompressSync(await readFile(at('@betteroffice/fonts-cjk/assets/NotoSansSC-Regular.otf.zst'))));
}

/** The editing worker's logic run in this thread, for sessions under test. */
export function createNodeContentBackend(): PdfContentBackend {
	return {
		async inspect(bytes, pageIndex): Promise<PdfPageInfo> {
			return inspectPdfPage(await nodePdfium(), bytes, pageIndex);
		},
		async apply(bytes, pageIndex, expect, ops): Promise<PdfEditResult> {
			return applyPdfEdits(await nodePdfium(), bytes, pageIndex, expect, ops, {
				bytes: await nodeFont(),
				subsetter: await nodeSubsetter(),
			});
		},
		dispose() {},
	};
}

/** The high-level engine created through the plugin's own asset reader. */
export async function nodeEngine() {
	installNodePdfAssets();
	return pdfEngine();
}

export function expectOf(obj: PdfPageInfo['objects'][number]) {
	return {
		kind: obj.kind,
		bounds: obj.bounds,
		matrix: obj.matrix,
		text: obj.text,
		font: obj.font,
		fontSize: obj.fontSize,
	};
}

export async function fixture(name: string): Promise<Uint8Array> {
	return new Uint8Array(await readFile(new URL(`../fixtures/source/${name}`, import.meta.url)));
}

export type { PdfEditOp, PdfPageFingerprint };
