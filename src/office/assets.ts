import manifest from 'virtual:office-assets';
import { AppError } from '../core/contracts';
import type { OfficeKind } from './validate';

type AssetEntry = { path: string; mime: string };
type Manifest = {
	workers: Record<string, string>;
	workerKeys: Record<string, string>;
	assets: Record<string, AssetEntry>;
	css: string;
};

export const OFFICE_MANIFEST: Manifest = manifest;
export const DOCX_STYLES = OFFICE_MANIFEST.css ?? '';

/** The thread a workbook is recalculated whole in, among the manifest's workers. */
const RECALC_WORKER = 'xlsx-recalc';
/** The core of the workbook engine, as the package names its WebAssembly file. */
const CORE_WASM = 'generated/xlsx_wasm_bg.wasm';

let reader: ((path: string) => Promise<Uint8Array>) | null = null;
const urls = new Map<string, string>();
const preparedKinds = new Set<string>();
const workerUrls = new Map<string, string>();
const lookupMaps = new Map<string, Map<string, string>>();

/** Host adapter supplies bytes from the plugin's own assets directory. */
export function configureOfficeAssetReader(fn: (path: string) => Promise<Uint8Array>): void {
	reader = fn;
}

function installLookup(): void {
	window.__anyview_lookup_asset = (key: string): string => {
		for (const map of lookupMaps.values()) {
			const value = map.get(key);
			if (value) return value;
		}
		return '';
	};
}

/**
 * Reads the copied asset files once, creates temporary blob URLs, and prepares
 * a worker script whose wasm/font references use those same URLs.
 */
export async function prepareOfficeAssets(kind: OfficeKind): Promise<void> {
	if (preparedKinds.has(kind)) return;
	if (!reader) throw new AppError('engine-unavailable', '没有配置离线文档资源读取器');
	if (typeof Worker === 'undefined' || typeof Blob === 'undefined' || typeof URL.createObjectURL !== 'function') {
		throw new AppError('engine-unavailable', '当前设备不支持文档引擎所需的后台线程');
	}
	const map = new Map<string, string>();
	const entries = Object.entries(OFFICE_MANIFEST.assets);
	for (const [key, asset] of entries) {
		if (!key.startsWith(`${kind}:`) && !key.startsWith('shared:')) continue;
		let url = urls.get(key);
		if (!url) {
			const bytes = await reader(asset.path);
			url = URL.createObjectURL(new Blob([new Uint8Array(bytes)], { type: asset.mime }));
			urls.set(key, url);
		}
		map.set(key, url);
	}
	// Workers also need the shared lookup from other prepared formats.
	for (const [key, url] of urls) map.set(key, url);
	const workerKey = OFFICE_MANIFEST.workerKeys[kind];
	const workerSource = OFFICE_MANIFEST.workers[kind];
	if (!workerKey || !workerSource) throw new AppError('engine-unavailable', `缺少 ${kind} 的离线工作线程脚本`);
	const assetsLiteral = JSON.stringify(Object.fromEntries(map));
	const preamble = `var __AV_ASSETS = ${assetsLiteral};\n` +
		`globalThis.__anyview_asset_url = function (key) { return __AV_ASSETS[key] || ''; };\n`;
	const workerUrl = URL.createObjectURL(new Blob([preamble, workerSource], { type: 'text/javascript' }));
	workerUrls.set(kind, workerUrl);
	map.set(workerKey, workerUrl);
	// A workbook has a thread more, to recalculate every formula apart from the editor. It has the format's assets, so it is made here;
	// without its script the workbook opens all the same, and only recalculating a whole workbook says it cannot be done.
	const recalcSource = kind === 'xlsx' ? OFFICE_MANIFEST.workers[RECALC_WORKER] : undefined;
	const recalcKey = kind === 'xlsx' ? OFFICE_MANIFEST.workerKeys[RECALC_WORKER] : undefined;
	if (recalcSource && recalcKey) {
		const url = URL.createObjectURL(new Blob([preamble, recalcSource], { type: 'text/javascript' }));
		workerUrls.set(RECALC_WORKER, url);
		map.set(recalcKey, url);
	}
	lookupMaps.set(kind, map);
	preparedKinds.add(kind);
	installLookup();
}

/** The script of the thread a workbook is recalculated whole in, once a workbook's assets are prepared; null before, and when the build has none. */
export function recalcWorkerUrl(): string | null {
	return workerUrls.get(RECALC_WORKER) ?? null;
}

/** The WebAssembly of the workbook engine's core, read from the plugin's own assets when a recalculation is to be started. */
export async function coreWasm(): Promise<Uint8Array> {
	const entry = Object.entries(OFFICE_MANIFEST.assets).find(([key]) => key.startsWith('xlsx:asset:') && key.includes(CORE_WASM))?.[1];
	if (!entry || !reader) throw new AppError('engine-unavailable', '缺少表格引擎的计算核心，不能全部重算');
	return new Uint8Array(await reader(entry.path));
}

export function assetLookupReady(kind: OfficeKind): boolean {
	return preparedKinds.has(kind);
}

export function assetUrlsForDispose(): string[] {
	return [...urls.values(), ...workerUrls.values()];
}
