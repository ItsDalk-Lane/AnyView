import type { Format } from './contracts';

/** One table feeds format detection, settings lists, menus and embed matching. */
const TEXT = ['txt', 'log'];
const CODE = (
	'js jsx mjs cjs ts tsx py pyw java c h cpp hpp cc cs go rs rb php swift kt kts ' +
	'scala lua r dart sh bash zsh fish ps1 bat cmd sql css scss less vue svelte ' +
	'json jsonc xml yaml yml toml ini conf'
).split(' ');
const HTML = ['html', 'htm'];
const CSV = ['csv'];
const DOCX = ['docx'];
const XLSX = ['xlsx'];
const PPTX = ['pptx'];
const PDF = ['pdf'];

const GROUPS: ReadonlyArray<{ format: Format; extensions: readonly string[]; code?: boolean }> = [
	{ format: 'text', extensions: TEXT },
	{ format: 'text', extensions: CODE, code: true },
	{ format: 'html', extensions: HTML },
	{ format: 'csv', extensions: CSV },
	{ format: 'docx', extensions: DOCX },
	{ format: 'xlsx', extensions: XLSX },
	{ format: 'pptx', extensions: PPTX },
	{ format: 'pdf', extensions: PDF },
];

const BY_EXTENSION = new Map<string, { format: Format; code: boolean }>();
for (const group of GROUPS) {
	for (const extension of group.extensions) {
		BY_EXTENSION.set(extension, { format: group.format, code: group.code ?? false });
	}
}

export const ALL_EXTENSIONS: readonly string[] = [...BY_EXTENSION.keys()];

export function extensionOf(path: string): string {
	const name = path.split('/').pop() ?? path;
	const dot = name.lastIndexOf('.');
	return dot <= 0 ? '' : name.slice(dot + 1).toLowerCase();
}

export function detectFormat(path: string): Format | null {
	const info = BY_EXTENSION.get(extensionOf(path));
	return info?.format ?? null;
}

export function isCodePath(path: string): boolean {
	return BY_EXTENSION.get(extensionOf(path))?.code ?? false;
}

export function isKnownExtension(extension: string): boolean {
	return BY_EXTENSION.has(extension.toLowerCase());
}

export function extensionsFor(format: Format): readonly string[] {
	return GROUPS.filter((group) => group.format === format).flatMap((group) => group.extensions);
}

/** Formats that can be registered as exclusive file handlers. PDF stays native. */
export function registrableExtensions(enabled: ReadonlySet<Format>): string[] {
	const result: string[] = [];
	for (const group of GROUPS) {
		if (group.format === 'pdf' || !enabled.has(group.format)) continue;
		for (const extension of group.extensions) result.push(extension);
	}
	return result;
}

/**
 * Whether a tab of this plugin may take a file the host opens onto it. The host opens a file onto a tab
 * whose view accepts the file's extension, which is how a tab that showed one file comes to show another.
 * PDF is never taken that way: it stays with the host's own reader, and comes to the plugin only when
 * the user asks for the plugin by name — its command, or the file menu's item.
 */
export function acceptsExtension(extension: string, enabled: ReadonlySet<Format>): boolean {
	const info = BY_EXTENSION.get(extension.toLowerCase());
	return info !== undefined && info.format !== 'pdf' && enabled.has(info.format);
}

/** Formats whose viewer is read-only in the community edition. PDF is left to the host's native reader. */
export function isReadOnlyFormat(format: Format): boolean {
	return format === 'docx' || format === 'xlsx' || format === 'pptx' || format === 'pdf';
}

export function isOfficeFormat(format: Format): boolean {
	return format === 'docx' || format === 'xlsx' || format === 'pptx';
}

export function formatLabel(format: Format): string {
	switch (format) {
		case 'text': return '纯文本';
		case 'html': return '网页';
		case 'csv': return 'CSV 表格';
		case 'docx': return 'Word 文档';
		case 'xlsx': return 'Excel 工作簿';
		case 'pptx': return 'PowerPoint 演示';
		case 'pdf': return 'PDF';
	}
}
