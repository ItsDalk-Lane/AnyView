/**
 * What a note asks for when it embeds a file, worked out from the link text
 * alone. Nothing here touches the vault or the editor: the caller answers
 * the lookups, so these rules are the same in tests and in the application.
 */
import type { Format } from '../core/contracts';
import { detectFormat } from '../core/formats';

export type EmbedSyntax = 'wiki' | 'markdown';

export type EmbedSize = { width?: number; height?: number };

/** The file a note embeds, once its link is resolved. */
export type EmbedTarget = { path: string; format: Format; title: string; size: EmbedSize };

/** What becomes of an embed once its link is followed. */
export type EmbedResolution =
	/** The file exists and this plugin has an engine that shows it. */
	| { kind: 'show'; target: EmbedTarget }
	/** The link names a file this plugin shows, but there is none at that place. */
	| { kind: 'missing'; target: EmbedTarget }
	/** Several files carry the name and the note does not say which. */
	| { kind: 'ambiguous'; candidates: string[] }
	/** Another note, media or a PDF: the host shows these itself. */
	| { kind: 'native' }
	/** No engine here can show the file; the host's own rendering stays. */
	| { kind: 'unsupported' };

export type EmbedRequest = {
	syntax: EmbedSyntax;
	/** The link as written, without alias and without the part from `#` on. */
	link: string;
	/** The part from `#` on, kept as written: a heading, a block or a native setting such as a PDF page. */
	subpath: string;
	/** The title the note gives; an alias written as a size is not a title. */
	title?: string;
	/** The display size the note asks for. */
	size?: EmbedSize;
};

export type LinkLookup = {
	/** The file at exactly this vault path, when there is one. */
	byPath(path: string): { path: string } | null;
	/** The host's own resolution of a link as written, seen from the note that contains it. */
	firstLinkDest(link: string, sourcePath: string): { path: string } | null;
	/** Every vault file carrying this name, with or without its extension. */
	filesNamed(name: string): string[];
};

export type WikiResolution =
	| { state: 'ready'; path: string }
	| { state: 'missing' }
	| { state: 'ambiguous'; candidates: string[] };

/** Reads a size in a link: `640x360`, `640` (width), `x360` (height), `640x` (width). */
const SIZE = /^\s*(?:(\d*)\s*x\s*(\d*)|(\d+))\s*$/i;

/** Formats the host itself displays inside a note: other notes, media and PDF. */
const NATIVE_EXTENSIONS = new Set([
	'md', 'markdown', 'canvas', 'base',
	'png', 'jpg', 'jpeg', 'gif', 'bmp', 'webp', 'avif', 'svg', 'tif', 'tiff', 'ico',
	'mp3', 'wav', 'ogg', 'oga', 'm4a', 'flac', 'aac', 'opus', 'weba',
	'mp4', 'webm', 'mov', 'mkv', 'm4v', 'ogv',
	'pdf',
]);

/** Splits a link into its path and the part from the first `#` on, as the host's own parser does. */
export function splitLinktext(text: string): { path: string; subpath: string } {
	const at = text.indexOf('#');
	return at < 0 ? { path: text, subpath: '' } : { path: text.slice(0, at), subpath: text.slice(at) };
}

/** The size an alias asks for, or null when the alias is a title or anything else. */
export function parseSize(alias: string): EmbedSize | null {
	const match = alias.match(SIZE);
	if (!match) return null;
	const size: EmbedSize = {};
	if (match[1]) size.width = Number(match[1]);
	if (match[2]) size.height = Number(match[2]);
	if (size.width === undefined && size.height === undefined) size.width = Number(match[3]);
	if (!Number.isFinite(size.width ?? 1) || (size.width ?? 1) <= 0 || (size.height ?? 1) <= 0) return null;
	return size;
}

/** Reads `![[…]]` from what is inside the brackets. */
export function parseWikiEmbed(
	inner: string,
	split: (text: string) => { path: string; subpath: string } = splitLinktext,
): EmbedRequest {
	const bar = inner.indexOf('|');
	const target = (bar < 0 ? inner : inner.slice(0, bar)).trim();
	const alias = bar < 0 ? '' : inner.slice(bar + 1).trim();
	const { path, subpath } = split(target);
	const request: EmbedRequest = { syntax: 'wiki', link: path.trim(), subpath };
	const size = parseSize(alias);
	if (size) request.size = size;
	else if (alias) request.title = alias;
	return request;
}

/** Reads `![title](target)`. The address is decoded exactly once, whatever the note wrote. */
export function parseMarkdownEmbed(
	alt: string,
	target: string,
	split: (text: string) => { path: string; subpath: string } = splitLinktext,
): EmbedRequest {
	const { path, subpath } = split(target.trim());
	let link = path.trim();
	try {
		link = decodeURIComponent(link);
	} catch {
		// Not percent-encoding: the address is taken as written.
	}
	const request: EmbedRequest = { syntax: 'markdown', link, subpath };
	const size = parseSize(alt);
	if (size) request.size = size;
	else if (alt.trim()) request.title = alt.trim();
	return request;
}

/** A path made of vault segments; it refuses to leave the vault or enter a hidden folder. */
function normalizePath(input: string): string {
	const output: string[] = [];
	for (const part of input.split('/')) {
		if (part === '' || part === '.') continue;
		if (part === '..') {
			if (output.length === 0) throw new Error('path leaves the vault');
			output.pop();
			continue;
		}
		if (part.startsWith('.')) throw new Error('path enters a hidden folder');
		output.push(part);
	}
	if (output.length === 0) throw new Error('path is empty');
	return output.join('/');
}

/**
 * Where a standard Markdown link points: relative to the folder of the note
 * that contains it, or from the vault root when it starts with `/`. Null when
 * it would leave the vault or enter a hidden folder.
 */
export function resolveRelativePath(sourcePath: string, link: string): string | null {
	const address = link.trim();
	if (!address) return null;
	const folder = sourcePath.includes('/') ? sourcePath.slice(0, sourcePath.lastIndexOf('/') + 1) : '';
	try {
		return normalizePath(address.startsWith('/') ? address.slice(1) : folder + address);
	} catch {
		return null;
	}
}

/**
 * Where a wiki link points. A link written as a full path must be that file.
 * A short name is resolved by the host, but only accepted when the name
 * belongs to one file: between same-named files the note must say which.
 */
export function resolveWikiTarget(link: string, sourcePath: string, lookup: LinkLookup): WikiResolution {
	const wanted = link.trim();
	if (!wanted) return { state: 'missing' };
	const exact = lookup.byPath(wanted);
	if (exact) return { state: 'ready', path: exact.path };
	const found = lookup.firstLinkDest(wanted, sourcePath);
	if (!found) return { state: 'missing' };
	const name = wanted.slice(wanted.lastIndexOf('/') + 1);
	const candidates = wanted.includes('/') ? [] : lookup.filesNamed(name);
	if (candidates.some((path) => path !== found.path)) return { state: 'ambiguous', candidates };
	return { state: 'ready', path: found.path };
}

function extensionOf(path: string): string {
	const name = path.slice(path.lastIndexOf('/') + 1);
	const dot = name.lastIndexOf('.');
	return dot < 0 ? '' : name.slice(dot + 1).toLowerCase();
}

/** Whether a file is shown by this plugin's engine, by the host itself, or by nobody here. */
export function classifyPath(path: string): 'format' | 'native' | 'unsupported' {
	if (NATIVE_EXTENSIONS.has(extensionOf(path))) return 'native';
	return detectFormat(path) ? 'format' : 'unsupported';
}

function titleOf(path: string): string {
	return path.slice(path.lastIndexOf('/') + 1);
}

/**
 * Follows an embed to what it shows. Wiki links are resolved by the host's
 * lookup, Markdown links from the note's folder. The kind of file is judged
 * by its extension as written, so a missing file still says what it would
 * have been, and a file without an engine is left exactly as the host shows it.
 */
export function resolveEmbed(request: EmbedRequest, sourcePath: string, lookup: LinkLookup): EmbedResolution {
	const written = request.link;
	const kind = classifyPath(written);
	if (kind === 'native') return { kind: 'native' };
	if (kind === 'unsupported') return { kind: 'unsupported' };
	const format = detectFormat(written)!;
	const target = (path: string): EmbedTarget => ({ path, format, title: request.title ?? titleOf(path), size: request.size ?? {} });
	if (request.syntax === 'wiki') {
		const found = resolveWikiTarget(written, sourcePath, lookup);
		if (found.state === 'ambiguous') return { kind: 'ambiguous', candidates: found.candidates };
		if (found.state === 'missing') return { kind: 'missing', target: target(written) };
		return { kind: 'show', target: target(found.path) };
	}
	const path = resolveRelativePath(sourcePath, written);
	return path === null ? { kind: 'missing', target: target(written) } : { kind: 'show', target: target(path) };
}
