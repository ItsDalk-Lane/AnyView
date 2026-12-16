/**
 * Bounded, read-only access to an Open Packaging Conventions (OOXML) ZIP
 * container. Everything is read from the file's own bytes: no filesystem
 * access, no network, no macros, no external relationships and no XML
 * entities. The package never writes anything back.
 */
// The native entry uses the platform's own deflate streams (with a pure-JavaScript fallback) and
// ships no WebAssembly module, so nothing is ever fetched by relative path at run time.
import { configure, Uint8ArrayReader, Uint8ArrayWriter, ZipReader } from '@zip.js/zip.js/lib/zip-core-native.js';
import {
	DOMParser,
	type Document as XmlDocument,
	type Element as XmlElement,
	type Node as XmlNode,
} from '@xmldom/xmldom';
import { AppError, type Format } from '../../core/contracts';

// A preview's reading is to stay on the page's own thread: no worker of the library is started, so
// nothing outlives the view that asked for the file.
configure({ useWebWorkers: false });

export type OfficeKind = Extract<Format, 'docx' | 'xlsx' | 'pptx'>;

export type PackageLimits = {
	maxFileBytes: number;
	maxEntries: number;
	maxUncompressedBytes: number;
	maxPartBytes: number;
	maxXmlBytes: number;
	maxMediaBytes: number;
	maxImageBytes: number;
	maxImages: number;
};

export const DESKTOP_LIMITS: PackageLimits = {
	maxFileBytes: 64 * 1024 * 1024,
	maxEntries: 6000,
	maxUncompressedBytes: 160 * 1024 * 1024,
	maxPartBytes: 40 * 1024 * 1024,
	maxXmlBytes: 16 * 1024 * 1024,
	maxMediaBytes: 32 * 1024 * 1024,
	maxImageBytes: 8 * 1024 * 1024,
	maxImages: 120,
};

export const MOBILE_LIMITS: PackageLimits = {
	maxFileBytes: 32 * 1024 * 1024,
	maxEntries: 4000,
	maxUncompressedBytes: 72 * 1024 * 1024,
	maxPartBytes: 24 * 1024 * 1024,
	maxXmlBytes: 10 * 1024 * 1024,
	maxMediaBytes: 16 * 1024 * 1024,
	maxImageBytes: 6 * 1024 * 1024,
	maxImages: 60,
};

export type Relationship = {
	id: string;
	type: string;
	target: string;
};

const KIND_LABEL: Record<OfficeKind, string> = {
	docx: 'Word 文档',
	xlsx: 'Excel 工作簿',
	pptx: 'PowerPoint 演示',
};

const DEFAULT_MAIN: Record<OfficeKind, string> = {
	docx: 'word/document.xml',
	xlsx: 'xl/workbook.xml',
	pptx: 'ppt/presentation.xml',
};

const IMAGE_MIME: Record<string, string> = {
	png: 'image/png',
	jpg: 'image/jpeg',
	jpeg: 'image/jpeg',
	gif: 'image/gif',
	webp: 'image/webp',
};

/** A part's bytes and type, as far as the renderer needs them. */
type ZipEntryLike = {
	filename: string;
	directory: boolean;
	encrypted?: boolean;
	uncompressedSize?: number;
	getData?: (writer: Uint8ArrayWriter) => Promise<Uint8Array>;
};

export function localNameOf(node: { localName?: string | null; nodeName?: string | null }): string {
	const local = node.localName;
	if (local) return local;
	const name = node.nodeName ?? '';
	const colon = name.indexOf(':');
	return colon >= 0 ? name.slice(colon + 1) : name;
}

export function attrOf(element: XmlElement, name: string): string | null {
	const direct = element.getAttribute(name);
	if (direct !== null && direct !== '') return direct;
	const wanted = name.toLowerCase();
	const attrs = element.attributes;
	for (let i = 0; i < attrs.length; i++) {
		const attr = attrs.item(i);
		if (!attr) continue;
		const nodeName = attr.nodeName.toLowerCase();
		const local = localNameOf(attr).toLowerCase();
		if (nodeName === wanted || local === wanted) return attr.nodeValue ?? '';
	}
	return null;
}

/** Reads a relationship-id attribute (`r:id`, `r:embed`, ...), never confusing it with a plain `id`. */
export function relIdOf(element: XmlElement, name = 'id'): string | null {
	const attrs = element.attributes;
	for (let i = 0; i < attrs.length; i++) {
		const attr = attrs.item(i);
		if (!attr) continue;
		const nodeName = attr.nodeName.toLowerCase();
		const local = localNameOf(attr).toLowerCase();
		if (local !== name.toLowerCase()) continue;
		if (nodeName.includes(':') || nodeName === `r:${name.toLowerCase()}`) return attr.nodeValue ?? null;
	}
	const direct = element.getAttribute(`r:${name}`);
	return direct && direct !== '' ? direct : null;
}

export function childElements(element: XmlElement, name?: string): XmlElement[] {
	const result: XmlElement[] = [];
	for (let node = element.firstChild; node; node = node.nextSibling) {
		if (node.nodeType !== 1) continue;
		const child = node as XmlElement;
		if (!name || localNameOf(child) === name) result.push(child);
	}
	return result;
}

export function firstChild(element: XmlElement, name: string): XmlElement | null {
	for (let node = element.firstChild; node; node = node.nextSibling) {
		if (node.nodeType === 1 && localNameOf(node) === name) return node as XmlElement;
	}
	return null;
}

/** Every descendant element with the given local name, in document order. */
export function descendantsOf(element: XmlElement, name: string): XmlElement[] {
	const result: XmlElement[] = [];
	const stack: XmlNode[] = [element];
	while (stack.length > 0) {
		const node = stack.pop()!;
		if (node.nodeType === 1) {
			const el = node as XmlElement;
			if (el !== element && localNameOf(el) === name) result.push(el);
			const children = childElements(el);
			for (let i = children.length - 1; i >= 0; i--) stack.push(children[i]!);
		}
	}
	return result;
}

export function walkDescendants(element: XmlElement, visit: (el: XmlElement) => void): void {
	for (let node = element.firstChild; node; node = node.nextSibling) {
		if (node.nodeType !== 1) continue;
		const child = node as XmlElement;
		visit(child);
		walkDescendants(child, visit);
	}
}

export function textContentOf(element: XmlElement): string {
	let result = '';
	const stack: XmlNode[] = [element];
	const ordered: XmlNode[] = [];
	while (stack.length > 0) {
		const node = stack.pop()!;
		ordered.push(node);
		const children: XmlNode[] = [];
		for (let child = node.firstChild; child; child = child.nextSibling) children.push(child);
		for (let i = children.length - 1; i >= 0; i--) stack.push(children[i]!);
	}
	for (const node of ordered) {
		if (node.nodeType === 3 || node.nodeType === 4) result += node.nodeValue ?? '';
	}
	return result;
}

function normalizePartPath(input: string): string | null {
	let path = input.trim();
	if (!path) return null;
	try {
		path = decodeURIComponent(path);
	} catch {
		// Keep the raw path; an invalid one will fail the checks below.
	}
	path = path.replace(/\\/g, '/');
	if (path.startsWith('/')) path = path.slice(1);
	const segments: string[] = [];
	for (const segment of path.split('/')) {
		if (segment === '' || segment === '.') continue;
		if (segment === '..') return null;
		segments.push(segment);
	}
	return segments.join('/');
}

function directoryOf(partPath: string): string {
	const slash = partPath.lastIndexOf('/');
	return slash >= 0 ? partPath.slice(0, slash) : '';
}

function decodeXmlText(bytes: Uint8Array): string {
	if (bytes.length >= 2 && bytes[0] === 0xff && bytes[1] === 0xfe) {
		return new TextDecoder('utf-16le').decode(bytes.subarray(2));
	}
	if (bytes.length >= 2 && bytes[0] === 0xfe && bytes[1] === 0xff) {
		return new TextDecoder('utf-16be').decode(bytes.subarray(2));
	}
	let start = 0;
	if (bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) start = 3;
	return new TextDecoder('utf-8').decode(bytes.subarray(start));
}

function parseXmlText(text: string, label: string): XmlDocument {
	if (/<!(?:DOCTYPE|ENTITY)\b/i.test(text)) {
		throw new AppError('format-mismatch', `${label} 包含不允许的 XML 声明（DOCTYPE/ENTITY）`);
	}
	let doc: XmlDocument;
	try {
		const parser = new DOMParser({
			onError: (level: string, message: string) => {
				if (level === 'error' || level === 'fatalError') throw new Error(message);
			},
		});
		doc = parser.parseFromString(text, 'text/xml');
	} catch (error) {
		throw new AppError('format-mismatch', `${label} XML 无法解析：${error instanceof Error ? error.message : String(error)}`);
	}
	if (!doc.documentElement) throw new AppError('format-mismatch', `${label} 缺少根节点`);
	return doc;
}

export function parseXmlPart(text: string, label: string): XmlDocument {
	return parseXmlText(text, label);
}

export function rootOf(doc: XmlDocument): XmlElement {
	const root = doc.documentElement;
	if (!root) throw new AppError('format-mismatch', 'XML 缺少根节点');
	return root;
}

export function isAllowedImageType(bytes: Uint8Array): boolean {
	const png = bytes.length > 8 && bytes[0] === 0x89 && bytes[1] === 0x50 && bytes[2] === 0x4e && bytes[3] === 0x47;
	const jpeg = bytes.length > 3 && bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff;
	const gif = bytes.length > 4 && bytes[0] === 0x47 && bytes[1] === 0x49 && bytes[2] === 0x46;
	const webp = bytes.length > 12 && bytes[0] === 0x52 && bytes[1] === 0x49 && bytes[2] === 0x46 && bytes[3] === 0x46 &&
		bytes[8] === 0x57 && bytes[9] === 0x45 && bytes[10] === 0x42 && bytes[11] === 0x50;
	return png || jpeg || gif || webp;
}

function base64Of(bytes: Uint8Array): string {
	const alphabet = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/';
	let result = '';
	for (let i = 0; i < bytes.length; i += 3) {
		const a = bytes[i] ?? 0;
		const b = bytes[i + 1] ?? 0;
		const c = bytes[i + 2] ?? 0;
		const triplet = (a << 16) | (b << 8) | c;
		result += alphabet[(triplet >> 18) & 63]! + alphabet[(triplet >> 12) & 63]! +
			(i + 1 < bytes.length ? alphabet[(triplet >> 6) & 63]! : '=') +
			(i + 2 < bytes.length ? alphabet[triplet & 63]! : '=');
	}
	return result;
}

export class OoxmlPackage {
	readonly kind: OfficeKind;
	readonly limits: PackageLimits;
	mainPart: string;
	readonly warnings: string[] = [];
	private readonly entries = new Map<string, ZipEntryLike>();
	private readonly reader: ZipReader<unknown>;
	private readonly xmlCache = new Map<string, XmlDocument>();
	private readonly textCache = new Map<string, string>();
	private readonly relsCache = new Map<string, Map<string, Relationship>>();
	private readonly blobUrls = new Set<string>();
	private loadedBytes = 0;
	private mediaBytes = 0;
	private imageCount = 0;
	private closed = false;

	private constructor(kind: OfficeKind, limits: PackageLimits, mainPart: string, entries: Map<string, ZipEntryLike>, reader: ZipReader<unknown>) {
		this.kind = kind;
		this.limits = limits;
		this.mainPart = mainPart;
		this.entries = entries;
		this.reader = reader;
	}

	static async open(bytes: Uint8Array, kind: OfficeKind, limits: PackageLimits): Promise<OoxmlPackage> {
		const label = KIND_LABEL[kind];
		if (!(bytes instanceof Uint8Array) || bytes.length === 0) {
			throw new AppError('format-mismatch', `不是有效的${label}：文件为空`);
		}
		if (bytes.length > limits.maxFileBytes) {
			throw new AppError('resource-limit', `${label}超过 ${Math.round(limits.maxFileBytes / 1024 / 1024)} MB 只读预览上限`);
		}
		// Password-protected OOXML files are OLE compound files carrying EncryptedPackage/EncryptionInfo.
		if (bytes.length >= 8 && bytes[0] === 0xd0 && bytes[1] === 0xcf && bytes[2] === 0x11 && bytes[3] === 0xe0 && bytes[4] === 0xa1 && bytes[5] === 0xb1 && bytes[6] === 0x1a && bytes[7] === 0xe1) {
			const probe = new TextDecoder('utf-16le').decode(bytes.subarray(0, Math.min(bytes.length, 1024 * 1024)));
			if (/EncryptedPackage|EncryptionInfo/i.test(probe)) throw new AppError('encrypted', '文件已加密，无法读取');
			throw new AppError('format-mismatch', `不支持旧版二进制或非标准${label}`);
		}
		let entries: ZipEntryLike[];
		const reader = new ZipReader(new Uint8ArrayReader(bytes), {
			checkCrc32: true,
			useWebWorkers: false,
		});
		try {
			entries = await reader.getEntries();
		} catch {
			void reader.close().catch(() => undefined);
			throw new AppError('format-mismatch', `文件损坏或不是有效的${label}`);
		}
		try {
			if (entries.length > limits.maxEntries) {
				throw new AppError('resource-limit', `压缩包条目超过 ${limits.maxEntries} 项`);
			}
			const map = new Map<string, ZipEntryLike>();
			let declaredTotal = 0;
			for (const entry of entries) {
				const original = entry.filename.replace(/\\/g, '/');
				if (original.startsWith('/') || original.split('/').some((part) => part === '..' || part === '.')) {
					throw new AppError('format-mismatch', '压缩包包含越界路径');
				}
				if (original.includes('\0')) throw new AppError('format-mismatch', '压缩包路径无效');
				const key = original.toLowerCase();
				if (map.has(key)) throw new AppError('format-mismatch', '压缩包包含重复路径');
				if (entry.encrypted) throw new AppError('encrypted', '文件已加密，无法读取');
				map.set(key, entry);
				if (!entry.directory) declaredTotal += entry.uncompressedSize ?? 0;
			}
			if (map.has('encryptioninfo') || map.has('encryptedpackage')) {
				throw new AppError('encrypted', '文件已加密，无法读取');
			}
			if (declaredTotal > limits.maxUncompressedBytes) {
				throw new AppError('resource-limit', '压缩包解压总量超过限制');
			}
			for (const key of map.keys()) {
				if (key.endsWith('vbaproject.bin')) {
					throw new AppError('unsupported', '宏文档默认不打开，以避免执行宏或丢失代码');
				}
			}
			const contentTypes = map.get('[content_types].xml');
			if (!contentTypes) throw new AppError('format-mismatch', '缺少 [Content_Types].xml');
			const rootRels = map.get('_rels/.rels');
			if (!rootRels) throw new AppError('format-mismatch', '缺少 _rels/.rels');
			// Build a temporary package to read the content types and relationships through the same bounded reader.
			const temp = new OoxmlPackage(kind, limits, DEFAULT_MAIN[kind], map, reader);
			try {
				const contentText = await temp.readText('[Content_Types].xml');
				if (/macroenabled|vbaproject/i.test(contentText)) {
					throw new AppError('unsupported', '宏文档默认不打开，以避免执行宏或丢失代码');
				}
				const contentDoc = parseXmlText(contentText, '[Content_Types].xml');
				if (localNameOf(rootOf(contentDoc)) !== 'Types') {
					throw new AppError('format-mismatch', '不是有效的 OOXML 包');
				}
				const rootRelsMap = await temp.relationships('');
				let main = '';
				for (const rel of rootRelsMap.values()) {
					if (rel.type.endsWith('/officeDocument')) {
						main = rel.target;
						break;
					}
				}
				if (!main) main = DEFAULT_MAIN[kind];
				const mainEntry = map.get(main.toLowerCase());
				if (!mainEntry || mainEntry.directory) {
					throw new AppError('format-mismatch', `不是有效的${label}：缺少主文档部件`);
				}
				temp.mainPart = main;
				return temp;
			} catch (error) {
				temp.dispose();
				throw error;
			}
		} catch (error) {
			void reader.close().catch(() => undefined);
			throw error;
		}
	}

	get warningsList(): readonly string[] {
		return this.warnings;
	}

	private entryFor(part: string): ZipEntryLike | null {
		const normalized = normalizePartPath(part);
		if (!normalized) return null;
		return this.entries.get(normalized.toLowerCase()) ?? null;
	}

	hasPart(part: string): boolean {
		const entry = this.entryFor(part);
		return !!entry && !entry.directory;
	}

	private async readEntryBytes(part: string, maxBytes: number): Promise<Uint8Array> {
		if (this.closed) throw new AppError('cancelled', '文档已关闭');
		const normalized = normalizePartPath(part);
		if (!normalized) throw new AppError('format-mismatch', '部件路径无效');
		const entry = this.entryFor(normalized);
		if (!entry || entry.directory || !entry.getData) {
			throw new AppError('format-mismatch', `缺少部件：${normalized}`);
		}
		if ((entry.uncompressedSize ?? 0) > maxBytes) {
			throw new AppError('resource-limit', `${normalized} 超过单部件大小限制`);
		}
		let data: Uint8Array;
		try {
			data = new Uint8Array(await entry.getData(new Uint8ArrayWriter()));
		} catch {
			throw new AppError('format-mismatch', `无法读取部件：${normalized}`);
		}
		if (data.length > maxBytes) {
			throw new AppError('resource-limit', `${normalized} 超过单部件大小限制`);
		}
		this.loadedBytes += data.length;
		if (this.loadedBytes > this.limits.maxUncompressedBytes) {
			throw new AppError('resource-limit', '文档解压总量超过限制');
		}
		return data;
	}

	async readBytes(part: string): Promise<Uint8Array> {
		return this.readEntryBytes(part, this.limits.maxPartBytes);
	}

	async readText(part: string): Promise<string> {
		const normalized = normalizePartPath(part);
		if (!normalized) throw new AppError('format-mismatch', '部件路径无效');
		const key = normalized.toLowerCase();
		const cached = this.textCache.get(key);
		if (cached !== undefined) return cached;
		const bytes = await this.readEntryBytes(normalized, this.limits.maxXmlBytes);
		const text = decodeXmlText(bytes);
		if (text.length > this.limits.maxXmlBytes) {
			throw new AppError('resource-limit', `${normalized} 文本超过限制`);
		}
		this.textCache.set(key, text);
		return text;
	}

	async readXml(part: string): Promise<XmlDocument> {
		const normalized = normalizePartPath(part);
		if (!normalized) throw new AppError('format-mismatch', '部件路径无效');
		const key = normalized.toLowerCase();
		const cached = this.xmlCache.get(key);
		if (cached) return cached;
		const text = await this.readText(normalized);
		const doc = parseXmlText(text, normalized);
		this.xmlCache.set(key, doc);
		return doc;
	}

	async relationships(partPath: string): Promise<Map<string, Relationship>> {
		const normalized = partPath ? normalizePartPath(partPath) : '';
		if (normalized === null) return new Map();
		const relsPath = normalized === ''
			? '_rels/.rels'
			: `${directoryOf(normalized)}${directoryOf(normalized) ? '/' : ''}_rels/${normalized.slice(normalized.lastIndexOf('/') + 1)}.rels`;
		const cacheKey = relsPath.toLowerCase();
		const cached = this.relsCache.get(cacheKey);
		if (cached) return cached;
		const result = new Map<string, Relationship>();
		if (!this.hasPart(relsPath)) {
			this.relsCache.set(cacheKey, result);
			return result;
		}
		const doc = await this.readXml(relsPath);
		const baseDir = directoryOf(normalized);
		for (const relEl of descendantsOf(rootOf(doc), 'Relationship')) {
			const id = attrOf(relEl, 'Id');
			const rawTarget = attrOf(relEl, 'Target');
			const type = attrOf(relEl, 'Type') ?? '';
			const mode = attrOf(relEl, 'TargetMode');
			if (!id || !rawTarget) continue;
			if (mode && mode.toLowerCase() === 'external') continue;
			let target = rawTarget;
			if (target.startsWith('/')) {
				target = normalizePartPath(target) ?? '';
			} else {
				const base = baseDir ? `${baseDir}/` : '';
				// Relative relationships may climb only within the package root.
				const raw = `${base}${target}`;
				const segments: string[] = [];
				let escaped = false;
				for (const segment of raw.replace(/\\/g, '/').split('/')) {
					if (segment === '' || segment === '.') continue;
					if (segment === '..') {
						if (segments.length === 0) {
							escaped = true;
							break;
						}
						segments.pop();
					} else segments.push(segment);
				}
				target = escaped ? '' : segments.join('/');
			}
			if (!target) continue;
			result.set(id, { id, type, target });
		}
		this.relsCache.set(cacheKey, result);
		return result;
	}

	/** Reads an embedded picture as a Blob URL (or a data URL where Blob URLs are unavailable). */
	async imageUrl(partPath: string): Promise<string | null> {
		const normalized = normalizePartPath(partPath);
		if (!normalized) return null;
		const entry = this.entryFor(normalized);
		if (!entry || entry.directory) {
			this.warn(`缺少嵌入图片：${normalized}`);
			return null;
		}
		const extension = normalized.split('.').pop()?.toLowerCase() ?? '';
		const mime = IMAGE_MIME[extension];
		if (!mime) {
			this.warn(`跳过不支持的图片格式：${normalized}`);
			return null;
		}
		if (this.imageCount >= this.limits.maxImages) {
			this.warn(`嵌入图片超过 ${this.limits.maxImages} 张，其余未显示`);
			return null;
		}
		let bytes: Uint8Array;
		try {
			bytes = await this.readEntryBytes(normalized, this.limits.maxImageBytes);
		} catch (error) {
			if (error instanceof AppError && error.code === 'resource-limit') {
				this.warn(`图片超过大小限制，未显示：${normalized}`);
				return null;
			}
			throw error;
		}
		if (!isAllowedImageType(bytes)) {
			this.warn(`图片内容与类型不符，未显示：${normalized}`);
			return null;
		}
		this.mediaBytes += bytes.length;
		if (this.mediaBytes > this.limits.maxMediaBytes) {
			this.warn('嵌入图片总量超过限制，其余未显示');
			return null;
		}
		this.imageCount++;
		if (typeof Blob !== 'undefined' && typeof URL.createObjectURL === 'function') {
			const url = URL.createObjectURL(new Blob([new Uint8Array(bytes)], { type: mime }));
			this.blobUrls.add(url);
			return url;
		}
		return `data:${mime};base64,${base64Of(bytes)}`;
	}

	warn(message: string): void {
		if (!this.warnings.includes(message)) this.warnings.push(message);
	}

	dispose(): void {
		if (this.closed) return;
		this.closed = true;
		for (const url of this.blobUrls) {
			try {
				URL.revokeObjectURL(url);
			} catch {
				// URL already gone with the window.
			}
		}
		this.blobUrls.clear();
		this.xmlCache.clear();
		this.textCache.clear();
		this.relsCache.clear();
		this.entries.clear();
		void this.reader.close().catch(() => undefined);
	}
}
