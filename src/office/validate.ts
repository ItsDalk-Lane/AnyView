import { Uint8ArrayReader, Uint8ArrayWriter, ZipReader } from '@zip.js/zip.js';
import { DOMParser, type Document as XmlDocument, type Element as XmlElement } from '@xmldom/xmldom';
import { AppError, type Format } from '../core/contracts';
import { sha256Hex } from '../core/bytes';

export type OfficeKind = Extract<Format, 'docx' | 'xlsx' | 'pptx'>;

export type PartInfo = { name: string; hash: string; size: number; contentType: string | null };

export type OoxmlInfo = {
	kind: OfficeKind;
	encrypted: boolean;
	macro: boolean;
	signed: boolean;
	mainPart: string;
	contentType: string;
	parts: Map<string, PartInfo>;
	entryCount: number;
	totalBytes: number;
};

type Limits = {
	maxEntries: number;
	maxTotalBytes: number;
	maxPartBytes: number;
};

export const DEFAULT_LIMITS: Limits = {
	maxEntries: 8000,
	maxTotalBytes: 256 * 1024 * 1024,
	maxPartBytes: 128 * 1024 * 1024,
};

export const MOBILE_LIMITS: Limits = {
	maxEntries: 8000,
	maxTotalBytes: 80 * 1024 * 1024,
	maxPartBytes: 64 * 1024 * 1024,
};

const MAIN_TYPES: Record<OfficeKind, { strict: string; macro: string }> = {
	docx: {
		strict: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml',
		macro: 'application/vnd.ms-word.document.macroEnabled.main+xml',
	},
	xlsx: {
		strict: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
		macro: 'application/vnd.ms-excel.sheet.macroEnabled.main+xml',
	},
	pptx: {
		strict: 'application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml',
		macro: 'application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml',
	},
};

function elementsByLocalName(doc: XmlDocument, name: string): XmlElement[] {
	const results: XmlElement[] = [];
	const visit = (element: XmlElement): void => {
		if (element.localName === name || element.nodeName === name) results.push(element);
		const children = element.childNodes;
		for (let i = 0; i < children.length; i++) {
			const child = children.item(i);
			if (child && child.nodeType === 1) visit(child as XmlElement);
		}
	};
	if (doc.documentElement) visit(doc.documentElement);
	return results;
}

function parseXml(text: string, label: string): XmlDocument {
	const parser = new DOMParser();
	const doc = parser.parseFromString(text, 'text/xml');
	const errors = elementsByLocalName(doc, 'parsererror');
	if (errors.length > 0) throw new AppError('format-mismatch', `${label} XML 无法解析`);
	if (!doc.documentElement) throw new AppError('format-mismatch', `${label} 缺少根节点`);
	return doc;
}

function normalizePartPath(target: string): string {
	let path = target.trim();
	try {
		path = decodeURIComponent(path);
	} catch {
		// Keep the raw path; it will fail the segment checks below if invalid.
	}
	path = path.replace(/\\/g, '/');
	if (path.startsWith('/')) path = path.slice(1);
	const segments: string[] = [];
	for (const segment of path.split('/')) {
		if (segment === '' || segment === '.') continue;
		if (segment === '..') throw new AppError('format-mismatch', 'OOXML 关系目标越出包根');
		segments.push(segment);
	}
	return segments.join('/');
}

function relationshipTarget(base: string, target: string): string {
	if (target.startsWith('/')) return normalizePartPath(target);
	// A relationship part lives in `X/_rels/name.rels`; its targets resolve
	// against `X`. The package root relationship part resolves against root.
	let directory = '';
	if (base !== '_rels/.rels') {
		const marker = base.lastIndexOf('/_rels/');
		directory = marker >= 0 ? base.slice(0, marker) : '';
	}
	return normalizePartPath(directory ? `${directory}/${target}` : target);
}

function contentTypeOf(partName: string, defaults: Map<string, string>, overrides: Map<string, string>): string | null {
	const override = overrides.get(partName);
	if (override) return override;
	const extension = partName.split('/').pop()?.split('.').pop()?.toLowerCase() ?? '';
	return defaults.get(extension) ?? null;
}

/**
 * Opens an OOXML container in a bounded read, verifies CRCs, content types and
 * root relationships, and hashes every part for later preservation checks.
 */
export async function inspectOoxml(
	bytes: Uint8Array,
	kind: OfficeKind,
	limits: Limits = DEFAULT_LIMITS,
): Promise<OoxmlInfo> {
	const reader = new ZipReader(new Uint8ArrayReader(bytes), {
		checkCrc32: true,
		useWebWorkers: false,
	});
	try {
		const entries = await reader.getEntries();
		if (entries.length > limits.maxEntries) {
			throw new AppError('resource-limit', `压缩包条目超过 ${limits.maxEntries} 项`);
		}
		const names = new Map<string, string>();
		let declaredTotal = 0;
		for (const entry of entries) {
		const original = entry.filename;
		const normalized = original.replace(/\\/g, '/');
		if (normalized.startsWith('/') || normalized.split('/').some((part) => part === '..' || part === '.')) {
			throw new AppError('format-mismatch', '压缩包包含越界路径');
		}
		const key = normalized.toLowerCase();
	if (names.has(key)) throw new AppError('format-mismatch', '压缩包包含重复规范路径');
		names.set(key, normalized);
		if (!entry.directory) declaredTotal += entry.uncompressedSize ?? 0;
	}
		if (declaredTotal > limits.maxTotalBytes) {
			throw new AppError('resource-limit', '压缩包解压总量超过限制');
		}
	const encrypted = names.has('encryptioninfo') || names.has('encryptedpackage');
		if (encrypted) {
			return {
				kind,
				encrypted: true,
				macro: false,
				signed: false,
				mainPart: '',
				contentType: '',
				parts: new Map(),
				entryCount: entries.length,
				totalBytes: bytes.length,
			};
		}
		const texts = new Map<string, string>();
		const parts = new Map<string, PartInfo>();
		let actualTotal = 0;
		for (const entry of entries) {
			if (entry.directory) continue;
			const fileEntry = entry as typeof entry & { getData?: (writer: Uint8ArrayWriter) => Promise<Uint8Array> };
			if (!fileEntry.getData) continue;
			const writer = new Uint8ArrayWriter();
			const data = await fileEntry.getData(writer);
			if (data.length > limits.maxPartBytes) {
				throw new AppError('resource-limit', `${entry.filename} 单部件超过限制`);
			}
			actualTotal += data.length;
			if (actualTotal > limits.maxTotalBytes) {
				throw new AppError('resource-limit', '压缩包实际解压量超过限制');
			}
			const name = entry.filename.replace(/\\/g, '/');
			const hash = sha256Hex(data);
			parts.set(name, { name, hash, size: data.length, contentType: null });
			if (
				name === '[Content_Types].xml' ||
				name === '_rels/.rels' ||
				(name.startsWith('word/_rels/') || name.startsWith('xl/_rels/') || name.startsWith('ppt/_rels/')) ||
				(name.endsWith('.xml') && data.length <= 2 * 1024 * 1024)
			) {
				texts.set(name, new TextDecoder().decode(data));
			}
		}
		const contentTypesText = texts.get('[Content_Types].xml');
		const rootRelsText = texts.get('_rels/.rels');
		if (!contentTypesText) throw new AppError('format-mismatch', '缺少 [Content_Types].xml');
		if (!rootRelsText) throw new AppError('format-mismatch', '缺少 _rels/.rels');
		const contentDoc = parseXml(contentTypesText, '[Content_Types].xml');
		const defaults = new Map<string, string>();
		const overrides = new Map<string, string>();
		for (const element of elementsByLocalName(contentDoc, 'Default')) {
			const extension = element.getAttribute('Extension')?.toLowerCase();
			const type = element.getAttribute('ContentType');
			if (extension && type) defaults.set(extension, type);
		}
		for (const element of elementsByLocalName(contentDoc, 'Override')) {
			const partName = element.getAttribute('PartName');
			const type = element.getAttribute('ContentType');
			if (partName && type) overrides.set(normalizePartPath(partName), type);
		}
		for (const part of parts.values()) {
			part.contentType = contentTypeOf(part.name, defaults, overrides);
		}
		const macro = [...defaults.values(), ...overrides.values()].some((type) => type.toLowerCase().includes('macroenabled'));
		if (macro) {
			return {
				kind,
				encrypted: false,
				macro: true,
				signed: false,
				mainPart: '',
				contentType: '',
				parts,
				entryCount: entries.length,
				totalBytes: actualTotal,
			};
		}
		const rootDoc = parseXml(rootRelsText, '_rels/.rels');
		const officeRelationship = elementsByLocalName(rootDoc, 'Relationship')
			.find((element) => (element.getAttribute('Type') ?? '').endsWith('/officeDocument'));
		if (!officeRelationship) throw new AppError('format-mismatch', '缺少 officeDocument 关系');
		const target = officeRelationship.getAttribute('Target');
		if (!target) throw new AppError('format-mismatch', 'officeDocument 关系缺少目标');
		const mainPart = relationshipTarget('_rels/.rels', target);
			const mainType = overrides.get(mainPart) ?? contentTypeOf(mainPart, defaults, overrides);
		if (!parts.has(mainPart)) throw new AppError('format-mismatch', '主部件不存在');
		if (!mainType) throw new AppError('format-mismatch', '主部件缺少内容类型');
		const expected = MAIN_TYPES[kind];
		if (mainType !== expected.strict && mainType !== expected.macro) {
			throw new AppError('format-mismatch', '主部件类型与扩展名不符');
		}
		const signed =
			[...parts.keys()].some((name) => name.startsWith('_xmlsignatures/')) ||
			[...overrides.values()].some((type) => type.toLowerCase().includes('digital-signature'));
		return {
			kind,
			encrypted: false,
			macro: false,
			signed,
		mainPart,
			contentType: mainType,
			parts,
			entryCount: entries.length,
			totalBytes: actualTotal,
		};
	} catch (error) {
		if (error instanceof AppError) throw error;
		throw new AppError('format-mismatch', `无法读取 OOXML 压缩包：${error instanceof Error ? error.message : String(error)}`);
	} finally {
		await reader.close().catch(() => undefined);
	}
}

/** Content types that a given engine is known to rewrite when saving. */
const MUTABLE_TYPES: Record<OfficeKind, RegExp> = {
	docx: /wordprocessingml|wordprocessingml|relationships|core-properties|extended-properties|custom-properties|annotation|drawing|chart|image|font|theme|comments|people|document.main|styles|numbering|settings/i,
	xlsx: /spreadsheetml|relationships|core-properties|extended-properties|drawing|chart|image|theme|pivot|table|comment|calcchain/i,
	pptx: /presentationml|relationships|core-properties|extended-properties|drawing|chart|image|theme|comment|notes|slide/i,
};

function isUnknownPart(kind: OfficeKind, part: PartInfo): boolean {
	const type = part.contentType ?? '';
	if (!type) return true;
	// Package infrastructure parts are always handled by the engine.
	if (part.name === '[Content_Types].xml' || part.name.endsWith('.rels')) return false;
	if (!MUTABLE_TYPES[kind].test(type)) return true;
	return false;
}

/** The one part an engine stamps afresh with every export, and in it the stamp: when the package was last modified. */
const STAMPED_PART = 'docprops/core.xml';
const LAST_MODIFIED = /<dcterms:modified\b[^>]*>[^<]*<\/dcterms:modified>/g;

/** One part of a package, as it is stored; null when the package has no such part. */
async function partOf(bytes: Uint8Array, name: string): Promise<Uint8Array | null> {
	const reader = new ZipReader(new Uint8ArrayReader(bytes), { checkCrc32: true, useWebWorkers: false });
	try {
		for (const entry of await reader.getEntries()) {
			if (entry.directory || entry.filename.replace(/\\/g, '/').toLowerCase() !== name.toLowerCase()) continue;
			const fileEntry = entry as typeof entry & { getData?: (writer: Uint8ArrayWriter) => Promise<Uint8Array> };
			return fileEntry.getData ? fileEntry.getData(new Uint8ArrayWriter()) : null;
		}
		return null;
	} finally {
		await reader.close();
	}
}

const withoutStamp = (bytes: Uint8Array): string => new TextDecoder().decode(bytes).replace(LAST_MODIFIED, '');

/**
 * Whether two packages are one draft: every part the same, or different only in when the package says it was
 * last modified. An engine stamps each export with the time it was made, so one draft exported twice is not
 * the same bytes; it is one version all the same, and is kept once. Anything else that differs — a part, a
 * name, a package that does not open — makes two drafts of them.
 */
export async function sameOfficeDraft(first: Uint8Array, second: Uint8Array, kind: OfficeKind): Promise<boolean> {
	try {
		const [a, b] = await Promise.all([inspectOoxml(first, kind), inspectOoxml(second, kind)]);
		if (a.encrypted !== b.encrypted || a.parts.size !== b.parts.size) return false;
		let stamped: string | null = null;
		for (const [name, part] of a.parts) {
			const other = b.parts.get(name);
			if (!other) return false;
			if (part.hash === other.hash) continue;
			if (name.toLowerCase() !== STAMPED_PART) return false;
			stamped = name;
		}
		if (!stamped) return true;
		const [x, y] = await Promise.all([partOf(first, stamped), partOf(second, stamped)]);
		return x !== null && y !== null && withoutStamp(x) === withoutStamp(y);
	} catch {
		return false;
	}
}

export type StructureComparison = {
	problems: string[];
	unknownChanged: string[];
	signed: boolean;
};

/** Compares a base and candidate package without trusting the engine's own save. */
export function compareOoxml(base: OoxmlInfo, next: OoxmlInfo): StructureComparison {
	const problems: string[] = [];
	const unknownChanged: string[] = [];
	if (base.kind !== next.kind) problems.push('格式不一致');
	if (next.encrypted || next.macro) problems.push('候选文件已加密或启用宏');
	if (base.mainPart !== next.mainPart && !next.mainPart) problems.push('候选缺少主部件');
	for (const [name, part] of base.parts) {
		if (isUnknownPart(base.kind, part)) {
			const candidate = next.parts.get(name);
			if (!candidate || candidate.hash !== part.hash) unknownChanged.push(name);
		}
	}
	if (base.signed) {
		problems.push('原件含签名，签名范围内的普通写回可能使其失效');
	}
	if (next.entryCount > DEFAULT_LIMITS.maxEntries) problems.push('候选压缩包条目超限');
	return { problems, unknownChanged, signed: base.signed };
}

/**
 * What a candidate's declaration of its changes leaves unexplained, as reasons to refuse it by; nothing
 * when the declaration covers all that differs from the base.
 *
 * `document` and `structure` say the engine rewrote the document, which covers every part that is the
 * engine's to rewrite. A part's path says that part alone was changed: a change to any other part is then
 * named, as is a path that is in neither package. What an unknown part does is not asked of the
 * declaration; that is for the copy-only verdict to say.
 */
export function unexplainedChanges(base: OoxmlInfo, next: OoxmlInfo, declared: readonly string[]): string[] {
	if (declared.includes('document') || declared.includes('structure')) return [];
	const names = new Set([...base.parts.keys(), ...next.parts.keys()]);
	const parts = declared.filter((name) => names.has(name));
	if (parts.length === 0) {
		const said = declared.length > 0 ? `（声明的是 ${declared.join('、')}，都不是文档的修改）` : '';
		return [`候选未声明任何文档修改${said}`];
	}
	const reasons = [...names]
		.filter((name) => {
		const before = base.parts.get(name);
		const after = next.parts.get(name);
			// The same in both, or in neither.
			if (before?.hash === after?.hash) return false;
			return !isUnknownPart(base.kind, (before ?? after)!) && !parts.includes(name);
		})
		.map((name) => `候选改动了未声明的部件：${name}`);
	const notThere = declared.filter((name) => !names.has(name));
	if (notThere.length > 0) reasons.push(`候选声明了包里没有的部件：${notThere.join('、')}`);
	return reasons;
}
