/**
 * A DOCX package as the plugin's own operations read and write it. Every part
 * is kept with its bytes; a part is parsed and written back only when an
 * operation changes it, and then as a tree: nothing here finds or replaces
 * anything by matching the text of a whole part.
 */
import { Uint8ArrayReader, Uint8ArrayWriter, ZipReader, ZipWriter } from '@zip.js/zip.js';
import { DOMParser, XMLSerializer, type Node } from '@xmldom/xmldom';
import { AppError } from '../../core/contracts';

/** A parsed part, and an element of it, as the XML library gives them. */
export type XmlDocument = import('@xmldom/xmldom').Document;
export type XmlElement = import('@xmldom/xmldom').Element;

/** The vocabularies a Word package is written in. Nodes are found by these, never by a prefix. */
export const NS = {
	w: 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
	w14: 'http://schemas.microsoft.com/office/word/2010/wordml',
	w15: 'http://schemas.microsoft.com/office/word/2012/wordml',
	/** The durable ids of the paragraphs of comments, as Word 2016 and later write them. */
	w16cid: 'http://schemas.microsoft.com/office/word/2016/wordml/cid',
	/** What Word 2018 and later adds to a comment, as the date it was made. */
	w16cex: 'http://schemas.microsoft.com/office/word/2018/wordml/cex',
	r: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
	relationship: 'http://schemas.openxmlformats.org/package/2006/relationships',
	contentType: 'http://schemas.openxmlformats.org/package/2006/content-types',
	wp: 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
	a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
	c: 'http://schemas.openxmlformats.org/drawingml/2006/chart',
	m: 'http://schemas.openxmlformats.org/officeDocument/2006/math',
	v: 'urn:schemas-microsoft-com:vml',
	o: 'urn:schemas-microsoft-com:office:office',
	mc: 'http://schemas.openxmlformats.org/markup-compatibility/2006',
} as const;

/** Relationship types a Word package uses; an operation names the one it means. */
export const REL = {
	officeDocument: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument',
	styles: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles',
	numbering: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering',
	settings: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings',
	header: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/header',
	footer: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer',
	image: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
	chart: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart',
	package: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/package',
	comments: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments',
	footnotes: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes',
	endnotes: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes',
	theme: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme',
	fontTable: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable',
	commentsExtended: 'http://schemas.microsoft.com/office/2011/relationships/commentsExtended',
	commentsIds: 'http://schemas.microsoft.com/office/2016/09/relationships/commentsIds',
	commentsExtensible: 'http://schemas.microsoft.com/office/2018/10/relationships/commentsExtensible',
	people: 'http://schemas.microsoft.com/office/2012/relationships/people',
	hyperlink: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink',
} as const;

export const CONTENT_TYPE = {
	xml: 'application/xml',
	header: 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml',
	footer: 'application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml',
	comments: 'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml',
	commentsExtended: 'application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml',
	commentsIds: 'application/vnd.openxmlformats-officedocument.wordprocessingml.commentsIds+xml',
	commentsExtensible: 'application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtensible+xml',
	people: 'application/vnd.openxmlformats-officedocument.wordprocessingml.people+xml',
	chart: 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml',
	workbook: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
	png: 'image/png',
	jpeg: 'image/jpeg',
	gif: 'image/gif',
	bmp: 'image/bmp',
	webp: 'image/webp',
	tiff: 'image/tiff',
	svg: 'image/svg+xml',
} as const;

/** The units a Word document is measured in. */
export const TWIPS_PER_INCH = 1440;
export const EMU_PER_INCH = 914400;
export const CSS_PX_PER_INCH = 96;
export const twipsToEmu = (twips: number): number => Math.round((twips / TWIPS_PER_INCH) * EMU_PER_INCH);
export const emuToTwips = (emu: number): number => Math.round((emu / EMU_PER_INCH) * TWIPS_PER_INCH);
export const inchesToTwips = (inches: number): number => Math.round(inches * TWIPS_PER_INCH);
export const inchesToEmu = (inches: number): number => Math.round(inches * EMU_PER_INCH);
/** Twips as the width a page is shown at on screen, before zoom. */
export const twipsToPx = (twips: number): number => (twips / TWIPS_PER_INCH) * CSS_PX_PER_INCH;

const DECLARATION = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
const decoder = new TextDecoder('utf-8', { fatal: false, ignoreBOM: true });

/** The main document part of a package, read from its root relationships. */
export function mainPartOf(pkg: DocxPackage): string {
	const root = pkg.xml('_rels/.rels');
	const office = root ? childrenIn(root.documentElement, NS.relationship, 'Relationship').find((one) => one.getAttribute('Type') === REL.officeDocument) : undefined;
	const target = office?.getAttribute('Target');
	if (!target) throw new AppError('format-mismatch', '包缺少主文档关系');
	return joinPart('', target);
}

/** The name of the relationships part of a part; null for the package root's own. */
export function relsOf(part: string): string {
	if (part === '_rels/.rels') return part;
	const cut = part.lastIndexOf('/');
	return `${part.slice(0, cut + 1)}_rels/${part.slice(cut + 1)}.rels`;
}

/** Where a relationship target leads, relative to the part that owns it. Targets may climb with `..` inside the package. */
export function joinPart(part: string, target: string): string {
	const absolute = target.startsWith('/');
	const segments = (absolute ? [] : part.split('/').slice(0, -1)).concat((absolute ? target.slice(1) : target).split('/'));
	const out: string[] = [];
	for (const segment of segments) {
		if (segment === '' || segment === '.') continue;
		if (segment === '..') {
			if (out.length === 0) throw new AppError('format-mismatch', '关系目标越出包根');
			out.pop();
			continue;
		}
		out.push(segment);
	}
	return out.join('/');
}

/** The target that leads from one part to another, as Word writes it: relative, climbing with `..` when needed. */
export function relativePart(from: string, to: string): string {
	const base = from.split('/').slice(0, -1);
	const goal = to.split('/');
	let shared = 0;
	while (shared < base.length && shared < goal.length && base[shared] === goal[shared]) shared += 1;
	return [...base.slice(shared).map(() => '..'), ...goal.slice(shared)].join('/');
}

/** Whether a part is an XML part by its name, which is how Word decides too. */
export const isXmlPart = (name: string): boolean => /\.(xml|rels)$/i.test(name);

/** The elements among a node's children that are in a vocabulary and named so. */
export function childrenIn(node: Node | null, namespace: string, local: string): XmlElement[] {
	const found: XmlElement[] = [];
	if (!node) return found;
	for (let index = 0; index < node.childNodes.length; index++) {
		const child = node.childNodes.item(index);
		if (child && child.nodeType === 1 && (child as XmlElement).localName === local && (child as XmlElement).namespaceURI === namespace) found.push(child as XmlElement);
	}
	return found;
}

/** The first child in a vocabulary with a name, or null. */
export function childIn(node: Node | null, namespace: string, local: string): XmlElement | null {
	return childrenIn(node, namespace, local)[0] ?? null;
}

/** Every element below a node, in document order. */
export function elementsIn(node: Node | null, namespace: string, local: string): XmlElement[] {
	const root = node && node.nodeType === 9 ? (node as XmlDocument).documentElement : (node as XmlElement | null);
	if (!root) return [];
	return Array.from<XmlElement>(root.getElementsByTagNameNS(namespace, local));
}

/** Every element of a tree, in document order, by walking it: where a lookup by name is not enough. */
export function everyElement(root: Node | null): XmlElement[] {
	const out: XmlElement[] = [];
	const visit = (node: Node): void => {
		for (let index = 0; index < node.childNodes.length; index++) {
			const child = node.childNodes.item(index);
			if (!child || child.nodeType !== 1) continue;
			out.push(child as XmlElement);
			visit(child);
		}
	};
	if (root) visit(root);
	return out;
}

/** The text an element holds directly, which for `w:t` is the text of a run. */
export function textOf(node: Node | null): string {
	if (!node) return '';
	let text = '';
	for (let index = 0; index < node.childNodes.length; index++) {
		const child = node.childNodes.item(index);
		if (child && (child.nodeType === 3 || child.nodeType === 4)) text += child.nodeValue ?? '';
	}
	return text;
}

/** The vocabulary of namespace declarations themselves. */
const XMLNS = 'http://www.w3.org/2000/xmlns/';

/** A vocabulary declared on the root of a document when it is missing, so nodes and attributes can be added in it. */
export function declare(doc: XmlDocument, prefix: string, namespace: string): void {
	const root = doc.documentElement;
	if (!root) return;
	const name = prefix === '' ? 'xmlns' : `xmlns:${prefix}`;
	// Declared the way a parser registers a prefix; a plain attribute would be declared a second time when written.
	if (!root.hasAttribute(name)) root.setAttributeNS(XMLNS, name, namespace);
}

/** The root element of a parsed document; a part that was parsed always has one. */
export function rootOf(doc: XmlDocument): XmlElement {
	const root = doc.documentElement;
	if (!root) throw new AppError('format-mismatch', 'XML 缺少根节点');
	return root;
}

/** An element in a vocabulary, added as the last child of its parent. Without a prefix it is in the root's default vocabulary. */
export function appendTo(doc: XmlDocument, parent: Node, prefix: string, namespace: string, local: string): XmlElement {
	declare(doc, prefix, namespace);
	const created = doc.createElementNS(namespace, prefix === '' ? local : `${prefix}:${local}`);
	parent.appendChild(created);
	return created;
}

/** An element in a vocabulary put in front of a parent's existing children, as `w:pPr` and `w:rPr` must be. */
export function prependTo(doc: XmlDocument, parent: XmlElement, prefix: string, namespace: string, local: string): XmlElement {
	declare(doc, prefix, namespace);
	const created = doc.createElementNS(namespace, `${prefix}:${local}`);
	parent.insertBefore(created, parent.firstChild);
	return created;
}

/** A Word attribute's value as written (`w:val`, or the same under another prefix); null when it is not there. */
export const attr = (element: XmlElement | null, local: string): string | null =>
	element ? element.getAttributeNS(NS.w, local) || element.getAttribute(local) || null : null;

/** Sets a Word attribute, declaring the `w` vocabulary on the root when the document came without it. */
export function setAttr(doc: XmlDocument, element: XmlElement, local: string, value: string | null): void {
	if (value === null) {
		element.removeAttributeNS(NS.w, local);
		element.removeAttribute(`w:${local}`);
		return;
	}
	declare(doc, 'w', NS.w);
	element.setAttributeNS(NS.w, `w:${local}`, value);
}

/** Sets an attribute of any vocabulary by prefix, declaring the vocabulary on the root when it is missing. */
export function setAttrIn(doc: XmlDocument, element: XmlElement, prefix: string, namespace: string, local: string, value: string): void {
	declare(doc, prefix, namespace);
	element.setAttributeNS(namespace, `${prefix}:${local}`, value);
}

/** The child of a paragraph or run that holds its properties, made if it is missing; it is always the first child. */
export function propertiesOf(doc: XmlDocument, owner: XmlElement, local: 'pPr' | 'rPr'): XmlElement {
	const existing = childIn(owner, NS.w, local);
	if (existing) return existing;
	return prependTo(doc, owner, 'w', NS.w, local);
}

/** An id that no element of a document uses under an attribute, numbered from the lowest. */
export function unusedNumber(taken: Iterable<number>, first = 1): number {
	const used = new Set(taken);
	let id = first;
	while (used.has(id)) id += 1;
	return id;
}

export class DocxPackage {
	private constructor(readonly parts: Map<string, Uint8Array>) {}

	/** The parts that were parsed, as trees; from then on a part is written from its tree. */
	private readonly trees = new Map<string, XmlDocument>();

	/** Opens a package from its bytes. The container itself was checked before; this keeps every part as it is. */
	static async open(bytes: Uint8Array): Promise<DocxPackage> {
		const reader = new ZipReader(new Uint8ArrayReader(bytes), { useWebWorkers: false, checkCrc32: true });
		const parts = new Map<string, Uint8Array>();
		try {
			for (const entry of await reader.getEntries()) {
				if (entry.directory) continue;
				const data = await entry.getData?.(new Uint8ArrayWriter());
				if (data) parts.set(entry.filename.replace(/\\/g, '/'), data);
			}
		} catch (error) {
			throw new AppError('format-mismatch', error instanceof Error ? error.message : '无法读取 Word 包');
		} finally {
			await reader.close().catch(() => undefined);
		}
		return new DocxPackage(parts);
	}

	static empty(): DocxPackage {
		return new DocxPackage(new Map());
	}

	has(name: string): boolean {
		return this.parts.has(name);
	}

	bytesOf(name: string): Uint8Array | null {
		const tree = this.trees.get(name);
		// A part that was parsed is written from its tree, whatever was changed in it since.
		if (tree) return new TextEncoder().encode(serializeXml(tree));
		return this.parts.get(name) ?? null;
	}

	/** The text of a part, read as UTF-8 whatever its declaration says, as Word writes it; from its tree once it was parsed. */
	text(name: string): string {
		const tree = this.trees.get(name);
		if (tree) return serializeXml(tree);
		const bytes = this.parts.get(name);
		if (!bytes) throw new AppError('format-mismatch', `包缺少部件 ${name}`);
		return decoder.decode(bytes);
	}

	setText(name: string, text: string): void {
		this.trees.delete(name);
		this.parts.set(name, new TextEncoder().encode(text));
	}

	add(name: string, bytes: Uint8Array): void {
		if (this.parts.has(name)) throw new AppError('format-mismatch', `部件 ${name} 已存在`);
		this.trees.delete(name);
		this.parts.set(name, bytes);
	}

	remove(name: string): void {
		this.trees.delete(name);
		this.parts.delete(name);
	}

	/**
	 * A part as a tree. It is the same tree from one call to the next until the
	 * part is written or replaced, so a node found in it is found again. A part
	 * with a document type or an entity declaration is refused before it is parsed.
	 */
	xml(name: string): XmlDocument | null {
		const bytes = this.parts.get(name);
		if (!bytes) return null;
		let tree = this.trees.get(name);
		if (!tree) {
			tree = parseXml(decoder.decode(bytes), name);
			this.trees.set(name, tree);
		}
		return tree;
	}

	/** A part kept as a tree; it is written into the package from the tree, with the declaration Word writes. */
	setXml(name: string, doc: XmlDocument): void {
		this.parts.set(name, new Uint8Array());
		this.trees.set(name, doc);
	}

	/** The relationships of a part as a tree; a part without relationships gives an empty document of them. */
	relationships(part: string): XmlDocument {
		const name = relsOf(part);
		return this.xml(name) ?? parseXml(`<Relationships xmlns="${NS.relationship}"/>`, name);
	}

	/** Adds a relationship to a part and gives its id. The target is taken as written for that part. */
	addRelationship(part: string, type: string, target: string, targetMode?: 'External'): string {
		const doc = this.relationships(part);
		const root = rootOf(doc);
		const taken = new Set(childrenIn(root, NS.relationship, 'Relationship').map((one) => one.getAttribute('Id') ?? ''));
		let number = 1;
		while (taken.has(`rId${number}`)) number += 1;
		const id = `rId${number}`;
		const relationship = appendTo(doc, root, '', NS.relationship, 'Relationship');
		relationship.setAttribute('Id', id);
		relationship.setAttribute('Type', type);
		relationship.setAttribute('Target', target);
		if (targetMode) relationship.setAttribute('TargetMode', targetMode);
		this.setXml(relsOf(part), doc);
		return id;
	}

	/** The relationship of a part with an id, or null. */
	relationship(part: string, id: string): XmlElement | null {
		const doc = this.relationships(part);
		return childrenIn(doc.documentElement, NS.relationship, 'Relationship').find((one) => one.getAttribute('Id') === id) ?? null;
	}

	/** The part a relationship of a part leads to, or null when the relationship or the part is missing. */
	targetOf(part: string, id: string): string | null {
		const relationship = this.relationship(part, id);
		const target = relationship?.getAttribute('Target');
		if (!relationship || !target) return null;
		return joinPart(part, target);
	}

	/** The relationships of a part that have a type, with their ids and targets; every relationship when the type is empty. */
	relationshipsOfType(part: string, type: string): Array<{ id: string; target: string }> {
		const doc = this.relationships(part);
		return childrenIn(doc.documentElement, NS.relationship, 'Relationship')
			.filter((one) => type === '' || one.getAttribute('Type') === type)
			.map((one) => ({ id: one.getAttribute('Id') ?? '', target: one.getAttribute('Target') ?? '' }));
	}

	/** A part no longer exists, with the relationships that led to it. */
	removeRelationship(part: string, id: string): void {
		const name = relsOf(part);
		const doc = this.relationships(part);
		for (const one of childrenIn(doc.documentElement, NS.relationship, 'Relationship')) {
			if (one.getAttribute('Id') === id) one.parentNode?.removeChild(one);
		}
		if (childrenIn(doc.documentElement, NS.relationship, 'Relationship').length === 0) {
			this.trees.delete(name);
			this.parts.delete(name);
		} else this.setXml(name, doc);
	}

	/** Forgets the content type of a part that is gone. The types of extensions stay for the parts that still have them. */
	undeclareContentType(partName: string): void {
		const name = '[Content_Types].xml';
		const doc = this.xml(name);
		if (!doc) return;
		for (const one of childrenIn(rootOf(doc), NS.contentType, 'Override')) {
			if (one.getAttribute('PartName') === `/${partName}`) one.parentNode?.removeChild(one);
		}
		this.setXml(name, doc);
	}

	/** Registers a part or an extension in the content types when it is not registered yet. */
	declareContentType(entry: { partName: string; contentType: string } | { extension: string; contentType: string }): void {
		const name = '[Content_Types].xml';
		const doc = this.xml(name) ?? parseXml(`<Types xmlns="${NS.contentType}"/>`, name);
		const root = rootOf(doc);
		if ('partName' in entry) {
			const declared = childrenIn(root, NS.contentType, 'Override').some((one) => one.getAttribute('PartName') === `/${entry.partName}`);
			if (declared) return;
			const override = appendTo(doc, root, '', NS.contentType, 'Override');
			override.setAttribute('PartName', `/${entry.partName}`);
			override.setAttribute('ContentType', entry.contentType);
		} else {
			const declared = childrenIn(root, NS.contentType, 'Default').some((one) => one.getAttribute('Extension')?.toLowerCase() === entry.extension.toLowerCase());
			if (declared) return;
			const fallback = appendTo(doc, root, '', NS.contentType, 'Default');
			fallback.setAttribute('Extension', entry.extension.toLowerCase());
			fallback.setAttribute('ContentType', entry.contentType);
		}
		this.setXml(name, doc);
	}

	/** A part name with a number that nothing in the package uses, in a folder: `header3.xml` for `word/`. */
	unusedName(folder: string, stem: string, extension: string): string {
		let number = 1;
		while (this.parts.has(`${folder}/${stem}${number}.${extension}`)) number += 1;
		return `${folder}/${stem}${number}.${extension}`;
	}

	/** The package as the bytes of a container, every part in the order it was read and new ones after them. */
	async bytes(): Promise<Uint8Array> {
		const encoder = new TextEncoder();
		for (const [name, tree] of this.trees) this.parts.set(name, encoder.encode(serializeXml(tree)));
		this.trees.clear();
		const writer = new ZipWriter(new Uint8ArrayWriter(), { useWebWorkers: false });
		for (const [name, data] of this.parts) await writer.add(name, new Uint8ArrayReader(data));
		try {
			return await writer.close();
		} catch (error) {
			throw new AppError('export-failed', error instanceof Error ? error.message : '无法写出 Word 包');
		}
	}
}

/** Parses a part's text. A document type or an entity declaration is refused, as is anything that does not parse. */
/** The relationship of every part that leads to a part, whether anything shows it or not. */
export function relationshipsTo(pkg: DocxPackage, part: string, target: string): string[] {
	return pkg.relationshipsOfType(part, '')
		.filter((one) => joinPart(part, one.target) === target)
		.map((one) => one.id);
}

/**
 * How many times the parts of the package show a part: the uses, in every
 * XML part, of every relationship that leads to it. A picture, a chart or an
 * embedded workbook is shown through a relationship id, as an attribute of
 * the relationship vocabulary.
 */
export function usesOf(pkg: DocxPackage, target: string): number {
	let uses = 0;
	for (const part of pkg.parts.keys()) {
		if (!isXmlPart(part)) continue;
		const ids = pkg.relationshipsOfType(part, '')
			.filter((one) => joinPart(part, one.target) === target)
			.map((one) => one.id);
		if (ids.length === 0) continue;
		const doc = pkg.xml(part);
		if (!doc) continue;
		for (const element of everyElement(doc)) {
			for (const name of ['embed', 'link', 'id', 'pict']) {
				const value = element.getAttributeNS(NS.r, name);
				if (value && ids.includes(value)) uses += 1;
			}
		}
	}
	return uses;
}

export function parseXml(text: string, label: string): XmlDocument {
	if (/<!DOCTYPE|<!ENTITY/i.test(text)) throw new AppError('format-mismatch', `${label} 含有文档类型或实体声明`);
	// The engine writes a drawing without the declarations of its vocabularies after some edits; they are put back first.
	let doc: XmlDocument | null = attempt(declareDropped(text));
	// A part that was right as it was, or that keeps a prefix no vocabulary of Word answers to.
	if (!doc) doc = attempt(text);
	if (!doc) throw new AppError('format-mismatch', `${label} XML 无法解析`);
	for (let index = 0; index < doc.childNodes.length; index++) {
		const node = doc.childNodes.item(index);
		if (node && node.nodeType === 1 && (node as XmlElement).localName === 'parsererror') throw new AppError('format-mismatch', `${label} XML 无法解析`);
	}
	return doc;
}

/** A part as a tree, or null when it does not parse. The parser is kept quiet: what it would print is said here, once, as the document's own error. */
function attempt(text: string): XmlDocument | null {
	try {
		const doc = new DOMParser({ onError: () => true }).parseFromString(text, 'text/xml');
		// The parser throws on malformed text; some versions report it as an element instead.
		return doc.documentElement?.localName === 'parsererror' || !doc.documentElement ? null : doc;
	} catch {
		return null;
	}
}

/** The vocabularies of the names a Word part uses, each under the one prefix Word and the engine write it with. */
const KNOWN_PREFIXES: Record<string, string> = {
	w: NS.w,
	w14: NS.w14,
	w15: NS.w15,
	r: NS.r,
	wp: NS.wp,
	wp14: 'http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing',
	wp15: 'http://schemas.microsoft.com/office/word/2012/wordprocessingDrawing',
	a: NS.a,
	pic: 'http://schemas.openxmlformats.org/drawingml/2006/picture',
	c: NS.c,
	m: NS.m,
	mc: NS.mc,
	v: NS.v,
	o: NS.o,
	w10: 'urn:schemas-microsoft-com:office:word',
	wne: 'urn:schemas-microsoft-com:office:word',
	wps: 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape',
	wpg: 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup',
	wpi: 'http://schemas.microsoft.com/office/word/2010/wordprocessingInk',
	cx: 'http://schemas.microsoft.com/office/drawing/2014/chartex',
};

/**
 * Declares, on the root element, every vocabulary the part uses by a prefix
 * the root does not declare. The engine writes a drawing without the
 * declarations of its vocabularies after some edits, or with them on one
 * drawing and not on the next. The prefix of each of these vocabularies has
 * one meaning in a Word package, so the declaration is known; one declared
 * deeper in the part is declared again on the root with the same meaning. A
 * prefix that is not one of them is left alone, and the parser refuses the
 * part.
 */
export function declareDropped(text: string): string {
	// The root element's start tag ends at its first `>`; its attribute values hold none.
	const root = text.indexOf('>', text.indexOf('<', text.startsWith('<?') ? text.indexOf('?>') : 0));
	if (root < 0) return text;
	const declared = new Set(Array.from(text.slice(0, root).matchAll(/xmlns:([A-Za-z_][\w.-]*)\s*=/g)).map((one) => one[1]!));
	const missing = new Set<string>();
	for (const match of text.matchAll(/<\/?([A-Za-z_][\w.-]*):[A-Za-z_]/g)) {
		if (!declared.has(match[1]!) && match[1]! in KNOWN_PREFIXES) missing.add(match[1]!);
	}
	for (const match of text.matchAll(/\s([A-Za-z_][\w.-]*):[A-Za-z_][\w.-]*\s*=/g)) {
		if (!declared.has(match[1]!) && match[1]! in KNOWN_PREFIXES) missing.add(match[1]!);
	}
	if (missing.size === 0) return text;
	const declarations = [...missing].map((prefix) => ` xmlns:${prefix}="${KNOWN_PREFIXES[prefix]}"`).join('');
	return `${text.slice(0, root)}${declarations}${text.slice(root)}`;
}

/** A tree as the text of a part: one declaration, then the root element as it was. */
export function serializeXml(doc: XmlDocument): string {
	const body = new XMLSerializer().serializeToString(doc).replace(/^<\?xml[^>]*\?>\s*/, '');
	return DECLARATION + body;
}
