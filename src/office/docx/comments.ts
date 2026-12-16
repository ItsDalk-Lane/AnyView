/**
 * Comments: what each one says, the text it is anchored to, and how they are
 * changed in the package.
 *
 * The engine inserts a comment by the text it is anchored to, where that
 * text is found once in its paragraph; it answers a reply and marks one
 * resolved. It has no way to anchor a comment to a range that is chosen, as
 * one that crosses paragraphs or covers text a paragraph holds twice, nor to
 * change what a comment says, to reopen it or to take it away. Those are done
 * here, as Word writes them: the start of the range, its end and the
 * reference in the text, the comment under the same id, and the reply and
 * the resolved state in the part Word keeps them in.
 */
import type { Node as XmlNode } from '@xmldom/xmldom';
import { AppError } from '../../core/contracts';
import { ensureParagraphIds, storyParts } from './normalize';
import { CONTENT_TYPE, NS, REL, appendTo, attr, childIn, childrenIn, elementsIn, joinPart, mainPartOf, relativePart, rootOf, setAttr, setAttrIn, type DocxPackage, type XmlElement, type XmlDocument } from './package';

const XML_SPACE = 'http://www.w3.org/XML/1998/namespace';
const DECLARATION = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';

/** A comment as the package has it. */
export type CommentAt = {
	id: number;
	author: string;
	date: string | null;
	initials: string | null;
	/** What it says, one line a paragraph. */
	paragraphs: string[];
	/** The id of its last paragraph, by which the part of the replies and the resolved state knows it; null when it has none. */
	paraId: string | null;
	/** The comment it answers; null for the first of a thread. */
	parent: number | null;
	/** Whether the thread is resolved. */
	done: boolean;
};

/** A place the text of a paragraph is put when it is changed: the run, what the run holds, and which character of it. */
type Place = { run: XmlElement; node: XmlElement; index: number };

/** Where a comment range begins or ends in the text a paragraph shows. */
type Mark = { kind: 'start' | 'end'; id: string; at: number };

export type ShownText = { paragraph: XmlElement; text: string; places: Place[]; marks: Mark[] };

/** What a run holds that the page shows as one character of its own, not as text. */
const OBJECTS = new Set(['drawing', 'pict', 'object', 'sym', 'footnoteReference', 'endnoteReference', 'commentReference', 'contentPart', 'oMath', 'oMathPara']);

/**
 * What a paragraph shows as the document stands with its revisions taken
 * in: the text of its runs, a tab and a line break as their characters, one
 * object character for a picture, a note or a comment reference, nothing for
 * what was deleted or for the instructions of a field. Where each character
 * is found is told with it, and where the ranges of comments begin and end.
 */
export function shownTextOf(paragraph: XmlElement): ShownText {
	const characters: string[] = [];
	const places: Place[] = [];
	const marks: Mark[] = [];
	const add = (what: string, run: XmlElement, node: XmlElement, index: number): void => {
		characters.push(what);
		places.push({ run, node, index });
	};
	const walk = (node: XmlNode, deleted: boolean): void => {
		for (let child = node.firstChild; child; child = child.nextSibling) {
			if (child.nodeType !== 1) continue;
			const element = child as XmlElement;
			const local = element.localName ?? '';
			if (local === 'del' || local === 'moveFrom') walk(element, true);
			else if (local === 'r') hold(element, deleted);
			else if (local === 'commentRangeStart') marks.push({ kind: 'start', id: attr(element, 'id') ?? '', at: characters.length });
			else if (local === 'commentRangeEnd') marks.push({ kind: 'end', id: attr(element, 'id') ?? '', at: characters.length });
			else walk(element, deleted);
		}
	};
	const hold = (run: XmlElement, deleted: boolean): void => {
		for (let child = run.firstChild; child; child = child.nextSibling) {
			if (child.nodeType !== 1) continue;
			const held = child as XmlElement;
			const local = held.localName ?? '';
			if (local === 't') {
				if (deleted) continue;
				const value = held.textContent ?? '';
				for (let index = 0; index < value.length; index++) add(value.charAt(index), run, held, index);
			} else if (local === 'tab' || local === 'ptab') add('\t', run, held, 0);
			else if (local === 'cr' || (local === 'br' && (attr(held, 'type') ?? 'textWrapping') === 'textWrapping')) add('\n', run, held, 0);
			else if (local === 'noBreakHyphen') add('\u2011', run, held, 0);
			else if (local === 'softHyphen') add('\u00AD', run, held, 0);
			else if (OBJECTS.has(local)) add('\uFFFC', run, held, 0);
		}
	};
	walk(paragraph, false);
	return { paragraph, text: characters.join(''), places, marks };
}

/** What a run holds after its properties. */
const heldOf = (run: XmlElement): XmlElement[] => {
	const out: XmlElement[] = [];
	for (let index = 0; index < run.childNodes.length; index++) {
		const one = run.childNodes.item(index);
		if (one && one.nodeType === 1 && (one as XmlElement).localName !== 'rPr') out.push(one as XmlElement);
	}
	return out;
};

/** The last run of a paragraph in the order it is read; null when it has none. */
const lastRunOf = (paragraph: XmlElement): XmlElement | null => elementsIn(paragraph, NS.w, 'r').at(-1) ?? null;

/**
 * Cuts a run in two: a new run, with the same properties, takes from a
 * character of what the run holds on, and is put after it. Gives the new run.
 */
function cutRun(doc: XmlDocument, run: XmlElement, at: number, from: number): XmlElement {
	const tail = run.cloneNode(false) as XmlElement;
	const properties = childIn(run, NS.w, 'rPr');
	if (properties) tail.appendChild(properties.cloneNode(true));
	const held = heldOf(run);
	const node = held[at];
	if (node && from > 0) {
		const rest = node.cloneNode(false) as XmlElement;
		const value = node.textContent ?? '';
		for (const half of [rest, node]) half.setAttributeNS(XML_SPACE, 'xml:space', 'preserve');
		rest.textContent = value.slice(from);
		node.textContent = value.slice(0, from);
		tail.appendChild(rest);
	}
	// Appending a node that is elsewhere takes it from there.
	for (const one of held.slice(from > 0 ? at + 1 : at)) tail.appendChild(one);
	run.parentNode?.insertBefore(tail, run.nextSibling);
	return tail;
}

/** The run a character of a paragraph is the last of, the run cut after the character when it held more; null when the place is the paragraph's end and it has no run. */
function runEndingAt(doc: XmlDocument, shown: ShownText, place: number): XmlElement | null {
	if (place === shown.text.length) return lastRunOf(shown.paragraph);
	const one = shown.places[place]!;
	const held = heldOf(one.run);
	const length = one.node.localName === 't' ? (one.node.textContent ?? '').length : 1;
	// The character ends the run: nothing to cut.
	if (one.index === length - 1 && held.at(-1) === one.node) return one.run;
	cutRun(doc, one.run, held.indexOf(one.node), one.index + 1);
	return one.run;
}

/** The run a character of a paragraph is the first of, the run cut before the character when it held more. */
function runBeginningAt(doc: XmlDocument, shown: ShownText, place: number): XmlElement {
	const one = shown.places[place]!;
	const held = heldOf(one.run);
	// The character begins the run: nothing to cut.
	if (one.index === 0 && held[0] === one.node) return one.run;
	return cutRun(doc, one.run, held.indexOf(one.node), one.index);
}

/** The part that holds the comments, by the relationship of the main document; null when the document has none. */
export function commentsPart(pkg: DocxPackage): string | null {
	const main = mainPartOf(pkg);
	const one = pkg.relationshipsOfType(main, REL.comments)[0];
	const found = one ? joinPart(main, one.target) : null;
	return found && pkg.has(found) ? found : null;
}

/** A part the main document relates to by a relationship type, made with the root it has when it is empty when the document has none; named as Word names it, without a number. */
function auxiliaryPart(pkg: DocxPackage, stem: string, root: string, relationship: string, contentType: string): string {
	const main = mainPartOf(pkg);
	const one = pkg.relationshipsOfType(main, relationship)[0];
	const found = one ? joinPart(main, one.target) : null;
	if (found && pkg.has(found)) return found;
	const folder = main.includes('/') ? main.slice(0, main.lastIndexOf('/')) : '';
	const plain = `${folder}/${stem}.xml`;
	const name = pkg.has(plain) ? pkg.unusedName(folder, stem, 'xml') : plain;
	pkg.setText(name, DECLARATION + root);
	pkg.addRelationship(main, relationship, relativePart(main, name));
	pkg.declareContentType({ partName: name, contentType });
	return name;
}

/** The comments part, made with an empty root when the document has none. */
const ensureCommentsPart = (pkg: DocxPackage): string => auxiliaryPart(pkg, 'comments', `<w:comments xmlns:w="${NS.w}"/>`, REL.comments, CONTENT_TYPE.comments);

/** The part of the replies and the resolved states, made with an empty root when the document has none. */
const ensureExtendedPart = (pkg: DocxPackage): string => auxiliaryPart(pkg, 'commentsExtended', `<w15:commentsEx xmlns:w15="${NS.w15}"/>`, REL.commentsExtended, CONTENT_TYPE.commentsExtended);

/** What the part of the replies and the resolved states says, by the id of the paragraph of the comment it is told of. */
function extrasOf(pkg: DocxPackage): Map<string, { done: boolean; parent: string | null }> {
	const out = new Map<string, { done: boolean; parent: string | null }>();
	const main = mainPartOf(pkg);
	const one = pkg.relationshipsOfType(main, REL.commentsExtended)[0];
	const name = one ? joinPart(main, one.target) : null;
	const doc = name && pkg.has(name) ? pkg.xml(name) : null;
	if (!doc) return out;
	for (const each of childrenIn(rootOf(doc), NS.w15, 'commentEx')) {
		const paraId = each.getAttributeNS(NS.w15, 'paraId');
		if (paraId) out.set(paraId, { done: each.getAttributeNS(NS.w15, 'done') === '1', parent: each.getAttributeNS(NS.w15, 'paraIdParent') || null });
	}
	return out;
}

/** The comment elements of the comments part, in its order. */
const commentElements = (doc: XmlDocument): XmlElement[] => childrenIn(rootOf(doc), NS.w, 'comment');

/** The comment element of an id; undefined when the document has none such. */
function commentElementIn(pkg: DocxPackage, id: number): { name: string; doc: XmlDocument; element: XmlElement } | null {
	const name = commentsPart(pkg);
	const doc = name ? pkg.xml(name) : null;
	const element = doc ? commentElements(doc).find((one) => Number(attr(one, 'id')) === id) : undefined;
	return name && doc && element ? { name, doc, element } : null;
}

/** The comments of the document in the order it has them. */
export function commentsIn(pkg: DocxPackage): CommentAt[] {
	const name = commentsPart(pkg);
	const doc = name ? pkg.xml(name) : null;
	if (!doc) return [];
	const extras = extrasOf(pkg);
	const read = commentElements(doc).map((element) => {
		const paragraphs = childrenIn(element, NS.w, 'p');
		const paraId = paragraphs.at(-1)?.getAttributeNS(NS.w14, 'paraId') || null;
		const extra = paraId ? extras.get(paraId) : undefined;
		return {
			id: Number(attr(element, 'id') ?? Number.NaN),
			author: attr(element, 'author') ?? '',
			date: attr(element, 'date'),
			initials: attr(element, 'initials'),
			paragraphs: paragraphs.map((one) => elementsIn(one, NS.w, 't').map((held) => held.textContent ?? '').join('')),
			paraId,
			parentParaId: extra?.parent ?? null,
			done: extra?.done ?? false,
		};
	});
	const byParaId = new Map(read.filter((one) => one.paraId !== null).map((one) => [one.paraId, one.id]));
	return read.map(({ parentParaId, ...one }) => ({ ...one, parent: parentParaId ? (byParaId.get(parentParaId) ?? null) : null }));
}

/** An id no comment has: one more than the greatest, from zero. */
export function nextCommentId(pkg: DocxPackage): number {
	return commentsIn(pkg).reduce((greatest, one) => Math.max(greatest, one.id), -1) + 1;
}

/** Where a comment's range begins in a paragraph: before the character at an offset of what the paragraph shows, or at the paragraph's end. Gives the marker. */
export function markCommentStart(doc: XmlDocument, paragraph: XmlElement, offset: number, id: number): XmlElement {
	const shown = shownTextOf(paragraph);
	if (offset < 0 || offset > shown.text.length) throw new AppError('unsupported', '批注的位置超出了这段文字');
	const start = doc.createElementNS(NS.w, 'w:commentRangeStart');
	setAttr(doc, start, 'id', String(id));
	if (offset < shown.text.length) {
		const first = runBeginningAt(doc, shown, offset);
		first.parentNode?.insertBefore(start, first);
	} else paragraph.appendChild(start);
	return start;
}

/**
 * Where a comment's range ends in a paragraph: after the character before an
 * offset of what the paragraph shows. The reference goes with the end of the
 * range as a whole, not with the end a paragraph has because the range goes
 * on in the next one. With the marker of a range that began at the same
 * place, the end comes right after it.
 */
export function markCommentEnd(doc: XmlDocument, paragraph: XmlElement, offset: number, id: number, options: { after?: XmlElement; reference?: boolean } = {}): void {
	const shown = shownTextOf(paragraph);
	if (offset < 0 || offset > shown.text.length) throw new AppError('unsupported', '批注的位置超出了这段文字');
	const end = doc.createElementNS(NS.w, 'w:commentRangeEnd');
	setAttr(doc, end, 'id', String(id));
	// What is put, in its order: the end, and the reference when the range ends here.
	const putting: XmlElement[] = [end];
	if (options.reference !== false) {
		const reference = doc.createElementNS(NS.w, 'w:r');
		const properties = doc.createElementNS(NS.w, 'w:rPr');
		const style = doc.createElementNS(NS.w, 'w:rStyle');
		style.setAttributeNS(NS.w, 'w:val', 'CommentReference');
		properties.appendChild(style);
		reference.appendChild(properties);
		const mark = doc.createElementNS(NS.w, 'w:commentReference');
		setAttr(doc, mark, 'id', String(id));
		reference.appendChild(mark);
		putting.push(reference);
	}
	const put = (holder: XmlElement | null, before?: XmlElement | null): void => {
		const parent = holder?.parentNode ?? before?.parentNode ?? paragraph;
		// Each after the one before it.
		for (const one of putting) {
			if (holder) {
				parent.insertBefore(one, holder.nextSibling);
				holder = one;
			} else if (before) parent.insertBefore(one, before);
			else parent.appendChild(one);
		}
	};
	if (options.after?.parentNode) return put(options.after);
	// The range ends where the text begins: before the paragraph's first run.
	if (offset === 0) return put(null, elementsIn(paragraph, NS.w, 'r')[0] ?? null);
	put(runEndingAt(doc, shown, offset - 1));
}

/** Where a comment is anchored: the part, and the offsets of the start and the end in what their paragraphs show. */
export type CommentAnchor = { part: string; from: { paragraph: XmlElement; offset: number }; to: { paragraph: XmlElement; offset: number } };

/** What a new comment says and who says it; `parent` makes it a reply. */
export type CommentWriting = { author: string; date: string; text: string; parent?: number };

/**
 * The markers of a comment's range, as Word writes them: the range begins
 * where it enters its first paragraph, and ends, with its reference, where
 * it leaves its last; the paragraphs in between have no marker of their own.
 */
function markComment(doc: XmlDocument, anchor: CommentAnchor, id: number): void {
	const paragraphs = elementsIn(doc, NS.w, 'p');
	const first = paragraphs.indexOf(anchor.from.paragraph);
	const last = paragraphs.indexOf(anchor.to.paragraph);
	if (first < 0 || last < 0) throw new AppError('unsupported', '找不到批注所在的段落');
	const [from, to] = first <= last ? [anchor.from, anchor.to] : [anchor.to, anchor.from];
	// The end is written before the start, so that the run it cuts does not move what the start is put before.
	if (from.paragraph === to.paragraph && from.offset === to.offset) {
		const start = markCommentStart(doc, from.paragraph, from.offset, id);
		markCommentEnd(doc, to.paragraph, to.offset, id, { after: start });
		return;
	}
	markCommentEnd(doc, to.paragraph, to.offset, id);
	markCommentStart(doc, from.paragraph, from.offset, id);
}

/**
 * A comment anchored to a range of text, as Word writes one: its start, end
 * and reference in the text, the comment under the same id, and its entries
 * in the parts Word 2013 and later keep the replies, the resolved state, the
 * durable ids and the dates in. Gives its id.
 */
export function addComment(pkg: DocxPackage, anchor: CommentAnchor, comment: CommentWriting): number {
	const parent = comment.parent === undefined ? null : commentElementIn(pkg, comment.parent);
	// Refused before anything is written, so that a refused reply leaves no half of a comment behind.
	if (comment.parent !== undefined && !parent) throw new AppError('unsupported', '要回复的批注已经不在了');
	const story = pkg.xml(anchor.part);
	if (!story) throw new AppError('unsupported', '找不到批注所在的文字');
	// The markers are written first: what cannot be anchored leaves no comment behind.
	markComment(story, anchor, nextCommentId(pkg));
	pkg.setXml(anchor.part, story);
	const id = nextCommentId(pkg);
	const name = ensureCommentsPart(pkg);
	const doc = pkg.xml(name)!;
	const element = appendComment(doc, comment);
	setAttr(doc, element, 'id', String(id));
	rootOf(doc).appendChild(element);
	pkg.setXml(name, doc);
	ensureParagraphIds(pkg);
	const paraId = lastParagraphIdOf(element);
	if (paraId === null) return id;
	const parentParaId = parent ? lastParagraphIdOf(parent.element) : null;
	const extendedName = ensureExtendedPart(pkg);
	const extended = pkg.xml(extendedName)!;
	rootOf(extended).appendChild(commentElementWith(extended, 'w15', NS.w15, 'commentEx', [
		['paraId', paraId],
		['done', '0'],
		...(parentParaId ? [['paraIdParent', parentParaId] as [string, string]] : []),
	]));
	pkg.setXml(extendedName, extended);
	const durable = nextDurableId(pkg);
	const idsName = auxiliaryPart(pkg, 'commentsIds', `<w16cid:commentsIds xmlns:w16cid="${NS.w16cid}"/>`, REL.commentsIds, CONTENT_TYPE.commentsIds);
	const ids = pkg.xml(idsName)!;
	rootOf(ids).appendChild(commentElementWith(ids, 'w16cid', NS.w16cid, 'commentId', [
		['paraId', paraId],
		['durableId', durable],
	]));
	pkg.setXml(idsName, ids);
	const extensibleName = auxiliaryPart(pkg, 'commentsExtensible', `<w16cex:commentsExtensible xmlns:w16cex="${NS.w16cex}"/>`, REL.commentsExtensible, CONTENT_TYPE.commentsExtensible);
	const extensible = pkg.xml(extensibleName)!;
	rootOf(extensible).appendChild(commentElementWith(extensible, 'w16cex', NS.w16cex, 'commentExtensible', [
		['durableId', durable],
		['dateUtc', comment.date],
	]));
	pkg.setXml(extensibleName, extensible);
	return id;
}

/** An element in one of Word's extension vocabularies, with its attributes in the same vocabulary; made but not put anywhere. */
function commentElementWith(doc: XmlDocument, prefix: string, namespace: string, local: string, attributes: Array<[string, string]>): XmlElement {
	const element = doc.createElementNS(namespace, `${prefix}:${local}`);
	for (const [name, value] of attributes) setAttrIn(doc, element, prefix, namespace, name, value);
	return element;
}

/** The id of the last paragraph of a comment; null when it has none. */
function lastParagraphIdOf(element: XmlElement): string | null {
	return childrenIn(element, NS.w, 'p').at(-1)?.getAttributeNS(NS.w14, 'paraId') || null;
}

/** A comment with one paragraph for each line of what it says, as Word writes a new one; it is not put anywhere yet. */
function appendComment(doc: XmlDocument, comment: CommentWriting): XmlElement {
	const element = doc.createElementNS(NS.w, 'w:comment');
	setAttr(doc, element, 'author', comment.author);
	setAttr(doc, element, 'date', comment.date);
	const initials = initialsOf(comment.author);
	if (initials) setAttr(doc, element, 'initials', initials);
	for (const line of comment.text === '' ? [''] : comment.text.split('\n')) {
		const paragraph = doc.createElementNS(NS.w, 'w:p');
		element.appendChild(paragraph);
		const run = doc.createElementNS(NS.w, 'w:r');
		paragraph.appendChild(run);
		if (paragraph === element.firstChild) {
			const mark = doc.createElementNS(NS.w, 'w:r');
			const properties = doc.createElementNS(NS.w, 'w:rPr');
			const style = doc.createElementNS(NS.w, 'w:rStyle');
			style.setAttributeNS(NS.w, 'w:val', 'CommentReference');
			properties.appendChild(style);
			mark.appendChild(properties);
			mark.appendChild(doc.createElementNS(NS.w, 'w:annotationRef'));
			paragraph.insertBefore(mark, run);
		}
		const shown = doc.createElementNS(NS.w, 'w:t');
		shown.setAttributeNS(XML_SPACE, 'xml:space', 'preserve');
		shown.textContent = line;
		run.appendChild(shown);
	}
	return element;
}

/** The initials of an author as Word takes them: the capital letters and digits of the name, at most two; none for a name without any. */
export function initialsOf(author: string): string | null {
	const letters = author.match(/[A-Z0-9]/g) ?? [];
	return letters.length > 0 ? letters.slice(0, 2).join('') : null;
}

/** An id no comment's durable id is, as eight hex digits. */
function nextDurableId(pkg: DocxPackage): string {
	const taken = new Set<string>();
	const main = mainPartOf(pkg);
	const one = pkg.relationshipsOfType(main, REL.commentsIds)[0];
	const name = one ? joinPart(main, one.target) : null;
	const doc = name && pkg.has(name) ? pkg.xml(name) : null;
	if (doc) for (const each of childrenIn(rootOf(doc), NS.w16cid, 'commentId')) taken.add(each.getAttributeNS(NS.w16cid, 'durableId') ?? '');
	let number = 0x10000000;
	while (taken.has(number.toString(16).toUpperCase())) number += 1;
	return number.toString(16).toUpperCase();
}

/** Puts a text as what a comment says: one paragraph a line, the first keeping its properties and its reference mark. An empty text leaves it with the mark alone. */
export function setCommentText(pkg: DocxPackage, id: number, text: string): void {
	const found = commentElementIn(pkg, id);
	if (!found) throw new AppError('unsupported', '文档里没有这条批注');
	const { name, doc, element } = found;
	const old = childrenIn(element, NS.w, 'p');
	const first = old[0] ?? appendTo(doc, element, 'w', NS.w, 'p');
	// The reference mark of the first paragraph stays, and the first run of text gives its properties to the new text.
	const mark = old[0] ? (childrenIn(old[0], NS.w, 'r').find((run) => childIn(run, NS.w, 'annotationRef')) ?? null) : null;
	const textRun = old[0] ? (childrenIn(old[0], NS.w, 'r').find((run) => run !== mark) ?? null) : null;
	const properties = textRun ? childIn(textRun, NS.w, 'rPr') : null;
	// The part of the replies and the resolved states knows the comment by the id of its last paragraph: that id goes to the new last paragraph.
	const lastId = old.at(-1)?.getAttributeNS(NS.w14, 'paraId') || null;
	for (const one of old) if (one !== first) element.removeChild(one);
	for (const node of Array.from(first.childNodes)) {
		if (node.nodeType !== 1) continue;
		const one = node as XmlElement;
		if (one.localName === 'pPr' || one === mark) continue;
		first.removeChild(one);
	}
	const lines = text === '' ? [''] : text.split('\n');
	const made: XmlElement[] = [];
	lines.forEach((line, index) => {
		const paragraph = index === 0 ? first : appendTo(doc, element, 'w', NS.w, 'p');
		made.push(paragraph);
		if (line === '') return;
		const run = appendTo(doc, paragraph, 'w', NS.w, 'r');
		if (properties) run.appendChild(properties.cloneNode(true));
		const shown = appendTo(doc, run, 'w', NS.w, 't');
		shown.setAttributeNS(XML_SPACE, 'xml:space', 'preserve');
		shown.textContent = line;
	});
	const last = made.at(-1)!;
	if (last !== first && lastId) {
		if (first.getAttributeNS(NS.w14, 'paraId') === lastId) first.removeAttributeNS(NS.w14, 'paraId');
		setAttrIn(doc, last, 'w14', NS.w14, 'paraId', lastId);
	}
	pkg.setXml(name, doc);
	// A paragraph that has no id now gets one.
	ensureParagraphIds(pkg);
}

/**
 * Says whether the thread a comment is in is resolved, as Word keeps it: on
 * the first comment of the thread, in the part of the replies and the
 * resolved states, which is made with an entry for every comment when the
 * document has none.
 */
export function setCommentDone(pkg: DocxPackage, id: number, done: boolean): void {
	const before = commentsIn(pkg);
	const one = before.find((each) => each.id === id);
	if (!one) throw new AppError('unsupported', '文档里没有这条批注');
	const head = one.parent === null ? one : (before.find((each) => each.id === one.parent) ?? one);
	ensureParagraphIds(pkg);
	const paraId = elementParaId(pkg, head.id);
	if (!paraId) throw new AppError('unsupported', '这条批注的段落没有标识，无法记录解决状态');
	const name = ensureExtendedPart(pkg);
	const doc = pkg.xml(name)!;
	const root = rootOf(doc);
	const entryOf = (para: string): XmlElement | undefined => childrenIn(root, NS.w15, 'commentEx').find((each) => each.getAttributeNS(NS.w15, 'paraId') === para);
	// Every comment gets its entry, so that a thread is told of the one it answers.
	for (const each of before) {
		if (!each.paraId || entryOf(each.paraId)) continue;
		const parent = each.parent === null ? null : before.find((other) => other.id === each.parent)?.paraId;
		const entry = commentElementWith(doc, 'w15', NS.w15, 'commentEx', [
			['paraId', each.paraId],
			['done', each.done ? '1' : '0'],
			...(parent ? [['paraIdParent', parent] as [string, string]] : []),
		]);
		root.appendChild(entry);
	}
	const entry = entryOf(paraId) ?? commentElementWith(doc, 'w15', NS.w15, 'commentEx', [['paraId', paraId]]);
	if (entry.parentNode === null) root.appendChild(entry);
	setAttrIn(doc, entry, 'w15', NS.w15, 'done', done ? '1' : '0');
	pkg.setXml(name, doc);
}

/** The id of the last paragraph of a comment, once every paragraph has one; null when the comment is gone. */
function elementParaId(pkg: DocxPackage, id: number): string | null {
	const found = commentElementIn(pkg, id);
	return found ? lastParagraphIdOf(found.element) : null;
}

/** The texts a comment is anchored to, in the order of the document: one for each stretch of its range, joined across the paragraphs it covers. */
export function commentAnchors(pkg: DocxPackage, id: number): Array<{ part: string; paraId: string | null; text: string }> {
	/** One stretch of a range within a paragraph: its text, whether it runs to the paragraph's end, and whether it starts at its beginning. */
	type Stretch = { part: string; paraId: string | null; text: string; toEnd: boolean; fromStart: boolean };
	const stretches: Stretch[] = [];
	for (const part of storyParts(pkg)) {
		const doc = pkg.xml(part);
		if (!doc) continue;
		const open = new Map<string, { paraId: string | null; text: string; fromStart: boolean }>();
		for (const paragraph of elementsIn(doc, NS.w, 'p')) {
			const shown = shownTextOf(paragraph);
			let at = 0;
			for (const mark of shown.marks) {
				for (const one of open.values()) one.text += shown.text.slice(at, mark.at);
				at = mark.at;
				if (mark.kind === 'start') open.set(mark.id, { paraId: paragraph.getAttributeNS(NS.w14, 'paraId') || null, text: '', fromStart: mark.at === 0 });
				else {
					const one = open.get(mark.id);
					if (one && mark.id === String(id)) stretches.push({ part, paraId: one.paraId, text: one.text, toEnd: mark.at === shown.text.length, fromStart: one.fromStart });
					open.delete(mark.id);
				}
			}
			// A range a paragraph does not close goes on in the next one, across the paragraph's end.
			for (const one of open.values()) one.text += shown.text.slice(at) + '\n';
		}
	}
	// Stretches that meet at a paragraph's end, as Word marks a range across paragraphs, are one range over the two.
	const out: Stretch[] = [];
	for (const one of stretches) {
		const before = out.at(-1);
		if (before && before.part === one.part && before.toEnd && one.fromStart) {
			before.text += '\n' + one.text;
			before.toEnd = one.toEnd;
		} else out.push({ ...one });
	}
	return out.map(({ part, paraId, text }) => ({ part, paraId, text }));
}

/** The ids of the markers of comments the document no longer has, in every story. */
export function danglingCommentMarkers(pkg: DocxPackage): string[] {
	const known = new Set(commentsIn(pkg).map((one) => String(one.id)));
	const dangling = new Set<string>();
	for (const part of storyParts(pkg)) {
		const doc = pkg.xml(part);
		if (!doc) continue;
		for (const local of ['commentRangeStart', 'commentRangeEnd', 'commentReference']) {
			for (const one of elementsIn(doc, NS.w, local)) {
				const id = attr(one, 'id') ?? '';
				if (!known.has(id)) dangling.add(id);
			}
		}
	}
	return [...dangling];
}

/** Takes the markers of comments away from every story: the runs that hold their references go with them. */
function takeMarkers(pkg: DocxPackage, ids: Set<string>): void {
	for (const part of storyParts(pkg)) {
		const doc = pkg.xml(part);
		if (!doc) continue;
		let changed = false;
		for (const local of ['commentRangeStart', 'commentRangeEnd', 'commentReference']) {
			for (const one of elementsIn(doc, NS.w, local)) {
				if (!ids.has(attr(one, 'id') ?? '')) continue;
				const run = one.parentNode as XmlElement | null;
				if (local === 'commentReference') run?.parentNode?.removeChild(run);
				else one.parentNode?.removeChild(one);
				changed = true;
			}
		}
		if (changed) pkg.setXml(part, doc);
	}
}

/**
 * Takes a comment away with everything that tells of it: the replies when it
 * is the first of a thread, its markers in the text, and its entries in the
 * parts of the replies, the durable ids and the dates. A marker that is left
 * without a comment goes too. Gives the ids that went.
 */
export function removeComment(pkg: DocxPackage, id: number): number[] {
	const before = commentsIn(pkg);
	if (!before.some((one) => one.id === id)) return [];
	const gone = new Set<number>([id]);
	// The replies of a thread go with its first comment, and the replies to those.
	for (let grew = true; grew; ) {
		grew = false;
		for (const one of before) {
			if (one.parent !== null && gone.has(one.parent) && !gone.has(one.id)) {
				gone.add(one.id);
				grew = true;
			}
		}
	}
	const name = commentsPart(pkg);
	const doc = name ? pkg.xml(name) : null;
	if (!name || !doc) return [];
	const root = rootOf(doc);
	const paraIds = new Set<string>();
	for (const element of commentElements(doc)) {
		if (!gone.has(Number(attr(element, 'id')))) continue;
		for (const paragraph of childrenIn(element, NS.w, 'p')) {
			const paraId = paragraph.getAttributeNS(NS.w14, 'paraId');
			if (paraId) paraIds.add(paraId);
		}
		root.removeChild(element);
	}
	pkg.setXml(name, doc);
	// The entries that tell of those paragraphs go from the three parts, the durable ids read before theirs do.
	const main = mainPartOf(pkg);
	const durableIds = new Set<string>();
	const forget = (relationship: string, namespace: string, local: string, match: (element: XmlElement) => boolean, remember?: (element: XmlElement) => void): void => {
		const one = pkg.relationshipsOfType(main, relationship)[0];
		const part = one ? joinPart(main, one.target) : null;
		const tree = part && pkg.has(part) ? pkg.xml(part) : null;
		if (!part || !tree) return;
		for (const each of childrenIn(rootOf(tree), namespace, local)) {
			if (!match(each)) continue;
			remember?.(each);
			each.parentNode?.removeChild(each);
		}
		pkg.setXml(part, tree);
	};
	forget(REL.commentsIds, NS.w16cid, 'commentId', (each) => paraIds.has(each.getAttributeNS(NS.w16cid, 'paraId') ?? ''), (each) => durableIds.add(each.getAttributeNS(NS.w16cid, 'durableId') ?? ''));
	forget(REL.commentsExtended, NS.w15, 'commentEx', (each) => paraIds.has(each.getAttributeNS(NS.w15, 'paraId') ?? ''));
	forget(REL.commentsExtensible, NS.w16cex, 'commentExtensible', (each) => durableIds.has(each.getAttributeNS(NS.w16cex, 'durableId') ?? ''));
	const markers = new Set([...gone].map(String));
	for (const one of danglingCommentMarkers(pkg)) markers.add(one);
	takeMarkers(pkg, markers);
	return [...gone];
}

/** What is wrong with the comments of a document, for the host to tell the user; empty when nothing is. */
export function commentProblems(pkg: DocxPackage): string[] {
	const dangling = danglingCommentMarkers(pkg);
	return dangling.length > 0 ? ['有 ' + dangling.length + ' 处批注标记没有对应的批注（编号 ' + dangling.join('、') + '）'] : [];
}
