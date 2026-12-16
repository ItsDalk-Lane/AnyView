/**
 * Paragraph properties the engine has no command for: indents, and where a
 * numbered list starts again or goes on with the one before it. They are
 * changes to the package, made on the tree: a paragraph is found by the id
 * the editor knows it by, and only that paragraph's properties are written.
 */
import type { Document as XmlDocument, Element as XmlElement, Node as XmlNode } from '@xmldom/xmldom';
import { AppError } from '../../core/contracts';
import { DocxPackage, NS, REL, attr, childIn, elementsIn, joinPart, mainPartOf, setAttr } from './package';

/** A paragraph of a story, with the part it is in. */
export type ParagraphAt = { part: string; element: XmlElement };

/** The parts that hold the document's paragraphs, the document first. */
export function paragraphParts(pkg: DocxPackage): string[] {
	const main = mainPartOf(pkg);
	const rest = pkg.relationshipsOfType(main, REL.header)
		.concat(pkg.relationshipsOfType(main, REL.footer), pkg.relationshipsOfType(main, REL.footnotes), pkg.relationshipsOfType(main, REL.endnotes))
		.map((one) => joinPart(main, one.target))
		.filter((name) => pkg.has(name));
	return [main, ...rest];
}

/** Every paragraph of a part, in document order. */
export function paragraphsIn(doc: XmlDocument): XmlElement[] {
	return elementsIn(doc, NS.w, 'p');
}

/** The paragraph an id names, wherever a story keeps it; null when no paragraph has that id. */
export function paragraphById(pkg: DocxPackage, id: string): ParagraphAt | null {
	const wanted = id.toUpperCase();
	for (const part of paragraphParts(pkg)) {
		const doc = pkg.xml(part);
		if (!doc) continue;
		for (const element of paragraphsIn(doc)) {
			const found = element.getAttributeNS(NS.w14, 'paraId');
			if (found && found.toUpperCase() === wanted) return { part, element };
		}
	}
	return null;
}

/**
 * The text a paragraph shows once its changes are accepted, as the editor
 * reads it: tabs and line breaks included, deleted text left out, and the
 * text of a text box left out, since it is a story of its own.
 */
export function paragraphText(paragraph: XmlElement): string {
	let text = '';
	const walk = (node: XmlElement): void => {
		for (let index = 0; index < node.childNodes.length; index++) {
			const child = node.childNodes.item(index) as XmlElement | null;
			if (!child || child.nodeType !== 1) continue;
			if (child.namespaceURI === NS.w) {
				switch (child.localName) {
					case 't':
						text += child.textContent ?? '';
						break;
					case 'tab':
						text += '\t';
						break;
					case 'br':
					case 'cr':
						text += '\n';
						break;
					case 'del':
					case 'moveFrom':
					case 'txbxContent':
					case 'delText':
						break;
					default:
						walk(child);
				}
			} else if (child.namespaceURI === NS.mc && child.localName === 'Fallback') {
				// The alternative a reader that understands the document never shows.
				continue;
			} else {
				walk(child);
			}
		}
	};
	walk(paragraph);
	return text;
}

/** The paragraphs a selection covers, from the paragraph it starts in: on and on while the selected text lasts. */
export function paragraphsUnder(pkg: DocxPackage, part: string, first: XmlElement, selectedText: string): XmlElement[] {
	const all = paragraphsIn(pkg.xml(part)!);
	const start = all.indexOf(first);
	if (start < 0 || !selectedText.includes('\n')) return [first];
	const covered: XmlElement[] = [first];
	let length = paragraphText(first).length;
	for (let index = start + 1; index < all.length && length < selectedText.length; index++) {
		// Each paragraph mark the selection crosses is one character in the selected text.
		length += 1;
		covered.push(all[index]!);
		length += paragraphText(all[index]!).length;
	}
	return covered;
}

export type Indent = {
	/** Left indent in twips; null leaves it as it is. */
	left?: number | null;
	/** First-line indent in twips, or a hanging indent of the same size; the two exclude each other. */
	firstLine?: number | null;
	hanging?: number | null;
};

/** The paragraph properties that come before `w:ind` in the order the schema lists them. */
const BEFORE_INDENT = new Set([
	'pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr', 'widowControl', 'numPr', 'suppressLineNumbers', 'pBdr', 'shd', 'tabs',
	'suppressAutoHyphens', 'kinsoku', 'wordWrap', 'overflowPunct', 'topLinePunct', 'autoSpaceDE', 'autoSpaceDN', 'bidi', 'adjustRightInd', 'snapToGrid',
]);

/** The child of a paragraph that holds its properties, made as the first child when it is missing. */
function propertiesOf(doc: XmlDocument, paragraph: XmlElement): XmlElement {
	const existing = childIn(paragraph, NS.w, 'pPr');
	if (existing) return existing;
	const created = doc.createElementNS(NS.w, 'w:pPr');
	paragraph.insertBefore(created, paragraph.firstChild);
	return created;
}

/** Writes a paragraph's indents. What is left out is kept; a null clears it. */
export function setIndent(pkg: DocxPackage, at: ParagraphAt, indent: Indent): void {
	const doc = pkg.xml(at.part);
	if (!doc) return;
	const properties = propertiesOf(doc, at.element);
	let indents = childIn(properties, NS.w, 'ind');
	if (!indents) {
		indents = doc.createElementNS(NS.w, 'w:ind');
		// In the place the schema lists it: after what comes before it, before all that comes after.
		let anchor: XmlNode | null = null;
		for (let index = 0; index < properties.childNodes.length; index++) {
			const child = properties.childNodes.item(index) as XmlElement | null;
			if (child && child.nodeType === 1 && child.namespaceURI === NS.w && !BEFORE_INDENT.has(child.localName ?? '')) {
				anchor = child;
				break;
			}
		}
		properties.insertBefore(indents, anchor);
	}
	// A first-line indent and a hanging indent cannot both be there; the one asked for now wins.
	if (indent.firstLine) indent = { ...indent, hanging: null };
	if (indent.hanging) indent = { ...indent, firstLine: null };
	for (const name of ['left', 'hanging', 'firstLine'] as const) {
		const value = indent[name];
		if (value === undefined) continue;
		setAttr(doc, indents, name, value === null ? null : String(Math.max(0, Math.round(value))));
	}
	if (indents.attributes.length === 0) indents.parentNode?.removeChild(indents);
	pkg.setXml(at.part, doc);
}

type ListReference = { numId: number; level: number };

function listReference(paragraph: XmlElement): ListReference | null {
	const numbering = childIn(childIn(paragraph, NS.w, 'pPr'), NS.w, 'numPr');
	const numId = Number(attr(childIn(numbering, NS.w, 'numId'), 'val'));
	if (!numbering || !Number.isInteger(numId) || numId <= 0) return null;
	return { numId, level: Number(attr(childIn(numbering, NS.w, 'ilvl'), 'val')) || 0 };
}

function setListReference(doc: XmlDocument, paragraph: XmlElement, numId: number): void {
	const id = childIn(childIn(childIn(paragraph, NS.w, 'pPr'), NS.w, 'numPr'), NS.w, 'numId');
	if (id) setAttr(doc, id, 'val', String(numId));
}

/** The part that holds the document's numbering, when there is one. */
function numberingPart(pkg: DocxPackage): string | null {
	const main = mainPartOf(pkg);
	const one = pkg.relationshipsOfType(main, REL.numbering)[0];
	return one && pkg.has(joinPart(main, one.target)) ? joinPart(main, one.target) : null;
}

export type Renumbering =
	/** The list starts again at `start` with this paragraph. */
	| { action: 'restart'; start: number }
	/** The paragraph goes on with the numbered list before it, as the next item of that list. */
	| { action: 'continue' };

/**
 * Restarts the numbering of the list at a paragraph, or has the paragraph go
 * on with the list before it. A restart is a numbering instance of its own,
 * as Word makes one: the same definitions, and a start override on its level.
 * The items that follow in the same list go with the paragraph.
 */
export function renumber(pkg: DocxPackage, at: ParagraphAt, change: Renumbering): { moved: number } {
	const own = listReference(at.element);
	if (!own) throw new AppError('unsupported', '这一段不在编号列表里');
	const numbering = numberingPart(pkg);
	if (!numbering) throw new AppError('unsupported', '文档没有编号定义');
	const doc = pkg.xml(numbering)!;
	const instances = elementsIn(doc, NS.w, 'num');
	const instance = instances.find((one) => attr(one, 'numId') === String(own.numId)) ?? null;
	if (!instance) throw new AppError('unsupported', '列表的编号定义找不到');
	const abstractId = attr(childIn(instance, NS.w, 'abstractNumId'), 'val');
	if (!abstractId) throw new AppError('unsupported', '列表的编号定义找不到');
	let target = own.numId;
	const part = pkg.xml(at.part)!;
	const paragraphs = paragraphsIn(part);
	const start = paragraphs.indexOf(at.element);
	if (change.action === 'restart') {
		const used = new Set(instances.map((one) => Number(attr(one, 'numId'))));
		target = 1;
		while (used.has(target)) target += 1;
		const created = doc.createElementNS(NS.w, 'w:num');
		setAttr(doc, created, 'numId', String(target));
		const abstract = doc.createElementNS(NS.w, 'w:abstractNumId');
		setAttr(doc, abstract, 'val', abstractId);
		created.appendChild(abstract);
		const override = doc.createElementNS(NS.w, 'w:lvlOverride');
		setAttr(doc, override, 'ilvl', String(own.level));
		const first = doc.createElementNS(NS.w, 'w:startOverride');
		setAttr(doc, first, 'val', String(Math.max(0, Math.round(change.start))));
		override.appendChild(first);
		created.appendChild(override);
		// An instance comes after the definitions it uses.
		instance.parentNode?.appendChild(created);
	} else {
		// The nearest list before this one that uses the same definitions.
		target = -1;
		for (let index = start - 1; index >= 0; index--) {
			const before = listReference(paragraphs[index]!);
			if (!before || before.numId === own.numId) continue;
			const other = instances.find((one) => attr(one, 'numId') === String(before.numId)) ?? null;
			if (attr(childIn(other, NS.w, 'abstractNumId'), 'val') === abstractId) {
				target = before.numId;
				break;
			}
		}
		if (target < 0) throw new AppError('unsupported', '前面没有可以续接的同一种编号列表');
	}
	let moved = 0;
	for (let index = start; index < paragraphs.length; index++) {
		const reference = listReference(paragraphs[index]!);
		if (!reference || reference.numId !== own.numId) break;
		setListReference(part, paragraphs[index]!, target);
		moved++;
	}
	pkg.setXml(at.part, part);
	pkg.setXml(numbering, doc);
	return { moved };
}

/** Whether a list the editor reports is numbered, as against bulleted or no list. */
export function listIsNumbered(list: { format?: string } | null | undefined): boolean {
	return !!list && list.format !== 'bullet' && list.format !== 'none';
}
