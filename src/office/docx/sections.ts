/**
 * The sections of the body: where each one ends, the paper, the margins and
 * the first page it is shown with. A section's properties stand in the
 * paragraph that ends it, or in the body's last element for the last section.
 */
import { NS, attr, childIn, setAttr, type XmlElement, type XmlDocument } from './package';

/** The section properties of the body, in order, with the element they follow: the last block of the section. */
export type Section = { properties: XmlElement; last: XmlElement | null };

/** Every section of a body, in order; the last one's properties are the body's own. */
export function sectionsOf(doc: XmlDocument | null): Section[] {
	const body = doc ? childIn(doc.documentElement, NS.w, 'body') : null;
	if (!body) return [];
	const out: Section[] = [];
	for (let node = body.firstChild; node; node = node.nextSibling) {
		if (node.nodeType !== 1) continue;
		const properties = childIn(childIn(node, NS.w, 'pPr'), NS.w, 'sectPr');
		if (properties) out.push({ properties, last: node as XmlElement });
	}
	const own = childIn(body, NS.w, 'sectPr');
	if (own) out.push({ properties: own, last: body.lastChild as XmlElement | null });
	return out;
}

/** The block of the body an element is in: itself, or the top-level one that holds it. */
function blockOf(doc: XmlDocument, element: XmlElement | null): XmlElement | null {
	const body = childIn(doc.documentElement, NS.w, 'body');
	let node = element;
	while (node && node.parentNode && node.parentNode !== body) node = node.parentNode as XmlElement;
	return node;
}

/** The section a block of the body belongs to: the first one that ends at or after it. */
export function sectionOf(doc: XmlDocument | null, element: XmlElement | null): XmlElement | null {
	const sections = sectionsOf(doc);
	const last = sections[sections.length - 1];
	if (!last) return null;
	const block = doc ? blockOf(doc, element) : null;
	if (!block) return last.properties;
	// Walking forward from the block, the end of its section is the first one met.
	for (const one of sections) {
		if (!one.last) continue;
		for (let node: XmlElement | null = block; node; node = node.nextSibling as XmlElement | null) {
			if (node === one.last) return one.properties;
		}
	}
	return last.properties;
}

/** The paper of a section in twips: its width and height as written, and whether it is landscape. */
export function paperOf(section: XmlElement | null): { width: number; height: number; landscape: boolean } {
	const size = childIn(section, NS.w, 'pgSz');
	const width = Number(attr(size, 'w') ?? 11906);
	const height = Number(attr(size, 'h') ?? 16838);
	const landscape = attr(size, 'orient') === 'landscape';
	return { width, height, landscape };
}

/** The margins of a section in twips: left, right, top and bottom. */
export function marginsOf(section: XmlElement | null): { left: number; right: number; top: number; bottom: number } {
	const margins = childIn(section, NS.w, 'pgMar');
	return {
		left: Number(attr(margins, 'left') ?? 1440),
		right: Number(attr(margins, 'right') ?? 1440),
		top: Number(attr(margins, 'top') ?? 1440),
		bottom: Number(attr(margins, 'bottom') ?? 1440),
	};
}

/** The width and height, in twips, of the part of a page a section shows text on. */
export function textAreaOf(section: XmlElement | null): { width: number; height: number } {
	const paper = paperOf(section);
	const margins = marginsOf(section);
	return { width: Math.max(0, paper.width - margins.left - margins.right), height: Math.max(0, paper.height - margins.top - margins.bottom) };
}

/** The order the schema lists the children of a section's properties in, where an operation puts one. */
const SECT_ORDER = ['headerReference', 'footerReference', 'footnotePr', 'endnotePr', 'type', 'pgSz', 'pgMar', 'paperSrc', 'pgBorders', 'lnNumType', 'pgNumType', 'cols', 'formProt', 'vAlign', 'noEndnote', 'titlePg', 'textDirection', 'bidi', 'rtlGutter', 'docGrid', 'printerSettings', 'sectPrChange'];

/** The child of a section's properties in the Word vocabulary, made where the schema lists it when missing. */
export function sectionChild(doc: XmlDocument, section: XmlElement, local: string): XmlElement {
	const existing = childIn(section, NS.w, local);
	if (existing) return existing;
	const created = doc.createElementNS(NS.w, `w:${local}`);
	const rank = SECT_ORDER.indexOf(local);
	for (let index = 0; index < section.childNodes.length; index++) {
		const node = section.childNodes.item(index);
		if (node && node.nodeType === 1 && SECT_ORDER.indexOf((node as XmlElement).localName ?? '') > rank) {
			section.insertBefore(created, node);
			return created;
		}
	}
	section.appendChild(created);
	return created;
}

/** Where a section's properties stand among the body's sections; -1 when they are none of them. */
export function sectionIndex(doc: XmlDocument | null, section: XmlElement | null): number {
	return section ? sectionsOf(doc).findIndex((one) => one.properties === section) : -1;
}

/**
 * Sets the paper of a section in twips. Landscape, the paper is turned so
 * that its width is its longer side and its height its shorter one, and it
 * says so; portrait, the other way about, and it says nothing, as Word
 * writes a portrait page. A page is never wide and tall against what its
 * direction says.
 */
export function setPaper(doc: XmlDocument, section: XmlElement, size: { width: number; height: number; landscape: boolean }): void {
	const longer = Math.max(size.width, size.height);
	const shorter = Math.min(size.width, size.height);
	const element = sectionChild(doc, section, 'pgSz');
	setAttr(doc, element, 'w', String(size.landscape ? longer : shorter));
	setAttr(doc, element, 'h', String(size.landscape ? shorter : longer));
	setAttr(doc, element, 'orient', size.landscape ? 'landscape' : null);
}

/** Sets the margins of a section in twips: the four sides of the page it leaves empty. */
export function setMargins(doc: XmlDocument, section: XmlElement, margins: { left: number; right: number; top: number; bottom: number }): void {
	const element = sectionChild(doc, section, 'pgMar');
	setAttr(doc, element, 'left', String(margins.left));
	setAttr(doc, element, 'right', String(margins.right));
	setAttr(doc, element, 'top', String(margins.top));
	setAttr(doc, element, 'bottom', String(margins.bottom));
}

/** Whether a section's first page shows a header and footer of their own. */
export function firstPageDifferent(section: XmlElement | null): boolean {
	return childIn(section, NS.w, 'titlePg') !== null;
}

/** Says whether a section's first page shows a header and footer of their own. */
export function setFirstPageDifferent(doc: XmlDocument, section: XmlElement, different: boolean): void {
	if (different) sectionChild(doc, section, 'titlePg');
	else childIn(section, NS.w, 'titlePg')?.parentNode?.removeChild(childIn(section, NS.w, 'titlePg')!);
}
