/**
 * The slides of a presentation as the file holds them: the list that gives their order, the mark that hides one, the text of its notes, and
 * what else in the file names a slide. The editor adds, copies, moves and takes away slides and writes their notes itself; it does not hide a
 * slide, and when it takes one away it leaves the custom show, the section and the links that named it pointing at nothing. That is done here,
 * on the package, as a tree of every part that is changed — nothing is found by matching the text of a whole part.
 */
import { AppError } from '../../core/contracts';
import { NS, type DocxPackage, type XmlElement, type XmlDocument, childIn, childrenIn, elementsIn, joinPart, parseXml, relsOf, rootOf, textOf } from '../docx/package';

/** The vocabularies a presentation is written in. Nodes are found by these, never by a prefix. */
export const PPT = {
	p: 'http://schemas.openxmlformats.org/presentationml/2006/main',
	a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
	r: NS.r,
	/** The sections, as PowerPoint 2010 and later keeps them in an extension of the presentation part. */
	p14: 'http://schemas.microsoft.com/office/powerpoint/2010/main',
} as const;

const RELATIONSHIP = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
export const SLIDE_RELATIONSHIP = `${RELATIONSHIP}/slide`;
export const LAYOUT_RELATIONSHIP = `${RELATIONSHIP}/slideLayout`;
const MASTER_RELATIONSHIP = `${RELATIONSHIP}/slideMaster`;
const NOTES_RELATIONSHIP = `${RELATIONSHIP}/notesSlide`;
/** What a slide has to itself, and what goes with it when it does: its notes and the comments on it. What it shares — pictures, charts — stays. */
const OWNED_RELATIONSHIPS = new Set([NOTES_RELATIONSHIP, `${RELATIONSHIP}/comments`, 'http://schemas.microsoft.com/office/2018/10/relationships/threadedComment']);

/** A slide as the file lists it. */
export type SlideRecord = {
	/** The number the file gives the slide in its list; it stays with the slide however the parts are named. */
	id: number;
	part: string;
	/** The relationship of the presentation part that leads to the slide. */
	relId: string;
	/** Whether the file keeps the slide out of a show. */
	hidden: boolean;
	layout: string | null;
	notes: string | null;
	/** The first text on the slide, for a list to show beside its picture; empty when there is none. */
	title: string;
};

/** What names a slide besides the list of slides. */
export type SlideLinks = {
	sections: string[];
	shows: string[];
	/** The parts whose relationships lead to the slide as a link, and how many of their relationships do. */
	links: Array<{ part: string; count: number }>;
};

export type Relation = { id: string; type: string; target: string; external: boolean };

const isHidden = (root: XmlElement): boolean => ['0', 'false', 'off'].includes(root.getAttribute('show') ?? '');

/** The value of an attribute of the relationship vocabulary, whatever prefix the part writes it with. */
export const attrR = (element: XmlElement, local: string): string => element.getAttributeNS(NS.r, local) || element.getAttribute(`r:${local}`) || '';

/** The part a relationships part belongs to; the package root's own gives an empty name. */
const ownerOf = (rels: string): string => {
	const cut = rels.lastIndexOf('/_rels/');
	return cut < 0 ? '' : `${rels.slice(0, cut + 1)}${rels.slice(cut + 7, -5)}`;
};

/** A part parsed to be read: what is found in it does not change what the package writes, and a part that does not parse reads as empty. */
export function reading(pkg: DocxPackage, part: string): XmlDocument | null {
	if (!pkg.has(part)) return null;
	try {
		return parseXml(pkg.text(part), part);
	} catch {
		return null;
	}
}

/** The relationships of a part as they are written, read without changing the part. */
export function relationsReading(pkg: DocxPackage, part: string): Relation[] {
	if (part === '') return [];
	const doc = reading(pkg, relsOf(part));
	if (!doc) return [];
	return childrenIn(doc.documentElement, NS.relationship, 'Relationship').map((one) => ({
		id: one.getAttribute('Id') ?? '',
		type: one.getAttribute('Type') ?? '',
		target: one.getAttribute('Target') ?? '',
		external: one.getAttribute('TargetMode') === 'External',
	}));
}

/** Where a relationship of a part leads in the package; null when it climbs out of the package or is outside it. */
export function targetOf(part: string, relation: Relation): string | null {
	if (relation.external) return null;
	try {
		return joinPart(part, relation.target);
	} catch {
		return null;
	}
}

/** The parts a relationship of a part leads to. */
export const leadingTo = (pkg: DocxPackage, part: string, type: string): string[] =>
	relationsReading(pkg, part)
		.map((one) => (one.type === type ? targetOf(part, one) : null))
		.filter((one): one is string => one !== null);

/** The presentation part: the one the package root names as its document. */
export function presentationPartOf(pkg: DocxPackage): string {
	const root = reading(pkg, '_rels/.rels');
	const office = root ? childrenIn(root.documentElement, NS.relationship, 'Relationship').find((one) => (one.getAttribute('Type') ?? '').endsWith('/officeDocument')) : undefined;
	const part = office?.getAttribute('Target') ? joinPart('', office.getAttribute('Target')!) : '';
	if (!part || !pkg.has(part)) throw new AppError('format-mismatch', '包缺少演示文稿主部件');
	return part;
}

/** The text of a shape: its paragraphs, a line each, and a line for each break in them. */
function bodyText(shape: XmlElement): string {
	const body = childIn(shape, PPT.p, 'txBody');
	if (!body) return '';
	const lines: string[] = [];
	for (const paragraph of childrenIn(body, PPT.a, 'p')) {
		let line = '';
		for (const node of Array.from(paragraph.childNodes)) {
			if (node.nodeType !== 1) continue;
			const one = node as XmlElement;
			if (one.namespaceURI !== PPT.a) continue;
			if (one.localName === 'br') line += '\n';
			else if (one.localName === 'r' || one.localName === 'fld') for (const text of childrenIn(one, PPT.a, 't')) line += textOf(text);
		}
		lines.push(line);
	}
	return lines.join('\n');
}

/** The placeholder a shape takes after, in its properties; null for a shape that is none. */
function placeholderOf(shape: XmlElement): XmlElement | null {
	return childIn(childIn(childIn(shape, PPT.p, 'nvSpPr'), PPT.p, 'nvPr'), PPT.p, 'ph');
}

/** The first text on a slide — its title when it has one — for a list to show beside its picture; empty when there is none. */
export function slideTitleIn(pkg: DocxPackage, part: string): string {
	const root = reading(pkg, part)?.documentElement;
	if (!root) return '';
	const shapes = elementsIn(root, PPT.p, 'sp');
	const heading = shapes.find((one) => ['title', 'ctrTitle'].includes(placeholderOf(one)?.getAttribute('type') ?? ''));
	const first = heading ?? shapes.find((one) => bodyText(one).trim() !== '');
	return first ? bodyText(first).trim() : '';
}

/** The notes of a slide as plain text, a line for each paragraph; null when the slide has no notes part, empty when they are blank. */
export function notesTextIn(pkg: DocxPackage, part: string): string | null {
	const notes = leadingTo(pkg, part, NOTES_RELATIONSHIP)[0];
	if (!notes) return null;
	const root = reading(pkg, notes)?.documentElement;
	if (!root) return '';
	const bodies = elementsIn(root, PPT.p, 'sp').filter((one) => !['sldImg', 'sldNum'].includes(placeholderOf(one)?.getAttribute('type') ?? ''));
	return bodies.map(bodyText).join('\n').trim();
}

/** The slides in the order the deck lists them — which is not the order of the numbers in the names of their parts. */
export function slidesIn(pkg: DocxPackage): SlideRecord[] {
	const presentation = presentationPartOf(pkg);
	const list = childIn(reading(pkg, presentation)?.documentElement ?? null, PPT.p, 'sldIdLst');
	const out: SlideRecord[] = [];
	for (const one of list ? childrenIn(list, PPT.p, 'sldId') : []) {
		const relId = attrR(one, 'id');
		const target = relId ? relationsReading(pkg, presentation).find((relation) => relation.id === relId) : undefined;
		const part = target ? targetOf(presentation, target) : null;
		if (!part) continue;
		const root = reading(pkg, part)?.documentElement;
		out.push({
			id: Number(one.getAttribute('id')),
			part,
			relId,
			hidden: root ? isHidden(root) : false,
			layout: leadingTo(pkg, part, LAYOUT_RELATIONSHIP)[0] ?? null,
			notes: leadingTo(pkg, part, NOTES_RELATIONSHIP)[0] ?? null,
			title: slideTitleIn(pkg, part),
		});
	}
	return out;
}

/** Hides a slide, or shows it again, as PowerPoint keeps a hidden one: by the root of its own part. Nothing else is written. */
export function setSlideHidden(pkg: DocxPackage, part: string, hidden: boolean): void {
	const doc = pkg.xml(part);
	if (!doc) throw new AppError('unsupported', `包里没有幻灯片部件 ${part}`);
	const root = rootOf(doc);
	if (root.namespaceURI !== PPT.p || root.localName !== 'sld') throw new AppError('unsupported', `${part} 不是幻灯片部件`);
	if (hidden) root.setAttribute('show', '0');
	else root.removeAttribute('show');
}

/** The section list of the presentation part, wherever the extension that keeps it is. */
function sectionListIn(doc: XmlDocument): XmlElement | null {
	const extensions = childIn(doc.documentElement, PPT.p, 'extLst');
	for (const one of extensions ? childrenIn(extensions, PPT.p, 'ext') : []) {
		const list = childIn(one, PPT.p14, 'sectionLst');
		if (list) return list;
	}
	return null;
}

/** Whether a part is one of the list of slides, as the file gives it: its number there and the relationship that leads to it; null for a part the list does not name. */
function listedAs(pkg: DocxPackage, part: string): { id: string; relId: string } | null {
	const presentation = presentationPartOf(pkg);
	const list = childIn(reading(pkg, presentation)?.documentElement ?? null, PPT.p, 'sldIdLst');
	const relations = relationsReading(pkg, presentation);
	for (const one of list ? childrenIn(list, PPT.p, 'sldId') : []) {
		const relId = attrR(one, 'id');
		const relation = relations.find((each) => each.id === relId);
		if (relation && targetOf(presentation, relation) === part) return { id: one.getAttribute('id') ?? '', relId };
	}
	return null;
}

/** Whether a part is the notes of a slide: what it says of its slide is that it belongs to it, which is no link. */
const isNotesPart = (pkg: DocxPackage, part: string): boolean => {
	const root = reading(pkg, part)?.documentElement;
	return root?.namespaceURI === PPT.p && root.localName === 'notes';
};

/** What names a slide besides the list of slides: the sections and the custom shows it is in, and the parts that link to it. */
export function linksToSlide(pkg: DocxPackage, part: string): SlideLinks {
	const links: SlideLinks = { sections: [], shows: [], links: [] };
	const listed = listedAs(pkg, part);
	if (!listed) return links;
	const presentation = presentationPartOf(pkg);
	const doc = reading(pkg, presentation);
	const root = doc?.documentElement ?? null;
	const shows = childIn(root, PPT.p, 'custShowLst');
	for (const show of shows ? childrenIn(shows, PPT.p, 'custShow') : []) {
		const slides = childIn(show, PPT.p, 'sldLst');
		if (slides && childrenIn(slides, PPT.p, 'sld').some((one) => attrR(one, 'id') === listed.relId)) links.shows.push(show.getAttribute('name') ?? '');
	}
	const sections = doc ? sectionListIn(doc) : null;
	for (const section of sections ? childrenIn(sections, PPT.p14, 'section') : []) {
		const slides = childIn(section, PPT.p14, 'sldIdLst');
		if (slides && childrenIn(slides, PPT.p14, 'sldId').some((one) => one.getAttribute('id') === listed.id)) links.sections.push(section.getAttribute('name') ?? '');
	}
	const counts = new Map<string, number>();
	for (const name of [...pkg.parts.keys()].sort()) {
		if (!name.endsWith('.rels')) continue;
		const owner = ownerOf(name);
		// The list of slides names every slide, and the notes of a slide belong to it; a link is on another part.
		if (owner === '' || owner === part || owner === presentation || isNotesPart(pkg, owner)) continue;
		const count = relationsReading(pkg, owner).filter((one) => one.type === SLIDE_RELATIONSHIP && targetOf(owner, one) === part).length;
		if (count > 0) counts.set(owner, count);
	}
	links.links = [...counts].map(([one, count]) => ({ part: one, count }));
	return links;
}

/** Whether any relationship of the package still leads to a part: what does, a layout or another slide shares, stays. */
export function reachedFrom(pkg: DocxPackage, part: string): boolean {
	for (const name of [...pkg.parts.keys()].filter((one) => one.endsWith('.rels')).sort()) {
		const owner = ownerOf(name);
		for (const one of relationsReading(pkg, owner)) if (targetOf(owner, one) === part) return true;
	}
	return false;
}

/**
 * Takes a slide away: out of the list, with its part, its relationships, its notes and theirs, and out of every custom show, section and link that
 * named it. What the other slides share is left where it is. Gives what named the slide, as `linksToSlide` did before anything was changed.
 */
export function removeSlideIn(pkg: DocxPackage, part: string): SlideLinks {
	const named = linksToSlide(pkg, part);
	const presentation = presentationPartOf(pkg);
	const doc = pkg.xml(presentation);
	if (!doc) throw new AppError('unsupported', `包里没有演示文稿主部件 ${presentation}`);
	const list = childIn(doc.documentElement, PPT.p, 'sldIdLst');
	const entry = (list ? childrenIn(list, PPT.p, 'sldId') : []).find((one) => pkg.targetOf(presentation, attrR(one, 'id')) === part);
	if (!list || !entry) throw new AppError('unsupported', `演示文稿的列表里没有幻灯片 ${part}`);
	const id = entry.getAttribute('id');
	const relId = attrR(entry, 'id');
	// The list, and the relationship of the presentation part.
	list.removeChild(entry);
	pkg.removeRelationship(presentation, relId);
	// The custom shows: the slide out of each, a show with no slide left gone, and the list of shows with it.
	const shows = childIn(doc.documentElement, PPT.p, 'custShowLst');
	if (shows) {
		for (const show of childrenIn(shows, PPT.p, 'custShow')) {
			const slides = childIn(show, PPT.p, 'sldLst');
			for (const one of slides ? childrenIn(slides, PPT.p, 'sld') : []) {
				if (attrR(one, 'id') === relId) slides!.removeChild(one);
			}
			if (slides && slides.childNodes.length === 0) shows.removeChild(show);
		}
		if (shows.childNodes.length === 0) rootOf(doc).removeChild(shows);
	}
	// The sections: the slide out of each; a section that names no slide is gone, as what it held is what came before it.
	const sections = sectionListIn(doc);
	if (sections) {
		for (const section of childrenIn(sections, PPT.p14, 'section')) {
			const slides = childIn(section, PPT.p14, 'sldIdLst');
			for (const one of slides ? childrenIn(slides, PPT.p14, 'sldId') : []) {
				if (one.getAttribute('id') === id) slides!.removeChild(one);
			}
			if (slides && slides.childNodes.length === 0) sections.removeChild(section);
		}
		if (sections.childNodes.length === 0) sections.parentNode?.parentNode?.removeChild(sections.parentNode);
	}
	// What the slide has to itself goes with it: found before the links, as the notes are no link.
	const owned = relationsReading(pkg, part)
		.filter((one) => OWNED_RELATIONSHIPS.has(one.type))
		.map((one) => targetOf(part, one))
		.filter((one): one is string => one !== null && pkg.has(one));
	// The links to it on other parts: the click that named the relationship, then the relationship.
	for (const name of [...pkg.parts.keys()].filter((one) => one.endsWith('.rels')).sort()) {
		const owner = ownerOf(name);
		if (owner === '' || owner === part || owner === presentation || owned.includes(owner)) continue;
		const linked = relationsReading(pkg, owner).filter((one) => one.type === SLIDE_RELATIONSHIP && targetOf(owner, one) === part);
		if (linked.length === 0) continue;
		const ownerDoc = pkg.xml(owner);
		if (ownerDoc) {
			const ids = new Set(linked.map((one) => one.id));
			for (const element of Array.from(ownerDoc.getElementsByTagNameNS(PPT.a, 'hlinkClick')).concat(Array.from(ownerDoc.getElementsByTagNameNS(PPT.a, 'hlinkHover')))) {
				if (ids.has(attrR(element, 'id'))) element.parentNode?.removeChild(element);
			}
		}
		for (const one of linked) pkg.removeRelationship(owner, one.id);
	}
	// The slide, its relationships, and what it had to itself with theirs.
	if (pkg.has(relsOf(part))) pkg.remove(relsOf(part));
	pkg.remove(part);
	for (const one of owned) {
		if (pkg.has(relsOf(one))) pkg.remove(relsOf(one));
		pkg.remove(one);
		pkg.undeclareContentType(one);
	}
	return named;
}

/**
 * What is wrong with the file as a container, after a change: a relationship that leads to no part, a list of slides that names none, a custom
 * show or a section naming a slide that is not in the deck, or an XML part no content type is given for. Empty when the file stands.
 */
export function deckProblems(pkg: DocxPackage): string[] {
	const problems: string[] = [];
	const presentation = presentationPartOf(pkg);
	const names = [...pkg.parts.keys()].sort();
	// Every relationship leads to a part that is there.
	for (const name of names) {
		if (!name.endsWith('.rels')) continue;
		const owner = ownerOf(name);
		for (const one of relationsReading(pkg, owner === '' ? '_rels/.rels' : owner)) {
			const target = targetOf(owner, one);
			if (target && !pkg.has(target)) problems.push(`${owner === '' ? '包根' : owner} 的关系 ${one.id} 指向了不在包里的部件 ${target}`);
		}
	}
	// The list of slides: every entry leads to a slide; the shows and the sections name what the list has.
	const doc = reading(pkg, presentation);
	const root = doc?.documentElement ?? null;
	const relations = relationsReading(pkg, presentation);
	const list = childIn(root, PPT.p, 'sldIdLst');
	const ids = new Set<string>();
	const rels = new Set<string>();
	for (const one of list ? childrenIn(list, PPT.p, 'sldId') : []) {
		const relId = attrR(one, 'id');
		const relation = relations.find((each) => each.id === relId);
		const target = relation ? targetOf(presentation, relation) : null;
		if (!relation || relation.type !== SLIDE_RELATIONSHIP || !target || !pkg.has(target)) problems.push(`幻灯片列表里的关系 ${relId} 没有对应的幻灯片`);
		ids.add(one.getAttribute('id') ?? '');
		rels.add(relId);
	}
	// The list of masters: every entry leads to a master by a relationship of the master kind, and no two entries share a number.
	const masterList = childIn(root, PPT.p, 'sldMasterIdLst');
	const masterNumbers = new Set<string>();
	for (const one of masterList ? childrenIn(masterList, PPT.p, 'sldMasterId') : []) {
		const relId = attrR(one, 'id');
		const relation = relations.find((each) => each.id === relId);
		const target = relation ? targetOf(presentation, relation) : null;
		if (!relation || relation.type !== MASTER_RELATIONSHIP || !target || !pkg.has(target)) problems.push(`母版列表里的关系 ${relId} 没有对应的母版`);
		const number = one.getAttribute('id') ?? '';
		if (masterNumbers.has(number)) problems.push(`母版列表里有两个母版用了编号 ${number}`);
		masterNumbers.add(number);
	}
	const shows = childIn(root, PPT.p, 'custShowLst');
	for (const show of shows ? childrenIn(shows, PPT.p, 'custShow') : []) {
		const slides = childIn(show, PPT.p, 'sldLst');
		if (slides && childrenIn(slides, PPT.p, 'sld').some((one) => !rels.has(attrR(one, 'id')))) problems.push(`自定义放映「${show.getAttribute('name') ?? ''}」引用了不在演示文稿里的幻灯片`);
	}
	const sections = root ? sectionListIn(doc!) : null;
	for (const section of sections ? childrenIn(sections, PPT.p14, 'section') : []) {
		const slides = childIn(section, PPT.p14, 'sldIdLst');
		if (slides && childrenIn(slides, PPT.p14, 'sldId').some((one) => !ids.has(one.getAttribute('id') ?? ''))) problems.push(`节「${section.getAttribute('name') ?? ''}」引用了不在演示文稿里的幻灯片`);
	}
	// Every part has a content type, by its name or by its extension.
	const types = reading(pkg, '[Content_Types].xml');
	const defaults = new Set(childrenIn(types?.documentElement ?? null, NS.contentType, 'Default').map((one) => (one.getAttribute('Extension') ?? '').toLowerCase()));
	const overrides = new Set(childrenIn(types?.documentElement ?? null, NS.contentType, 'Override').map((one) => one.getAttribute('PartName') ?? ''));
	for (const name of names) {
		if (name === '[Content_Types].xml' || defaults.has(name.slice(name.lastIndexOf('.') + 1).toLowerCase()) || overrides.has(`/${name}`)) continue;
		problems.push(`部件 ${name} 没有内容类型`);
	}
	return problems;
}
