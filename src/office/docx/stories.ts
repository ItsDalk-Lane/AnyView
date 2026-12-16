/**
 * Headers and footers: which part each section shows on its pages, for each
 * kind of page, and how that is changed. A section names a header or footer
 * itself, or shows the one the section before it shows; a page whose kind has
 * none shows none. A part that more than one section shows is copied before
 * it is changed for one of them, so that the others stay as they were.
 *
 * The engine shows headers and footers but has no way to change them, and
 * an edit sent to one of their stories ends its document: they are changed
 * in the package, as everything here is.
 */
import { AppError } from '../../core/contracts';
import { CONTENT_TYPE, NS, REL, attr, childIn, childrenIn, elementsIn, isXmlPart, relativePart, relationshipsTo, rootOf, setAttrIn, type DocxPackage, type XmlElement, type XmlDocument } from './package';
import { paragraphText } from './paragraphs';
import { sectionsOf, setFirstPageDifferent } from './sections';

export type StoryKind = 'header' | 'footer';
export type StoryType = 'default' | 'first' | 'even';

export const STORY_KINDS: readonly StoryKind[] = ['header', 'footer'];
export const STORY_TYPES: readonly StoryType[] = ['default', 'first', 'even'];

/** A header or footer of a kind of page. */
export type StoryAt = { kind: StoryKind; type: StoryType };

/**
 * One header or footer as a section has it: the part its pages of that kind
 * show (null when they show none), whether this section names it itself, and
 * the section that names it.
 */
export type StoryUse = { part: string | null; own: boolean; from: number | null };

export type SectionStories = {
	index: number;
	properties: XmlElement;
	/** Whether the section's first page shows a header and footer of their own. */
	firstDifferent: boolean;
	header: Record<StoryType, StoryUse>;
	footer: Record<StoryType, StoryUse>;
};

const kindOf = (part: string): StoryKind => (/footer/i.test(part) ? 'footer' : 'header');

/** The element by which a section names a header or footer for a kind of page, or null. */
export function storyReference(properties: XmlElement, kind: StoryKind, type: StoryType): XmlElement | null {
	return childrenIn(properties, NS.w, `${kind}Reference`).find((one) => attr(one, 'type') === type) ?? null;
}

/** Whether the document shows its even pages a header and footer of their own: a property of the document, kept in its settings, on when its element is there and not switched off by its value. */
export function evenPagesDifferent(pkg: DocxPackage): boolean {
	const settings = pkg.xml('word/settings.xml');
	const one = settings ? childIn(rootOf(settings), NS.w, 'evenAndOddHeaders') : null;
	return one !== null && !/^(0|false|off)$/i.test((attr(one, 'val') ?? 'true').trim());
}

/** What each section shows, by kind of page, as far as a section's taking over from the one before it reaches. */
export function storiesOf(pkg: DocxPackage, part = 'word/document.xml'): SectionStories[] {
	const doc = pkg.xml(part);
	const out: SectionStories[] = [];
	sectionsOf(doc).forEach((section, index) => {
		const entry: SectionStories = { index, properties: section.properties, firstDifferent: childIn(section.properties, NS.w, 'titlePg') !== null, header: {} as Record<StoryType, StoryUse>, footer: {} as Record<StoryType, StoryUse> };
		for (const kind of STORY_KINDS) {
			for (const type of STORY_TYPES) {
				const reference = storyReference(section.properties, kind, type);
				if (reference) {
					const id = reference.getAttributeNS(NS.r, 'id') || reference.getAttribute('r:id') || '';
					entry[kind][type] = { part: id ? pkg.targetOf(part, id) : null, own: true, from: index };
					continue;
				}
				// Shown as the section before it shows it, which shows it as the one before that does, as far as either names it.
				const before = out[index - 1]?.[kind][type] ?? { part: null, own: false, from: null };
				entry[kind][type] = { part: before.part, own: false, from: before.from };
			}
		}
		out.push(entry);
	});
	return out;
}

/** Names a header or footer for a kind of page of a section by a relationship of the part the section is in, or takes the name away. Gives the relationship it named before, when it named one. */
export function setStoryReference(doc: XmlDocument, properties: XmlElement, kind: StoryKind, type: StoryType, relationship: string | null): string | null {
	const existing = storyReference(properties, kind, type);
	const before = existing ? existing.getAttributeNS(NS.r, 'id') || existing.getAttribute('r:id') || null : null;
	existing?.parentNode?.removeChild(existing);
	if (!relationship) return before;
	const created = doc.createElementNS(NS.w, `w:${kind}Reference`);
	setAttrIn(doc, created, 'w', NS.w, 'type', type);
	setAttrIn(doc, created, 'r', NS.r, 'id', relationship);
	// Headers before footers, a footer after the headers there are, and both before anything else, as the schema lists them.
	const next = Array.from({ length: properties.childNodes.length }, (_, index) => properties.childNodes.item(index)).find((node) => {
		if (!node || node.nodeType !== 1) return false;
		const local = (node as XmlElement).localName ?? '';
		const reference = local === 'headerReference' || local === 'footerReference';
		return !reference || (kind === 'header' && local === 'footerReference');
	});
	properties.insertBefore(created, next ?? null);
	return before;
}

/** The content type a part is registered under, or null when it is not. */
function contentTypeOf(pkg: DocxPackage, part: string): string | null {
	const types = pkg.xml('[Content_Types].xml');
	const override = types ? elementsIn(types, NS.contentType, 'Override').find((one) => one.getAttribute('PartName') === `/${part}`) : null;
	return override?.getAttribute('ContentType') ?? null;
}

/** A relationship of a part as it is written. */
type WrittenRelationship = { type: string; target: string; external: boolean };

function relationshipsIn(pkg: DocxPackage, part: string): WrittenRelationship[] {
	return childrenIn(pkg.relationships(part).documentElement, NS.relationship, 'Relationship').map((one) => ({ type: one.getAttribute('Type') ?? '', target: one.getAttribute('Target') ?? '', external: one.getAttribute('TargetMode') === 'External' }));
}

/** A header or footer with one empty paragraph, as a new one starts; gives its part's name. */
function addEmptyStory(pkg: DocxPackage, kind: StoryKind): string {
	const name = pkg.unusedName('word', kind, 'xml');
	pkg.setText(name, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<w:${kind === 'header' ? 'hdr' : 'ftr'} xmlns:w="${NS.w}"><w:p/></w:${kind === 'header' ? 'hdr' : 'ftr'}>`);
	pkg.declareContentType({ partName: name, contentType: CONTENT_TYPE[kind] });
	return name;
}

/**
 * A header or footer as a part of its own: the bytes of the one it is made
 * from, and the relationships it has, to the same targets, so that a picture
 * in a header is in the copy too. Gives the new part's name.
 */
export function copyStory(pkg: DocxPackage, source: string): string {
	const bytes = pkg.bytesOf(source);
	if (!bytes) throw new AppError('unsupported', '没有可以复制的页眉或页脚');
	const name = pkg.unusedName('word', kindOf(source), 'xml');
	pkg.add(name, bytes);
	for (const one of relationshipsIn(pkg, source)) pkg.addRelationship(name, one.type, one.target, one.external ? 'External' : undefined);
	pkg.declareContentType({ partName: name, contentType: contentTypeOf(pkg, source) ?? CONTENT_TYPE[kindOf(source)] });
	return name;
}

/** The parts that lead to a part by a relationship. */
const usersOf = (pkg: DocxPackage, target: string): string[] => [...pkg.parts.keys()].filter((part) => isXmlPart(part) && relationshipsTo(pkg, part, target).length > 0);

/** Takes a header or footer part away once nothing leads to it any more: with the relationships that led to it, the ones it had itself, and its content type. Says whether it went. */
export function discardStory(pkg: DocxPackage, story: string): boolean {
	const users = usersOf(pkg, story);
	if (!pkg.has(story) || users.length > 0) return false;
	for (const part of users) {
		for (const one of relationshipsTo(pkg, part, story)) pkg.removeRelationship(part, one);
	}
	// What it related to goes with it as relationships; the parts they led to stay for whatever else shows them.
	for (const one of pkg.relationshipsOfType(story, '')) pkg.removeRelationship(story, one.id);
	pkg.remove(story);
	pkg.undeclareContentType(story);
	return true;
}

/**
 * The part to change for a section's header or footer of a kind of page:
 * the one its pages show, as a part that only this section names. One that
 * another section names too, or that this section only shows because the one
 * before it names it, is copied first, and the section names the copy. Null
 * when its pages show none and `make` is false; with `make`, a part is made
 * for it.
 */
export function storyToChange(pkg: DocxPackage, part: string, stories: SectionStories[], index: number, at: StoryAt, make: boolean): string | null {
	const section = stories[index];
	if (!section) throw new AppError('unsupported', '找不到光标所在的节');
	const use = section[at.kind][at.type];
	const shared = use.part !== null && stories.some((one, other) => other !== index && one[at.kind][at.type].own && one[at.kind][at.type].part === use.part);
	if (use.part && !shared && use.own) return use.part;
	// One that another section names too, or that this section only shows because the one before it names it, is copied; with none in effect, a part is made, empty as Word makes a new one.
	const copy = use.part ? copyStory(pkg, use.part) : make ? addEmptyStory(pkg, at.kind) : null;
	if (!copy) return null;
	const doc = pkg.xml(part);
	if (!doc) throw new AppError('unsupported', '找不到这一节的分节属性');
	setStoryReference(doc, section.properties, at.kind, at.type, pkg.addRelationship(part, REL[at.kind], relativePart(part, copy)));
	pkg.setXml(part, doc);
	return copy;
}

/** Makes a section show the header or footer the section before it shows for a kind of page: its own name for one is taken away, with the relationship nothing uses any more, and a part nothing leads to goes. */
export function linkStory(pkg: DocxPackage, part: string, stories: SectionStories[], index: number, at: StoryAt): void {
	const section = stories[index];
	if (index === 0) throw new AppError('unsupported', '第一节没有前一节可以沿用');
	if (!section?.[at.kind][at.type].own) throw new AppError('unsupported', '这一节的页眉已经沿用前一节');
	const was = section[at.kind][at.type].part;
	const doc = pkg.xml(part);
	if (!doc) throw new AppError('unsupported', '找不到这一节的分节属性');
	const relationship = setStoryReference(doc, section.properties, at.kind, at.type, null);
	pkg.setXml(part, doc);
	// The relationship goes when no other reference of the part leads by it.
	if (relationship && !elementsIn(doc, NS.w, `${at.kind}Reference`).some((one) => (one.getAttributeNS(NS.r, 'id') || one.getAttribute('r:id') || '') === relationship)) pkg.removeRelationship(part, relationship);
	if (was) discardStory(pkg, was);
}

/** The paragraphs of a header or footer as text, in order. */
export function storyTexts(pkg: DocxPackage, story: string): string[] {
	const doc = pkg.xml(story);
	return doc ? childrenIn(rootOf(doc), NS.w, 'p').map((one) => paragraphText(one)) : [];
}

/** Puts a text as the whole of a header or footer: one paragraph with the properties its first one had. An empty text leaves it empty. */
export function setStoryText(pkg: DocxPackage, story: string, text: string): void {
	const doc = pkg.xml(story);
	if (!doc) throw new AppError('unsupported', '找不到要修改的页眉或页脚');
	const root = rootOf(doc);
	const paragraphs = childrenIn(root, NS.w, 'p');
	const first = paragraphs[0] ?? doc.createElementNS(NS.w, 'w:p');
	for (const one of paragraphs) if (one !== first) root.removeChild(one);
	if (!first.parentNode) root.appendChild(first);
	for (const node of Array.from({ length: first.childNodes.length }, (_, index) => first.childNodes.item(index))) {
		if (node && !(node.nodeType === 1 && (node as XmlElement).localName === 'pPr')) first.removeChild(node);
	}
	if (text !== '') {
		const run = doc.createElementNS(NS.w, 'w:r');
		const shown = doc.createElementNS(NS.w, 'w:t');
		shown.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
		shown.textContent = text;
		run.appendChild(shown);
		first.appendChild(run);
	}
	pkg.setXml(story, doc);
}

/** A run of a header or footer with what it holds. */
function runOf(doc: XmlDocument, local: string, text?: string, attributes: Record<string, string> = {}): XmlElement {
	const run = doc.createElementNS(NS.w, 'w:r');
	const held = doc.createElementNS(NS.w, `w:${local}`);
	if (text !== undefined) {
		held.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
		held.textContent = text;
	}
	for (const [name, value] of Object.entries(attributes)) held.setAttributeNS(NS.w, `w:${name}`, value);
	run.appendChild(held);
	return run;
}

/** The last paragraph of a header or footer, made when it has none. */
function lastParagraphOf(doc: XmlDocument): XmlElement {
	const root = rootOf(doc);
	const paragraphs = childrenIn(root, NS.w, 'p');
	const last = paragraphs[paragraphs.length - 1] ?? doc.createElementNS(NS.w, 'w:p');
	if (!last.parentNode) root.appendChild(last);
	return last;
}

/**
 * Adds a field to the end of a header or footer, as Word writes one: the
 * instruction between a beginning and a separation, the result it last
 * showed, and the end. `PAGE` is the number of the page and `NUMPAGES` the
 * number of pages, worked out for each page when it is shown, never written
 * as a number of their own. What comes before the field is a space where the
 * text already says something, and nothing where it is empty, unless `before`
 * says otherwise.
 */
export function appendField(pkg: DocxPackage, story: string, instruction: 'PAGE' | 'NUMPAGES', before?: string): void {
	const doc = pkg.xml(story);
	if (!doc) throw new AppError('unsupported', '找不到要修改的页眉或页脚');
	const paragraph = lastParagraphOf(doc);
	const last = childrenIn(paragraph, NS.w, 'r');
	const saysSomething = last.some((run) => childIn(run, NS.w, 't')?.textContent !== '' && childIn(run, NS.w, 't') !== null);
	const gap = before ?? (saysSomething ? ' ' : '');
	if (gap !== '') paragraph.appendChild(runOf(doc, 't', gap));
	paragraph.appendChild(runOf(doc, 'fldChar', undefined, { fldCharType: 'begin' }));
	paragraph.appendChild(runOf(doc, 'instrText', ` ${instruction} `));
	paragraph.appendChild(runOf(doc, 'fldChar', undefined, { fldCharType: 'separate' }));
	paragraph.appendChild(runOf(doc, 't', '1'));
	paragraph.appendChild(runOf(doc, 'fldChar', undefined, { fldCharType: 'end' }));
	pkg.setXml(story, doc);
}

/** The fields a header or footer holds, as their instructions, in order. */
export function fieldsIn(pkg: DocxPackage, story: string): string[] {
	const doc = pkg.xml(story);
	return doc ? childrenIn(rootOf(doc), NS.w, 'p').flatMap((paragraph) => elementsIn(paragraph, NS.w, 'instrText')).map((one) => (one.textContent ?? '').trim()) : [];
}

/** The order the schema lists the settings that come after the one for even pages, where the one for even pages is put. */
const SETTINGS_AFTER_EVEN = ['bookFoldPrinting', 'bookFoldRevPrinting', 'bookFoldPrintingSheets', 'drawingGridHorizontalSpacing', 'drawingGridVerticalSpacing', 'displayHorizontalDrawingGridEvery', 'displayVerticalDrawingGridEvery', 'doNotUseMarginsForDrawingGridOrigin', 'drawingGridHorizontalOrigin', 'drawingGridVerticalOrigin', 'doNotShadeFormData', 'noPunctuationKerning', 'characterSpacingControl', 'printTwoOnOne', 'strictFirstAndLastChars', 'noLineBreaksAfter', 'noLineBreaksBefore', 'savePreviewPicture', 'doNotValidateAgainstSchema', 'saveInvalidXml', 'ignoreMixedContent', 'alwaysShowPlaceholderText', 'doNotDemarcateInvalidXml', 'saveXmlDataOnly', 'useXSLTWhenSaving', 'saveThroughXslt', 'showXMLTags', 'alwaysMergeEmptyNamespace', 'updateFields', 'hdrShapeDefaults', 'footnotePr', 'endnotePr', 'compat', 'docVars', 'rsids', 'mathPr', 'uiCompat97To2003', 'attachedSchema', 'themeFontLang', 'clrSchemeMapping', 'doNotIncludeSubdocsInStats', 'doNotAutoCompressPictures', 'forceUpgrade', 'captions', 'readModeInkLockDown', 'smartTagType', 'schemaLibrary', 'shapeDefaults', 'doNotEmbedSmartTags', 'decimalSymbol', 'listSeparator'];

/** Says whether the even pages of the document show a header and footer of their own: the element is written as Word writes it on, with nothing to switch it off, or taken away. */
export function setEvenPagesDifferent(pkg: DocxPackage, different: boolean): void {
	const settings = pkg.xml('word/settings.xml');
	if (!settings) throw new AppError('unsupported', '文档没有设置部件');
	const root = rootOf(settings);
	for (const one of elementsIn(settings, NS.w, 'evenAndOddHeaders')) one.parentNode?.removeChild(one);
	if (different) {
		const created = settings.createElementNS(NS.w, 'w:evenAndOddHeaders');
		const next = Array.from({ length: root.childNodes.length }, (_, index) => root.childNodes.item(index)).find((node) => node && node.nodeType === 1 && SETTINGS_AFTER_EVEN.includes((node as XmlElement).localName ?? ''));
		root.insertBefore(created, next ?? null);
	}
	pkg.setXml('word/settings.xml', settings);
}

/** What a field of a header or footer works out, by its instruction, as it is spoken of. */
const FIELD_NAMES: Record<string, string> = { PAGE: '页码', NUMPAGES: '总页数' };

/**
 * What a header or footer shows, as one line: the text of its paragraphs,
 * with each field named by what it works out rather than by the number it
 * last showed, as "第 «页码» 页 / «总页数»". Its paragraphs are told apart
 * by a vertical bar.
 */
export function storyLine(pkg: DocxPackage, story: string): string {
	const doc = pkg.xml(story);
	if (!doc) return '';
	return childrenIn(rootOf(doc), NS.w, 'p')
		.map((paragraph) => {
			let line = '';
			// The instruction of the field being read, from its beginning to its separation; null outside one.
			let instruction: string | null = null;
			// Inside the result a field last showed, which is not its text.
			let result = false;
			for (const run of childrenIn(paragraph, NS.w, 'r')) {
				const mark = childIn(run, NS.w, 'fldChar');
				const kind = mark ? attr(mark, 'fldCharType') : null;
				if (kind === 'begin') {
					instruction = '';
					continue;
				}
				if (kind === 'separate') {
					result = true;
					continue;
				}
				if (kind === 'end') {
					const name = FIELD_NAMES[(instruction ?? '').trim().toUpperCase()];
					line += name ? `«${name}»` : '';
					instruction = null;
					result = false;
					continue;
				}
				const text = childIn(run, NS.w, 'instrText');
				if (text) {
					instruction = (instruction ?? '') + (text.textContent ?? '');
					continue;
				}
				if (result) continue;
				const shown = childIn(run, NS.w, 't');
				if (shown) line += shown.textContent ?? '';
			}
			return line;
		})
		.join('｜');
}

/** How a section's header or footer of a kind of page stands. */
export type StoryStanding = {
	use: StoryUse;
	/** Whether pages of that kind show a header or footer of their own at all: the first page when the section says so, the even pages when the document says so. */
	shown: boolean;
	/** What its pages show, as a line; null when no part is in effect, and so blank. */
	line: string | null;
	/** The sections that name the same part themselves. */
	sharingWith: number[];
	/**
	 * Whether the section shows what the section before it shows: because it
	 * names nothing itself, or because it names the very part that one does.
	 * Never so for the first section, which has none before it.
	 */
	linked: boolean;
};

/** How a section has a header or footer of a kind of page: what its pages show, and whether it follows the section before. */
export function storyStanding(pkg: DocxPackage, stories: SectionStories[], index: number, at: StoryAt): StoryStanding {
	const section = stories[index];
	if (!section) throw new AppError('unsupported', '找不到光标所在的节');
	const use = section[at.kind][at.type];
	const before = stories[index - 1]?.[at.kind][at.type];
	return {
		use,
		shown: at.type === 'default' || (at.type === 'first' ? section.firstDifferent : evenPagesDifferent(pkg)),
		line: use.part ? storyLine(pkg, use.part) : null,
		sharingWith: stories.filter((one, other) => other !== index && one[at.kind][at.type].own && one[at.kind][at.type].part === use.part).map((one) => one.index),
		linked: index > 0 && (!use.own || use.part === before?.part),
	};
}

/**
 * Says whether the first page of a section shows a header and footer of their
 * own. On, and none was in effect for its first pages, the section gets ones
 * of its own, empty as Word makes them. Off, the first pages show what the
 * others do; what was made for them stays, for when it is switched on again.
 */
export function setFirstStoryDifferent(pkg: DocxPackage, part: string, stories: SectionStories[], index: number, different: boolean): void {
	const section = stories[index];
	const doc = pkg.xml(part);
	if (!section || !doc) throw new AppError('unsupported', '找不到光标所在的节');
	setFirstPageDifferent(doc, section.properties, different);
	pkg.setXml(part, doc);
	if (!different) return;
	for (const kind of STORY_KINDS) if (section[kind].first.part === null) storyToChange(pkg, part, stories, index, { kind, type: 'first' }, true);
}
