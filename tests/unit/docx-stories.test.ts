import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { DocxPackage, NS, attr, childIn, childrenIn, elementsIn, rootOf, type XmlElement } from '../../src/office/docx/package';
import { ensureParagraphIds } from '../../src/office/docx/normalize';
import { paragraphById } from '../../src/office/docx/paragraphs';
import { marginsOf, paperOf, sectionChild, sectionIndex, sectionOf, sectionsOf, setFirstPageDifferent, setMargins, setPaper, textAreaOf } from '../../src/office/docx/sections';
import { appendField, copyStory, discardStory, evenPagesDifferent, fieldsIn, linkStory, setEvenPagesDifferent, setFirstStoryDifferent, setStoryReference, setStoryText, storiesOf, storyLine, storyReference, storyStanding, storyTexts, storyToChange } from '../../src/office/docx/stories';

const sample = (): Uint8Array => new Uint8Array(readFileSync(join(import.meta.dirname, '../fixtures/source/项目.docx')));
const PART = 'word/document.xml';

async function opened(): Promise<DocxPackage> {
	const pkg = await DocxPackage.open(sample());
	ensureParagraphIds(pkg);
	return pkg;
}

/** How each section has its header and footer of each kind of page: the part, or `=n` for the one section n names, or `-` for none. */
const uses = (pkg: DocxPackage, kind: 'header' | 'footer'): string[][] =>
	storiesOf(pkg).map((section) =>
		(['default', 'first', 'even'] as const).map((type) => {
			const use = section[kind][type];
			return use.part === null ? '-' : use.own ? use.part.replace(/^word\//, '').replace(/\.xml$/, '') : `=${use.from}`;
		}),
	);

describe('sections and headers: the paper and margins of each section, and the header and footer its pages show (W04)', () => {
	it('reads the sample: two sections, the second showing the first one’s header and footer without naming them', async () => {
		const pkg = await opened();
		const doc = pkg.xml(PART)!;
		const sections = sectionsOf(doc);
		expect(sections).toHaveLength(2);
		expect(sections.map((one) => paperOf(one.properties))).toEqual([
			{ width: 11906, height: 16838, landscape: false },
			{ width: 16838, height: 11906, landscape: true },
		]);
		expect(marginsOf(sections[0]!.properties)).toEqual({ left: 1440, right: 1440, top: 1440, bottom: 1440 });
		expect(textAreaOf(sections[0]!.properties)).toEqual({ width: 9026, height: 13958 });
		// The text range of a section: the paragraphs before the break are the first section's, those after the second's.
		expect(sectionOf(doc, paragraphById(pkg, '40000005')!.element)).toBe(sections[0]!.properties);
		expect(sectionOf(doc, paragraphById(pkg, '4000000B')!.element)).toBe(sections[0]!.properties);
		expect(sectionOf(doc, paragraphById(pkg, '4000000C')!.element)).toBe(sections[1]!.properties);
		expect(sectionIndex(doc, sections[1]!.properties)).toBe(1);
		expect(sectionIndex(doc, sections[0]!.properties)).toBe(0);
		// The first section names a header and a footer; the second shows them through it. No section has ones for its first page or its even pages.
		expect(uses(pkg, 'header')).toEqual([['header1', '-', '-'], ['=0', '-', '-']]);
		expect(uses(pkg, 'footer')).toEqual([['footer1', '-', '-'], ['=0', '-', '-']]);
		expect(storiesOf(pkg).map((one) => one.firstDifferent)).toEqual([false, false]);
		// The sample carries the setting for even pages, switched off by its value: the even pages show what the others do.
		expect(evenPagesDifferent(pkg)).toBe(false);
		expect(storyTexts(pkg, 'word/header1.xml')).toEqual(['内测']);
		expect(fieldsIn(pkg, 'word/footer1.xml')).toEqual(['PAGE', 'NUMPAGES']);
		// What the pages show, with each field by what it works out.
		expect(storyLine(pkg, 'word/footer1.xml')).toBe('第 «页码» 页 / «总页数»');
		// How the two sections stand: the first has its header and footer and does not follow any; the second follows it.
		// How the two sections stand: the first has its header and footer and does not follow any; the second follows it, showing the part the first names.
		expect(storyStanding(pkg, storiesOf(pkg), 0, { kind: 'header', type: 'default' })).toMatchObject({ use: { part: 'word/header1.xml', own: true, from: 0 }, shown: true, line: '内测', sharingWith: [], linked: false });
		expect(storyStanding(pkg, storiesOf(pkg), 1, { kind: 'footer', type: 'default' })).toMatchObject({ use: { part: 'word/footer1.xml', own: false, from: 0 }, shown: true, line: '第 «页码» 页 / «总页数»', sharingWith: [0], linked: true });
		// A first page that is not different shows what the others do, and so has no header of its own to show.
		expect(storyStanding(pkg, storiesOf(pkg), 0, { kind: 'header', type: 'first' })).toMatchObject({ shown: false, linked: false });
		expect(storyStanding(pkg, storiesOf(pkg), 1, { kind: 'header', type: 'first' })).toMatchObject({ shown: false, linked: true });
	});

	it('turns the paper and sets the margins of a section, a landscape page always wider than tall and a portrait one taller than wide', async () => {
		const pkg = await opened();
		const doc = pkg.xml(PART)!;
		const first = sectionsOf(doc)[0]!.properties;
		// Landscape, whichever way round the sizes are given: the longer side is the width, and the page says it is landscape.
		setPaper(doc, first, { width: 11906, height: 16838, landscape: true });
		expect(paperOf(first)).toEqual({ width: 16838, height: 11906, landscape: true });
		setPaper(doc, first, { width: 16838, height: 11906, landscape: true });
		expect(paperOf(first)).toEqual({ width: 16838, height: 11906, landscape: true });
		// Portrait: the shorter side is the width, and the page says nothing, as Word writes a portrait page.
		setPaper(doc, first, { width: 16838, height: 11906, landscape: false });
		expect(paperOf(first)).toEqual({ width: 11906, height: 16838, landscape: false });
		expect(childIn(first, NS.w, 'pgSz')!.hasAttribute('w:orient')).toBe(false);
		// The margins, in twips; the room left for text follows from both.
		setMargins(doc, first, { left: 1440, right: 2880, top: 720, bottom: 1440 });
		expect(marginsOf(first)).toEqual({ left: 1440, right: 2880, top: 720, bottom: 1440 });
		expect(textAreaOf(first)).toEqual({ width: 7586, height: 14678 });
		// A section without its paper and margins gets them where the schema lists them: after the type, before the columns.
		const bare = doc.createElementNS(NS.w, 'w:sectPr');
		bare.appendChild(doc.createElementNS(NS.w, 'w:cols'));
		const type = doc.createElementNS(NS.w, 'w:type');
		bare.insertBefore(type, bare.firstChild);
		setPaper(doc, bare, { width: 11906, height: 16838, landscape: false });
		setMargins(doc, bare, { left: 1440, right: 1440, top: 1440, bottom: 1440 });
		expect(Array.from({ length: bare.childNodes.length }, (_, index) => (bare.childNodes.item(index) as XmlElement).localName)).toEqual(['type', 'pgSz', 'pgMar', 'cols']);
		expect(sectionChild(doc, bare, 'cols')).toBe(bare.lastChild);
		// The first-page flag comes after the columns and goes without a trace.
		setFirstPageDifferent(doc, bare, true);
		expect(Array.from({ length: bare.childNodes.length }, (_, index) => (bare.childNodes.item(index) as XmlElement).localName)).toEqual(['type', 'pgSz', 'pgMar', 'cols', 'titlePg']);
		setFirstPageDifferent(doc, bare, false);
		expect(bare.getElementsByTagNameNS(NS.w, 'titlePg').length).toBe(0);
	});

	it('gives the second section a header of its own by copying the one it shows, so that a change to it leaves the first section as it was', async () => {
		const pkg = await opened();
		let stories = storiesOf(pkg);
		const copy = storyToChange(pkg, PART, stories, 1, { kind: 'header', type: 'default' }, false);
		expect(copy).toBe('word/header2.xml');
		// The second section names the copy; the first still names the original; both show the same text for now.
		expect(uses(pkg, 'header')).toEqual([['header1', '-', '-'], ['header2', '-', '-']]);
		expect(storyTexts(pkg, copy!)).toEqual(['内测']);
		expect(pkg.text('[Content_Types].xml')).toContain('/word/header2.xml');
		expect(pkg.relationshipsOfType(PART, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/header').map((one) => one.target)).toEqual(['header1.xml', 'header2.xml']);
		// The references stand first among the section's properties, before the rest as it was.
		const properties = stories[1]!.properties;
		expect(Array.from({ length: properties.childNodes.length }, (_, index) => (properties.childNodes.item(index) as XmlElement).localName).slice(0, 3)).toEqual(['headerReference', 'type', 'pgSz']);
		// Changing the copy changes the second section alone.
		setStoryText(pkg, 'word/header2.xml', '外发');
		expect(storyTexts(pkg, 'word/header1.xml')).toEqual(['内测']);
		expect(storyTexts(pkg, 'word/header2.xml')).toEqual(['外发']);
		// Neither follows the other any more.
		expect(storyStanding(pkg, storiesOf(pkg), 1, { kind: 'header', type: 'default' })).toMatchObject({ shown: true, line: '外发', sharingWith: [], linked: false });
		// Asked for again, the section's own part is given as it is, not copied once more.
		stories = storiesOf(pkg);
		expect(storyToChange(pkg, PART, stories, 1, { kind: 'header', type: 'default' }, false)).toBe('word/header2.xml');
		expect(pkg.has('word/header3.xml')).toBe(false);
		// A part that two sections name is copied before either changes it for itself alone.
		const relationshipId = (reference: XmlElement): string => reference.getAttributeNS(NS.r, 'id') ?? '';
		const shared = storyReference(stories[0]!.properties, 'header', 'default')!;
		const second = stories[1]!;
		const had = relationshipId(storyReference(second.properties, 'header', 'default')!);
		const doc = pkg.xml(PART)!;
		// Naming another part gives back the relationship that was named before.
		expect(setStoryReference(doc, second.properties, 'header', 'default', relationshipId(shared))).toBe(had);
		expect(pkg.targetOf(PART, had)).toBe('word/header2.xml');
		pkg.setXml(PART, doc);
		expect(uses(pkg, 'header')).toEqual([['header1', '-', '-'], ['header1', '-', '-']]);
		// Two sections naming one part: each shares it, and the second follows the first by doing so.
		expect(storyStanding(pkg, storiesOf(pkg), 0, { kind: 'header', type: 'default' })).toMatchObject({ sharingWith: [1], linked: false });
		expect(storyStanding(pkg, storiesOf(pkg), 1, { kind: 'header', type: 'default' })).toMatchObject({ sharingWith: [0], linked: true });
		stories = storiesOf(pkg);
		expect(storyToChange(pkg, PART, stories, 0, { kind: 'header', type: 'default' }, false)).toBe('word/header3.xml');
		expect(uses(pkg, 'header')).toEqual([['header3', '-', '-'], ['header1', '-', '-']]);
		// The first section's pages now show the copy, which is the text the original had.
		expect(storyTexts(pkg, 'word/header3.xml')).toEqual(['内测']);
	});

	it('links a section to the one before it again, taking the part away that nothing shows any more', async () => {
		const pkg = await opened();
		let stories = storiesOf(pkg);
		storyToChange(pkg, PART, stories, 1, { kind: 'header', type: 'default' }, false);
		storyToChange(pkg, PART, stories, 1, { kind: 'footer', type: 'default' }, false);
		expect(uses(pkg, 'footer')).toEqual([['footer1', '-', '-'], ['footer2', '-', '-']]);
		stories = storiesOf(pkg);
		linkStory(pkg, PART, stories, 1, { kind: 'footer', type: 'default' });
		expect(uses(pkg, 'footer')).toEqual([['footer1', '-', '-'], ['=0', '-', '-']]);
		// The copy went with the relationship that led to it and its content type; the header copy stays, still shown.
		expect([pkg.has('word/footer2.xml'), pkg.text('[Content_Types].xml').includes('/word/footer2.xml'), pkg.relationshipsOfType(PART, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer').length]).toEqual([false, false, 1]);
		expect(pkg.has('word/header2.xml')).toBe(true);
		// What is already shown from the section before cannot be linked again, and the first section has none before it.
		expect(() => linkStory(pkg, PART, storiesOf(pkg), 1, { kind: 'footer', type: 'default' })).toThrow('已经沿用前一节');
		expect(() => linkStory(pkg, PART, storiesOf(pkg), 0, { kind: 'header', type: 'default' })).toThrow('第一节没有前一节');
		// A copy keeps the relationships of what it was made from: a header with a picture in it has the picture too.
		const header = pkg.xml('word/header1.xml')!;
		const relationship = pkg.addRelationship('word/header1.xml', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image', 'media/image1.png');
		expect(() => void relationship);
		const run = header.createElementNS(NS.w, 'w:r');
		const picture = header.createElementNS(NS.w, 'w:pict');
		run.appendChild(picture);
		childIn(header.documentElement, NS.w, 'p')!.appendChild(run);
		pkg.setXml('word/header1.xml', header);
		expect(copyStory(pkg, 'word/header1.xml')).toBe('word/header3.xml');
		expect(pkg.relationshipsOfType('word/header3.xml', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image').map((one) => one.target)).toEqual(['media/image1.png']);
		expect(pkg.bytesOf('word/header3.xml')).toEqual(pkg.bytesOf('word/header1.xml'));
		// A part something still leads to is not taken away; one nothing does is, with the relationships it had.
		expect(discardStory(pkg, 'word/header1.xml')).toBe(false);
		expect(discardStory(pkg, 'word/header3.xml')).toBe(true);
		expect([pkg.has('word/header3.xml'), pkg.has('word/_rels/header3.xml.rels'), pkg.text('[Content_Types].xml').includes('/word/header3.xml')]).toEqual([false, false, false]);
		// The picture it showed stays: the first section's header still relates to it.
		expect(pkg.has('word/media/image1.png')).toBe(true);
	});

	it('gives the first page of a section a header and footer of their own, copies of the ones its other pages show, and takes the flag away without forgetting them', async () => {
		const pkg = await opened();
		let stories = storiesOf(pkg);
		setFirstStoryDifferent(pkg, PART, stories, 0, true);
		stories = storiesOf(pkg);
		expect(stories.map((one) => one.firstDifferent)).toEqual([true, false]);
		// The second section has the first page's header and footer over from the first, ready for when its first pages differ.
		expect(uses(pkg, 'header')).toEqual([['header1', 'header2', '-'], ['=0', '=0', '-']]);
		expect(uses(pkg, 'footer')).toEqual([['footer1', 'footer2', '-'], ['=0', '=0', '-']]);
		// Made as Word makes them: empty, to be filled for the first page.
		expect(storyTexts(pkg, 'word/header2.xml')).toEqual(['']);
		// The first page's header is the section's own: a change to it leaves the other pages alone.
		expect(storyToChange(pkg, PART, stories, 0, { kind: 'header', type: 'first' }, false)).toBe('word/header2.xml');
		setStoryText(pkg, 'word/header2.xml', '首页');
		expect(storyTexts(pkg, 'word/header1.xml')).toEqual(['内测']);
		// Off: the first pages show what the others do, and what was made for them stays for when it is on again.
		setFirstStoryDifferent(pkg, PART, stories, 0, false);
		stories = storiesOf(pkg);
		expect(stories.map((one) => one.firstDifferent)).toEqual([false, false]);
		expect(pkg.has('word/header2.xml')).toBe(true);
		setFirstStoryDifferent(pkg, PART, stories, 0, true);
		expect(storiesOf(pkg).map((one) => one.firstDifferent)).toEqual([true, false]);
		expect(storyTexts(pkg, 'word/header2.xml')).toEqual(['首页']);
		// The second section, switched on, takes the first page's header over from the first, as it does its other pages.
		setFirstStoryDifferent(pkg, PART, storiesOf(pkg), 1, true);
		expect(storiesOf(pkg)[1]!.header.first).toEqual({ part: 'word/header2.xml', own: false, from: 0 });
	});

	it('says whether the even pages of the document show a header and footer of their own, and gives the section ones when none was in effect', async () => {
		const pkg = await opened();
		// The sample carries the setting switched off by its value, as Word writes it: the even pages show what the others do.
		expect(evenPagesDifferent(pkg)).toBe(false);
		setEvenPagesDifferent(pkg, false);
		expect(evenPagesDifferent(pkg)).toBe(false);
		expect(pkg.xml('word/settings.xml')!.getElementsByTagNameNS(NS.w, 'evenAndOddHeaders').length).toBe(0);
		setEvenPagesDifferent(pkg, true);
		expect(evenPagesDifferent(pkg)).toBe(true);
		// On, the element has no value to switch it off.
		expect(attr(childIn(rootOf(pkg.xml('word/settings.xml')!), NS.w, 'evenAndOddHeaders'), 'val')).toBeNull();
		// Written where the schema lists it: after the tab stop, before the compatibility settings.
		const root = rootOf(pkg.xml('word/settings.xml')!);
		const names = Array.from({ length: root.childNodes.length }, (_, index) => (root.childNodes.item(index) as XmlElement).localName ?? '');
		expect(names.indexOf('evenAndOddHeaders')).toBeGreaterThan(names.indexOf('defaultTabStop'));
		if (names.includes('compat')) expect(names.indexOf('evenAndOddHeaders')).toBeLessThan(names.indexOf('compat'));
		// Even pages now show a header of their own, and none is in effect: blank, and for the first section no one to follow.
		expect(storyStanding(pkg, storiesOf(pkg), 0, { kind: 'header', type: 'even' })).toMatchObject({ shown: true, line: null, linked: false });
		expect(storyStanding(pkg, storiesOf(pkg), 1, { kind: 'header', type: 'even' })).toMatchObject({ shown: true, line: null, linked: true });
		// The second section gets a header for its even pages of its own, empty as Word makes a new one.
		expect(storyToChange(pkg, PART, storiesOf(pkg), 1, { kind: 'header', type: 'even' }, true)).toBe('word/header2.xml');
		expect(storyTexts(pkg, 'word/header2.xml')).toEqual(['']);
		expect(uses(pkg, 'header')).toEqual([['header1', '-', '-'], ['=0', '-', 'header2']]);
		// With none in effect and none to be made, nothing is given.
		expect(storyToChange(pkg, PART, storiesOf(pkg), 0, { kind: 'footer', type: 'even' }, false)).toBeNull();
		expect(storiesOf(pkg)[0]!.footer.even.part).toBeNull();
	});

	it('adds page-number fields to a footer as Word writes them, and puts a text as the whole of a header', async () => {
		const pkg = await opened();
		appendField(pkg, 'word/footer1.xml', 'PAGE');
		expect(fieldsIn(pkg, 'word/footer1.xml')).toEqual(['PAGE', 'NUMPAGES', 'PAGE']);
		const footer = pkg.xml('word/footer1.xml')!;
		const paragraph = childIn(footer.documentElement, NS.w, 'p')!;
		// The last five runs: the beginning, the instruction, the separation, the result, and the end.
		const tail = childrenIn(paragraph, NS.w, 'r').slice(-5).map((run) => {
			const held = run.firstChild as XmlElement | null;
			return held ? `${held.localName}:${held.getAttribute('w:fldCharType') ?? (held.textContent ?? '').trim()}` : '';
		});
		expect(tail).toEqual(['fldChar:begin', 'instrText:PAGE', 'fldChar:separate', 't:1', 'fldChar:end']);
		expect(elementsIn(paragraph, NS.w, 'instrText').at(-1)!.textContent).toBe(' PAGE ');
		// A header that is not there refuses, as everything here does.
		expect(() => appendField(pkg, 'word/header2.xml', 'NUMPAGES')).toThrow('找不到');
		// A text as the whole of a header: one paragraph, keeping its properties; the fields are gone with the rest.
		setStoryText(pkg, 'word/footer1.xml', '第 X 页');
		expect(storyTexts(pkg, 'word/footer1.xml')).toEqual(['第 X 页']);
		expect(fieldsIn(pkg, 'word/footer1.xml')).toEqual([]);
		expect(childIn(pkg.xml('word/footer1.xml')!.documentElement, NS.w, 'p')!.firstChild && (childIn(pkg.xml('word/footer1.xml')!.documentElement, NS.w, 'p')!.firstChild as XmlElement).localName).toBe('pPr');
		setStoryText(pkg, 'word/footer1.xml', '');
		expect(storyTexts(pkg, 'word/footer1.xml')).toEqual(['']);
		expect(childIn(pkg.xml('word/footer1.xml')!.documentElement, NS.w, 'p')!.getElementsByTagNameNS(NS.w, 'r').length).toBe(0);
		// A field added after a text shows as that text and the field; on its own, with nothing before it.
		appendField(pkg, 'word/header1.xml', 'NUMPAGES');
		appendField(pkg, 'word/footer1.xml', 'PAGE');
		expect(storyLine(pkg, 'word/header1.xml')).toBe('内测 «总页数»');
		expect(storyLine(pkg, 'word/footer1.xml')).toBe('«页码»');
		expect(storyLine(pkg, 'word/header2.xml')).toBe('');
		// Two paragraphs are told apart.
		const header = pkg.xml('word/header1.xml')!;
		const second = header.createElementNS(NS.w, 'w:p');
		const run = header.createElementNS(NS.w, 'w:r');
		const shown = header.createElementNS(NS.w, 'w:t');
		shown.textContent = '第二节行';
		run.appendChild(shown);
		second.appendChild(run);
		rootOf(header).appendChild(second);
		pkg.setXml('word/header1.xml', header);
		expect(storyLine(pkg, 'word/header1.xml')).toBe('内测 «总页数»｜第二节行');
	});
});
