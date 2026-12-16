/**
 * Decks made from the synthetic sample 「演示」 — three slides 甲, 乙 and 丙 — by changes in their parts, for what the operations on slides are to read, to keep and to clean up:
 * an order of slides that differs from the numbers of their parts, a slide the file hides, notes of several paragraphs, and a slide that a section, a custom show and a link on
 * another slide still name. Nothing in them is real.
 */
import { DocxPackage } from '../../src/office/docx/package';
import { PPT } from '../../src/office/pptx/slides';

export const PRESENTATION = 'ppt/presentation.xml';
export const PRESENTATION_RELS = 'ppt/_rels/presentation.xml.rels';
/** The parts of 甲, 乙 and 丙, in the order the sample lists them. */
export const SLIDES = ['ppt/slides/slide1.xml', 'ppt/slides/slide2.xml', 'ppt/slides/slide3.xml'] as const;
export const NOTES = ['ppt/notesSlides/notesSlide1.xml', 'ppt/notesSlides/notesSlide2.xml', 'ppt/notesSlides/notesSlide3.xml'] as const;
/** The relationship ids the sample's presentation part leads to 甲, 乙 and 丙 by. */
export const SLIDE_RELS = ['rId2', 'rId3', 'rId4'] as const;
/** The numbers the sample gives 甲, 乙 and 丙 in its list of slides. */
export const SLIDE_IDS = [256, 257, 258] as const;

export type DeckChange = (pkg: DocxPackage, text: (part: string) => string) => void;

/** The deck with several changes made in its parts, one after the other. */
export async function deckChanged(bytes: Uint8Array, ...changes: DeckChange[]): Promise<Uint8Array> {
	let out = bytes;
	for (const change of changes) {
		const pkg = await DocxPackage.open(out);
		change(pkg, (part) => pkg.text(part));
		out = new Uint8Array(await pkg.bytes());
	}
	return out;
}

const RELATIONSHIP = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

/** Lists 丙, then 甲, then 乙: the order of the slides is not the number in the name of their parts. */
export const reordered: DeckChange = (pkg, text) => {
	const before = text(PRESENTATION);
	const list = before.match(/<p:sldIdLst>[\s\S]*?<\/p:sldIdLst>/)?.[0];
	const items = list?.match(/<p:sldId [^>]*\/>/g) ?? [];
	if (!list || items.length !== 3) throw new Error('the sample does not list three slides');
	pkg.setText(PRESENTATION, before.replace(list, `<p:sldIdLst>${items[2]}${items[0]}${items[1]}</p:sldIdLst>`));
};

/**
 * Numbers the objects of every slide as PowerPoint numbers them, 2, 3, 4 on: the generator gives the title and the table of the table sample
 * the same id, and an id is what the objects are told apart by.
 */
export const numberedIds: DeckChange = (pkg) => {
	for (const part of SLIDES) {
		const doc = pkg.xml(part);
		if (!doc) continue;
		let next = 2;
		for (const one of Array.from(doc.getElementsByTagNameNS(PPT.p, 'cNvPr'))) {
			// The tree of objects itself is named first, as id 1; it stays so.
			if (one.parentNode?.localName === 'nvGrpSpPr') continue;
			one.setAttribute('id', String(next++));
		}
	}
};

/** Hides a slide as PowerPoint keeps a hidden one: the file says of the slide that it is not shown. */
export const hiddenSlide = (index: number): DeckChange => (pkg, text) => {
	const before = text(SLIDES[index] ?? '');
	if (!before.includes('<p:sld ')) throw new Error(`part ${SLIDES[index]} does not open as a slide`);
	pkg.setText(SLIDES[index] ?? '', before.replace('<p:sld ', '<p:sld show="0" '));
};

/** Gives the notes of 甲 a second paragraph, so that notes are read with their line breaks. */
export const twoParagraphNotes: DeckChange = (pkg, text) => {
	const before = text(NOTES[0]);
	pkg.setText(NOTES[0], before.replace('</a:p></p:txBody>', '</a:p><a:p><a:r><a:t>第二段</a:t></a:r></a:p></p:txBody>'));
};

/** Takes the notes part of a slide out of the file, with its relationship and its content type: a slide without notes. */
export const withoutNotes = (index: number): DeckChange => (pkg, text) => {
	const slide = SLIDES[index] ?? '';
	const notes = NOTES[index] ?? '';
	const rels = `ppt/slides/_rels/${slide.slice('ppt/slides/'.length)}.rels`;
	pkg.setText(rels, text(rels).replace(/<Relationship [^>]*relationships\/notesSlide"[^>]*\/>/, ''));
	pkg.remove(notes);
	pkg.remove(`ppt/notesSlides/_rels/${notes.slice('ppt/notesSlides/'.length)}.rels`);
	pkg.setText('[Content_Types].xml', text('[Content_Types].xml').replace(new RegExp(`<Override PartName="/${notes.replaceAll('.', '\\.')}"[^>]*/>`), ''));
};

/**
 * A custom show 「简短放映」 of 丙 alone, two sections — 甲 and 乙 in the first, 丙 in the second — and, on 甲, a link that jumps to 丙.
 * The three name 丙, so that taking 丙 away has to clean up after itself; nothing names 甲.
 */
export const withReferences: DeckChange = (pkg, text) => {
	const before = text(PRESENTATION);
	if (before.includes('<p:custShowLst') || before.includes('<p:extLst>')) throw new Error('the sample has a custom show or extensions already');
	const shows = `<p:custShowLst><p:custShow name="简短放映" id="0"><p:sldLst><p:sld r:id="${SLIDE_RELS[2]}"/></p:sldLst></p:custShow></p:custShowLst>`;
	const sections = '<p:extLst><p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"><p14:sectionLst xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" xmlns:p142="http://schemas.microsoft.com/office/powerpoint/2010/12">'
		+ `<p14:section name="第一节" id="{11111111-1111-1111-1111-111111111111}" p142:cm="101000000"><p14:sldIdLst><p14:sldId id="${SLIDE_IDS[0]}"/><p14:sldId id="${SLIDE_IDS[1]}"/></p14:sldIdLst></p14:section>`
		+ `<p14:section name="第二节" id="{22222222-2222-2222-2222-222222222222}" p142:cm="102000000"><p14:sldIdLst><p14:sldId id="${SLIDE_IDS[2]}"/></p14:sldIdLst></p14:section>`
		+ '</p14:sectionLst></p:ext></p:extLst>';
	pkg.setText(PRESENTATION, before.replace('<p:notesSz', `${shows}<p:notesSz`).replace('</p:presentation>', `${sections}</p:presentation>`));
	// The link on 甲: a relationship of its part that leads to 丙, named by a click on the text.
	const id = pkg.addRelationship(SLIDES[0], `${RELATIONSHIP}/slide`, 'slide3.xml');
	pkg.setText(SLIDES[0], text(SLIDES[0]).replace('</a:p>', `<a:endParaRPr lang="zh-CN"><a:hlinkClick r:id="${id}" action="ppaction://hlinksldjump"/></a:endParaRPr></a:p>`));
};
