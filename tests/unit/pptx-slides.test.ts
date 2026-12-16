import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { DocxPackage, serializeXml } from '../../src/office/docx/package';
import { PPT, deckProblems, linksToSlide, notesTextIn, removeSlideIn, setSlideHidden, slideTitleIn, slidesIn } from '../../src/office/pptx/slides';
import { NOTES, PRESENTATION, SLIDE_IDS, SLIDE_RELS, SLIDES, deckChanged, hiddenSlide, reordered, twoParagraphNotes, withReferences, withoutNotes } from '../browser/pptx-samples';

const fixture = (): Uint8Array => new Uint8Array(readFileSync(join(import.meta.dirname, '../fixtures/source/演示.pptx')));
const flat = (pkg: DocxPackage, part: string): string => pkg.text(part).replace(/>\s+</g, '><');
/**
 * Every part as it stands, by name. An XML part is compared as what it says — parsed and written again — as a part that was only read is written the
 * same way but not with the same bytes; a binary part by its bytes. Taken once nothing more is written to the package.
 */
const standing = (pkg: DocxPackage): Map<string, string> =>
	new Map(
		[...pkg.parts.keys()].sort().map((one) => {
			const doc = /\.(xml|rels)$/.test(one) ? pkg.xml(one) : null;
			return [one, doc ? serializeXml(doc) : Array.from(pkg.bytesOf(one) ?? []).join(',')];
		}),
	);
const LAYOUT = 'ppt/slideLayouts/slideLayout1.xml';

describe('slides of a presentation read and changed in the file itself (chapter 10, P01)', () => {
	it('P01.1 the slides are read in the order the deck lists them, not by the number in the name of their parts; each with the number the file gives it, where it is, whether it is hidden, its layout and its notes', async () => {
		const pkg = await DocxPackage.open(await deckChanged(fixture(), reordered, hiddenSlide(1)));
		expect(slidesIn(pkg)).toEqual([
			{ id: SLIDE_IDS[2], part: SLIDES[2], relId: SLIDE_RELS[2], hidden: false, layout: LAYOUT, notes: NOTES[2], title: '丙' },
			{ id: SLIDE_IDS[0], part: SLIDES[0], relId: SLIDE_RELS[0], hidden: false, layout: LAYOUT, notes: NOTES[0], title: '甲' },
			{ id: SLIDE_IDS[1], part: SLIDES[1], relId: SLIDE_RELS[1], hidden: true, layout: LAYOUT, notes: NOTES[1], title: '乙' },
		]);
		// A slide without notes says so, and its layout is still known.
		const bare = await DocxPackage.open(await deckChanged(fixture(), withoutNotes(2)));
		expect(slidesIn(bare)[2]).toMatchObject({ notes: null, layout: LAYOUT });
	});

	it('P01.3 hiding a slide, and showing it again, writes that slide alone; the other parts keep their bytes, and every slide keeps the number the file gives it', async () => {
		const source = await DocxPackage.open(fixture());
		const before = standing(source);
		const pkg = await DocxPackage.open(fixture());
		setSlideHidden(pkg, SLIDES[1], true);
		expect(flat(pkg, SLIDES[1]).match(/<p:sld [^>]*>/)?.[0]).toMatch(/ show="0"/);
		expect(slidesIn(pkg).map((one) => [one.id, one.hidden])).toEqual([[256, false], [257, true], [258, false]]);
		for (const [name, bytes] of before) {
			if (name !== SLIDES[1]) expect(standing(pkg).get(name), name).toBe(bytes);
		}
		setSlideHidden(pkg, SLIDES[1], false);
		expect(flat(pkg, SLIDES[1]).match(/<p:sld [^>]*>/)?.[0]).not.toMatch(/ show=/);
		expect(slidesIn(pkg).map((one) => one.hidden)).toEqual([false, false, false]);
		// A part that is not a slide is refused, and nothing is written.
		const kept = standing(pkg);
		expect(() => setSlideHidden(pkg, LAYOUT, true)).toThrow('不是幻灯片');
		expect(() => setSlideHidden(pkg, 'ppt/slides/slide9.xml', true)).toThrow('没有幻灯片');
		expect(standing(pkg)).toEqual(kept);
	});

	it('P01.3 the notes of a slide are read as its text, a line for each paragraph; a slide without notes has none', async () => {
		const pkg = await DocxPackage.open(await deckChanged(fixture(), twoParagraphNotes, withoutNotes(2)));
		expect(notesTextIn(pkg, SLIDES[0])).toBe('甲页备注\n第二段');
		expect(notesTextIn(pkg, SLIDES[1])).toBe('乙页备注');
		expect(notesTextIn(pkg, SLIDES[2])).toBeNull();
	});

	it('P01.3 what names a slide is listed before it is taken away: a section, a custom show and the links on other slides; a slide only its section holds says just that', async () => {
		const pkg = await DocxPackage.open(await deckChanged(fixture(), withReferences));
		expect(linksToSlide(pkg, SLIDES[2])).toEqual({ sections: ['第二节'], shows: ['简短放映'], links: [{ part: SLIDES[0], count: 1 }] });
		expect(linksToSlide(pkg, SLIDES[1])).toEqual({ sections: ['第一节'], shows: [], links: [] });
	});

	it('P01.3 taking a slide away removes it from the list, with its part, its notes and its relationship, and cleans up what named it; what other slides share is kept, and the file stands its check', async () => {
		const source = await DocxPackage.open(await deckChanged(fixture(), withReferences));
		const before = standing(source);
		const pkg = await DocxPackage.open(await deckChanged(fixture(), withReferences));
		expect(removeSlideIn(pkg, SLIDES[2])).toEqual({ sections: ['第二节'], shows: ['简短放映'], links: [{ part: SLIDES[0], count: 1 }] });
		// The list of slides: 丙 gone, 甲 and 乙 with the numbers they had.
		expect(slidesIn(pkg).map((one) => [one.id, one.part, one.relId])).toEqual([[256, SLIDES[0], SLIDE_RELS[0]], [257, SLIDES[1], SLIDE_RELS[1]]]);
		// The slide, its relationships, its notes and theirs, and the content type of the notes.
		for (const gone of [SLIDES[2], 'ppt/slides/_rels/slide3.xml.rels', NOTES[2], 'ppt/notesSlides/_rels/notesSlide3.xml.rels']) expect(pkg.has(gone), gone).toBe(false);
		expect(flat(pkg, '[Content_Types].xml')).not.toContain('notesSlide3');
		// The custom show is gone, as it had nothing left; the first section keeps 甲 and 乙, the second is gone.
		expect(flat(pkg, PRESENTATION)).not.toContain('custShow');
		expect(flat(pkg, PRESENTATION)).toMatch(/<p14:sldIdLst><p14:sldId id="256"\/><p14:sldId id="257"\/><\/p14:sldIdLst><\/p14:section><\/p14:sectionLst>/);
		// The link on 甲: its click and its relationship are gone, the text stays.
		expect(flat(pkg, SLIDES[0])).not.toContain('hlinkClick');
		expect(flat(pkg, SLIDES[0])).toContain('<a:t>甲</a:t>');
		expect(pkg.relationshipsOfType(SLIDES[0], 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide')).toEqual([]);
		// What other slides share, and what the deck has that is no slide's: kept as they were.
		for (const kept of ['ppt/media/image-1-1.png', 'ppt/charts/chart1.xml', 'ppt/slideMasters/slideMaster1.xml', 'ppt/theme/theme1.xml', 'ppt/notesMasters/notesMaster1.xml', NOTES[0], SLIDES[1]]) {
			expect(standing(pkg).get(kept), kept).toBe(before.get(kept));
		}
		expect(deckProblems(pkg)).toEqual([]);
	});

	it('P01.3 a slide that was taken away without cleaning up after it is told by the check of the file: a show, a section or a link that leads nowhere', async () => {
		// What the engine leaves when it takes 丙 away on its own: the list and the parts are right, but the show, the section and the link on 甲 still name 丙.
		const pkg = await DocxPackage.open(await deckChanged(fixture(), withReferences));
		const link = pkg.relationshipsOfType(SLIDES[0], 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide')[0]!;
		for (const one of Array.from(pkg.xml(PRESENTATION)!.getElementsByTagNameNS(PPT.p, 'sldId'))) {
			if (one.getAttributeNS(PPT.r, 'id') === SLIDE_RELS[2]) one.parentNode?.removeChild(one);
		}
		pkg.removeRelationship(PRESENTATION, SLIDE_RELS[2]);
		for (const gone of [SLIDES[2], 'ppt/slides/_rels/slide3.xml.rels', NOTES[2], 'ppt/notesSlides/_rels/notesSlide3.xml.rels']) pkg.remove(gone);
		pkg.undeclareContentType(NOTES[2]);
		expect(deckProblems(pkg)).toEqual([
			`${SLIDES[0]} 的关系 ${link.id} 指向了不在包里的部件 ${SLIDES[2]}`,
			'自定义放映「简短放映」引用了不在演示文稿里的幻灯片',
			'节「第二节」引用了不在演示文稿里的幻灯片',
		]);
		// The deck as it was stands its check.
		expect(deckProblems(await DocxPackage.open(await deckChanged(fixture(), withReferences)))).toEqual([]);
	});

	it('P01.1 a slide is named by the first text on it, for the list to show beside its picture', async () => {
		const pkg = await DocxPackage.open(fixture());
		expect([slideTitleIn(pkg, SLIDES[0]), slideTitleIn(pkg, SLIDES[1]), slideTitleIn(pkg, SLIDES[2])]).toEqual(['甲', '乙', '丙']);
	});
});
