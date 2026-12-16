import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { AppError } from '../../src/core/contracts';
import { DocxPackage, NS, attr, childIn, elementsIn } from '../../src/office/docx/package';
import { ensureParagraphIds } from '../../src/office/docx/normalize';
import { listIsNumbered, paragraphById, paragraphText, paragraphsIn, paragraphsUnder, renumber, setIndent } from '../../src/office/docx/paragraphs';

async function sample(): Promise<DocxPackage> {
	const pkg = await DocxPackage.open(new Uint8Array(readFileSync(join(import.meta.dirname, '../fixtures/source/项目.docx'))));
	ensureParagraphIds(pkg);
	return pkg;
}

const bodyParagraphs = (pkg: DocxPackage): Array<{ id: string; text: string }> =>
	paragraphsIn(pkg.xml('word/document.xml')!).map((one) => ({ id: one.getAttributeNS(NS.w14, 'paraId') ?? '', text: paragraphText(one) }));

const numIdOf = (pkg: DocxPackage, index: number): string | null => {
	const paragraph = paragraphsIn(pkg.xml('word/document.xml')!)[index]!;
	return attr(childIn(childIn(childIn(paragraph, NS.w, 'pPr'), NS.w, 'numPr'), NS.w, 'numId'), 'val');
};

const indentsOf = (pkg: DocxPackage, index: number): Record<string, string> => {
	const ind = childIn(childIn(paragraphsIn(pkg.xml('word/document.xml')!)[index]!, NS.w, 'pPr'), NS.w, 'ind');
	return Object.fromEntries(Array.from(ind?.attributes ?? []).map((one) => [one.name.replace(/^w:/, ''), one.value]));
};

describe('paragraph indents and list numbering (W02)', () => {
	it('reads a paragraph as the editor does: deleted text left out, an insertion in, a table cell and a text box their own', async () => {
		const pkg = await sample();
		const texts = bodyParagraphs(pkg).map((one) => one.text);
		expect(texts.slice(0, 6)).toEqual(['计划甲', '计划说明：先甲后乙，再核对方向。', '第一步', '第二步', '第三步', '第一段正文（新增）']);
		// Tabs and line breaks count as the characters they are; the alternative of a drawing is not read twice.
		const document = pkg.xml('word/document.xml')!;
		const paragraph = paragraphsIn(document)[0]!;
		const run = document.createElementNS(NS.w, 'w:r');
		run.appendChild(document.createElementNS(NS.w, 'w:tab'));
		run.appendChild(document.createElementNS(NS.w, 'w:br'));
		const shown = document.createElementNS(NS.w, 'w:t');
		shown.appendChild(document.createTextNode('字'));
		run.appendChild(shown);
		paragraph.appendChild(run);
		expect(paragraphText(paragraph)).toBe('计划甲\t\n字');
	});

	it('finds a paragraph by the id the editor knows it by', async () => {
		const pkg = await sample();
		const wanted = bodyParagraphs(pkg)[2]!;
		const found = paragraphById(pkg, wanted.id);
		expect(found?.part).toBe('word/document.xml');
		expect(paragraphText(found!.element)).toBe('第一步');
		expect(paragraphById(pkg, wanted.id.toLowerCase())?.element).toBe(found?.element);
		expect(paragraphById(pkg, '00000000')).toBeNull();
	});

	it('covers the paragraphs a selection runs across, counting each paragraph mark as one character', async () => {
		const pkg = await sample();
		const all = paragraphsIn(pkg.xml('word/document.xml')!);
		// From "第二步" to the end of "第三步": the selection holds the second item, a mark, and the third.
		expect(paragraphsUnder(pkg, 'word/document.xml', all[3]!, '第二步\n第三步').map(paragraphText)).toEqual(['第二步', '第三步']);
		// A selection inside one paragraph covers that paragraph alone, however long its text.
		expect(paragraphsUnder(pkg, 'word/document.xml', all[1]!, '说明')).toHaveLength(1);
	});

	it('writes a first-line indent and a hanging indent so that each replaces the other, in the place the schema lists', async () => {
		const pkg = await sample();
		const all = paragraphsIn(pkg.xml('word/document.xml')!);
		const at = { part: 'word/document.xml', element: all[1]! };
		setIndent(pkg, at, { firstLine: 420 });
		expect(indentsOf(pkg, 1)).toEqual({ firstLine: '420' });
		setIndent(pkg, at, { hanging: 360.4, left: 720 });
		expect(indentsOf(pkg, 1)).toEqual({ left: '720', hanging: '360' });
		setIndent(pkg, at, { firstLine: 210 });
		expect(indentsOf(pkg, 1)).toEqual({ left: '720', firstLine: '210' });
		// Clearing every indent takes the element away again.
		setIndent(pkg, at, { left: null, firstLine: null, hanging: null });
		expect(childIn(childIn(all[1]!, NS.w, 'pPr'), NS.w, 'ind')).toBeNull();
		// On a list paragraph the indent comes after its style and its numbering, in the order the schema lists.
		setIndent(pkg, { part: 'word/document.xml', element: all[2]! }, { left: 1000 });
		expect(indentsOf(pkg, 2)).toEqual({ left: '1000' });
		const properties = childIn(all[2]!, NS.w, 'pPr')!;
		expect(Array.from(properties.childNodes).filter((one) => one.nodeType === 1).map((one) => (one as { localName: string }).localName)).toEqual(['pStyle', 'numPr', 'ind']);
	});

	it('restarts a numbered list with an instance of its own, and the items that follow go with it', async () => {
		const pkg = await sample();
		const all = paragraphsIn(pkg.xml('word/document.xml')!);
		const [first, second, third] = [numIdOf(pkg, 2), numIdOf(pkg, 3), numIdOf(pkg, 4)];
		expect(first).toBe('2');
		expect(second).toBe('2');
		expect(third).toBe('2');
		// The list starts again at the second item.
		expect(renumber(pkg, { part: 'word/document.xml', element: all[3]! }, { action: 'restart', start: 1 })).toEqual({ moved: 2 });
		expect([numIdOf(pkg, 2), numIdOf(pkg, 3), numIdOf(pkg, 4)]).toEqual(['2', '3', '3']);
		const numbering = pkg.xml('word/numbering.xml')!;
		const created = elementsIn(numbering, NS.w, 'num').find((one) => attr(one, 'numId') === '3')!;
		expect(attr(childIn(created, NS.w, 'abstractNumId'), 'val')).toBe(attr(childIn(elementsIn(numbering, NS.w, 'num').find((one) => attr(one, 'numId') === '2')!, NS.w, 'abstractNumId'), 'val'));
		const override = childIn(created, NS.w, 'lvlOverride')!;
		expect(attr(override, 'ilvl')).toBe('0');
		expect(attr(childIn(override, NS.w, 'startOverride'), 'val')).toBe('1');
		// The instance comes after every definition it may use.
		const order = Array.from(numbering.documentElement!.childNodes).filter((one) => one.nodeType === 1).map((one) => (one as { localName: string }).localName);
		expect(order.lastIndexOf('num')).toBe(order.length - 1);
		// The item that follows can go back to the list it came from.
		expect(renumber(pkg, { part: 'word/document.xml', element: paragraphsIn(pkg.xml('word/document.xml')!)[3]! }, { action: 'continue' })).toEqual({ moved: 2 });
		expect([numIdOf(pkg, 2), numIdOf(pkg, 3), numIdOf(pkg, 4)]).toEqual(['2', '2', '2']);
	});

	it('refuses what is not a list, and going on with a list that is not there', async () => {
		const pkg = await sample();
		const all = paragraphsIn(pkg.xml('word/document.xml')!);
		expect(() => renumber(pkg, { part: 'word/document.xml', element: all[1]! }, { action: 'restart', start: 1 })).toThrow(AppError);
		// Nothing before the list continues its definitions.
		expect(() => renumber(pkg, { part: 'word/document.xml', element: all[2]! }, { action: 'continue' })).toThrow(AppError);
		expect(listIsNumbered({ format: 'decimal' })).toBe(true);
		expect(listIsNumbered({ format: 'bullet' })).toBe(false);
		expect(listIsNumbered(null)).toBe(false);
	});
});
