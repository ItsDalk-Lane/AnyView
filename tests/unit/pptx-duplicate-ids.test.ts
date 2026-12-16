/**
 * Scribe S14. The table sample gives its title and its table the same number, as the file that was reported does. An operation told
 * only that number could change either of them: it is refused, and which objects share the number is said. Nothing is changed then —
 * not the file, and not the sample on the disk. With numbers of their own, in a copy made in memory, the same operation does what it
 * says; the other objects on the slide, and what refers to them, are as they were.
 */
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { DocxPackage } from '../../src/office/docx/package';
import { deckProblems } from '../../src/office/pptx/slides';
import {
	cropPictureIn,
	duplicateIn,
	groupIn,
	mergeCellsIn,
	pasteInto,
	removeShapesIn,
	reorderIn,
	setRotationIn,
	setTableStyleIn,
	setTextIn,
	shapesIn,
	ungroupIn,
} from '../../src/office/pptx/shapes';
import { deckChanged, numberedIds } from '../browser/pptx-samples';

const SLIDE = 'ppt/slides/slide1.xml';
const fixture = (name: string): Uint8Array => new Uint8Array(readFileSync(join(import.meta.dirname, '../fixtures/source', name)));
const sample = (): Promise<DocxPackage> => DocxPackage.open(fixture('表格.pptx'));
const messageOf = (run: () => unknown): string => {
	try {
		run();
	} catch (error) {
		return error instanceof Error ? error.message : String(error);
	}
	throw new Error('it was not refused');
};
/** The slide as the file writes it, with what matches taken out of it. */
const without = (text: string, pattern: RegExp): string => text.replace(pattern, '');

describe('objects of a slide that share a number (Scribe S14)', () => {
	it('S14.1 the sample as it is: the title and the table have one number, and nothing told that number is done to either', async () => {
		const pkg = await sample();
		const ones = shapesIn(pkg, SLIDE);
		const shared = ones.filter((one) => one.id === 2);
		expect(shared.map((one) => one.kind).sort()).toEqual(['shape', 'table']);
		const own = ones.find((one) => one.id !== 2)!;
		const before = await pkg.bytes();
		const refused = /编号同为 2/;

		// The merge the report asked for, on the table; and every other change that is told a number.
		const merge = () => mergeCellsIn(pkg, SLIDE, 2, { row: 0, column: 0 }, { row: 0, column: 1 });
		// Which ones share it is said, by name, and that nothing was changed.
		const said = messageOf(merge);
		expect(said).toMatch(refused);
		for (const one of shared) expect(said).toContain(one.name);
		expect(said).toContain('未做修改');
		expect(messageOf(() => setTableStyleIn(pkg, SLIDE, 2, 'banded'))).toMatch(refused);
		expect(messageOf(() => setTextIn(pkg, SLIDE, 2, ['改了']))).toMatch(refused);
		expect(messageOf(() => setRotationIn(pkg, SLIDE, 2, 30))).toMatch(refused);
		expect(messageOf(() => cropPictureIn(pkg, SLIDE, 2, { left: 0, top: 0, right: 0, bottom: 0 }))).toMatch(refused);
		// Of several objects at once, too: none of them would be changed, and neither would be taken away.
		expect(messageOf(() => removeShapesIn(pkg, SLIDE, [2]))).toMatch(refused);
		expect(messageOf(() => removeShapesIn(pkg, SLIDE, [2, own.id]))).toMatch(refused);
		expect(messageOf(() => duplicateIn(pkg, SLIDE, [2]))).toMatch(refused);
		expect(messageOf(() => reorderIn(pkg, SLIDE, [2], 'front'))).toMatch(refused);
		expect(messageOf(() => groupIn(pkg, SLIDE, [2, own.id]))).toMatch(refused);
		expect(messageOf(() => ungroupIn(pkg, SLIDE, 2))).toMatch(refused);
		expect(messageOf(() => pasteInto(pkg, SLIDE, SLIDE, [2]))).toMatch(refused);

		// The file is as it was: the same bytes all through.
		expect(new Uint8Array(await pkg.bytes())).toEqual(new Uint8Array(before));
		// And what was read did not renumber it either.
		expect(shapesIn(pkg, SLIDE).filter((one) => one.id === 2)).toHaveLength(2);
	});

	it('S14.2 on that slide, an object with a number of its own is changed as asked, and the two that share one are left as they were', async () => {
		const pkg = await sample();
		const ones = shapesIn(pkg, SLIDE);
		const picture = ones.find((one) => one.kind === 'picture')!;
		expect(picture.id).not.toBe(2);
		const before = await pkg.bytes();
		const text = pkg.text(SLIDE);
		const picture_ = /<p:pic>[\s\S]*?<\/p:pic>/;
		expect(text).toMatch(picture_);

		setRotationIn(pkg, SLIDE, picture.id, 45);

		const after = shapesIn(pkg, SLIDE);
		expect(after.find((one) => one.kind === 'picture')!.rotationDeg).toBe(45);
		// All that is written on the slide apart from the picture is as it was: the title, the table, and anything that refers to them.
		expect(without(pkg.text(SLIDE), picture_)).toBe(without(text, picture_));
		expect(new Uint8Array(await pkg.bytes())).not.toEqual(new Uint8Array(before));
		expect(deckProblems(pkg)).toEqual([]);
	});

	it('S14.3 in a copy with numbers of their own, made in memory, the merge is done to the table alone; the title, the picture and the rest of the slide are as they were', async () => {
		const bytes = await deckChanged(fixture('表格.pptx'), numberedIds);
		const pkg = await DocxPackage.open(bytes);
		const ones = shapesIn(pkg, SLIDE);
		expect(new Set(ones.map((one) => one.id)).size).toBe(ones.length);
		const table = ones.find((one) => one.kind === 'table')!;
		const textBefore = pkg.text(SLIDE);
		const wholeTable = /<a:tbl>[\s\S]*?<\/a:tbl>/;

		mergeCellsIn(pkg, SLIDE, table.id, { row: 0, column: 0 }, { row: 0, column: 1 });

		// The cells of the first row are merged, across the two columns.
		const slide = pkg.text(SLIDE);
		expect(slide).toMatch(/<a:tc gridSpan="2"/);
		expect(shapesIn(pkg, SLIDE).filter((one) => one.kind === 'table')).toHaveLength(1);
		// Everything else on the slide — the title, the picture, and anything that refers to objects by number — is written as it was.
		expect(without(slide, wholeTable)).toBe(without(textBefore, wholeTable));
		expect((slide.match(/spid="\d+"/g) ?? [])).toEqual((textBefore.match(/spid="\d+"/g) ?? []));
		expect(deckProblems(pkg)).toEqual([]);
		// The sample itself still has its two objects under one number: it is the copy that was numbered, not the file on the disk.
		const original = await sample();
		expect(shapesIn(original, SLIDE).filter((one) => one.id === 2).map((one) => one.kind).sort()).toEqual(['shape', 'table']);
	});

	it('S14.4 a deck whose objects have numbers of their own keeps what refers to them by number: an animation still names the object it did', async () => {
		const pkg = await DocxPackage.open(fixture('动画.pptx'));
		expect(deckProblems(pkg)).toEqual([]);
		const part = 'ppt/slides/slide1.xml';
		const before = pkg.text(part);
		const targets = (text: string): string[] => text.match(/<p:spTgt[^>]*>/g) ?? [];
		expect(targets(before).length).toBeGreaterThan(0);
		const named = Number(targets(before)[0]!.match(/spid="(\d+)"/)![1]);
		const object = shapesIn(pkg, part).find((one) => one.id === named)!;
		const timing = (text: string): string => text.slice(text.indexOf('<p:timing>'), text.indexOf('</p:timing>'));

		setTextIn(pkg, part, object.id, [`${object.text.split('\n')[0]}（改）`]);

		const after = pkg.text(part);
		// The animation, with all it names by number, is written as it was; only the object's own text is other.
		expect(timing(after)).toBe(timing(before));
		expect(targets(after)).toEqual(targets(before));
		expect(shapesIn(pkg, part).find((one) => one.id === named)!.text).toContain('（改）');
		expect(deckProblems(pkg)).toEqual([]);
	});
});
