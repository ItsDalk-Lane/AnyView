import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { DocxPackage, serializeXml } from '../../src/office/docx/package';
import { PPT } from '../../src/office/pptx/slides';
import { deckProblems, slidesIn } from '../../src/office/pptx/slides';
import { cropPictureIn, duplicateIn, groupIn, mergeCellsIn, pasteInto, removeShapesIn, reorderIn, replacePictureIn, type ShapeRecord, setBulletIn, setFillAlphaIn, setLineSpacingIn, setRotationIn, setTableStyleIn, setTextIn, shapesIn, slideSizeIn, ungroupIn } from '../../src/office/pptx/shapes';
import { SLIDES, deckChanged, numberedIds } from '../browser/pptx-samples';

const fixture = (name: string): Uint8Array => new Uint8Array(readFileSync(join(import.meta.dirname, '../fixtures/source', name)));
const SLIDE = SLIDES[0];
const CHART_SLIDE = SLIDES[2];
const flat = (pkg: DocxPackage, part: string): string => pkg.text(part).replace(/>\s+</g, '><');
/** Every part as it stands, by name; an XML part as what it says, a binary part by its bytes. Taken once nothing more is written. */
const standing = (pkg: DocxPackage): Map<string, string> =>
	new Map(
		[...pkg.parts.keys()].sort().map((one) => {
			const doc = /\.(xml|rels)$/.test(one) ? pkg.xml(one) : null;
			return [one, doc ? serializeXml(doc) : Array.from(pkg.bytesOf(one) ?? []).join(',')];
		}),
	);
/** The objects of a slide with their boxes, rounded, as the tests compare them. */
const boxes = (pkg: DocxPackage, part: string = SLIDE): Array<[string, number, number, number, number, number]> =>
	shapesIn(pkg, part).map((one) => [one.kind, one.x, one.y, one.width, one.height, Math.round(one.rotationDeg * 1000) / 1000]);
const names = (pkg: DocxPackage, part: string = SLIDE): string[] => shapesIn(pkg, part).map((one) => one.name);

describe('the objects of a slide read and changed in the file itself (chapter 10, P02)', () => {
	it('P02 the objects of a slide are read from its tree in their order, with the box and the turn of each', async () => {
		const pkg = await DocxPackage.open(fixture('演示.pptx'));
		expect(boxes(pkg)).toEqual([
			['shape', 457200, 365760, 3657600, 731520, 0],
			['shape', 548640, 1828800, 2011680, 1097280, 0],
			['picture', 3657600, 1645920, 1097280, 1097280, 0],
		]);
		expect(shapesIn(pkg, SLIDE).map((one) => one.text)).toEqual(['甲', '', '']);
	});

	it('P02 an object is turned by a turn of its own: the turn is written in the units the file counts it in, and a turn of none is not written', async () => {
		const pkg = await DocxPackage.open(fixture('演示.pptx'));
		setRotationIn(pkg, SLIDE, 4, 30);
		expect(boxes(pkg)[2]![5]).toBe(30);
		expect(flat(pkg, SLIDE)).toMatch(/<a:xfrm[^>]*rot="1800000"/);
		setRotationIn(pkg, SLIDE, 4, 0);
		expect(boxes(pkg)[2]![5]).toBe(0);
		expect(flat(pkg, SLIDE)).not.toContain('rot=');
		expect(() => setRotationIn(pkg, SLIDE, 99, 10)).toThrow('没有编号为 99 的对象');
	});

	it('P02 two objects are put in a group that takes the room they take, and each stands in it as it stood, the group where the first of them stood; taken apart again, each is where it was', async () => {
		const pkg = await DocxPackage.open(fixture('演示.pptx'));
		const group = groupIn(pkg, SLIDE, [2, 4]);
		expect(boxes(pkg)).toEqual([
			['group', 457200, 365760, 4297680, 2377440, 0],
			['shape', 548640, 1828800, 2011680, 1097280, 0],
		]);
		expect(flat(pkg, SLIDE)).toMatch(/<p:grpSpPr><a:xfrm><a:off x="457200" y="365760"\/><a:ext cx="4297680" cy="2377440"\/><a:chOff x="457200" y="365760"\/><a:chExt cx="4297680" cy="2377440"\/><\/a:xfrm><\/p:grpSpPr>/);
		// What is in the group reads as the group alone at the top, with the text of both.
		expect(shapesIn(pkg, SLIDE)[0]).toMatchObject({ id: group, kind: 'group', text: '甲' });
		expect(ungroupIn(pkg, SLIDE, group)).toEqual([2, 4]);
		// Each goes back to the top of the tree where the group stood, in the order the group held them.
		expect(boxes(pkg)).toEqual([
			['shape', 457200, 365760, 3657600, 731520, 0],
			['picture', 3657600, 1645920, 1097280, 1097280, 0],
			['shape', 548640, 1828800, 2011680, 1097280, 0],
		]);
		expect(() => groupIn(pkg, SLIDE, [2])).toThrow('至少选择两个');
	});

	it('P02 a group turned, scaled and flipped, then taken apart: each object stands where it stood in the group, with the group\'s turn added to its own and the group\'s flips to its own', async () => {
		const pkg = await DocxPackage.open(fixture('演示.pptx'));
		const group = groupIn(pkg, SLIDE, [2, 4]);
		setRotationIn(pkg, SLIDE, group, 90);
		// Where the picture's centre is once the group is turned a quarter clockwise about its own centre.
		const middle = { x: 457200 + 4297680 / 2, y: 365760 + 2377440 / 2 };
		const spot = { x: 3657600 + 1097280 / 2, y: 1645920 + 1097280 / 2 };
		const turned = { x: middle.x - (spot.y - middle.y), y: middle.y + (spot.x - middle.x) };
		const ids = ungroupIn(pkg, SLIDE, group);
		const after = shapesIn(pkg, SLIDE).find((one) => one.id === ids[1])!;
		expect([Math.round(after.x + after.width / 2), Math.round(after.y + after.height / 2), after.rotationDeg]).toEqual([Math.round(turned.x), Math.round(turned.y), 90]);
		expect(deckProblems(pkg)).toEqual([]);
		// Scaled and flipped: the group made twice as wide from its corner, and turned over left to right.
		const wide = await DocxPackage.open(fixture('演示.pptx'));
		const second = groupIn(wide, SLIDE, [2, 4]);
		const tree = wide.xml(SLIDE)!;
		const xfrm = tree.getElementsByTagNameNS(PPT.p, 'grpSp')[0]!.getElementsByTagNameNS(PPT.a, 'xfrm')[0]!;
		xfrm.getElementsByTagNameNS(PPT.a, 'ext')[0]!.setAttribute('cx', '8595360');
		xfrm.setAttribute('flipH', '1');
		const taken = ungroupIn(wide, SLIDE, second);
		const [text, picture] = taken.map((id) => shapesIn(wide, SLIDE).find((one) => one.id === id)) as [ShapeRecord, ShapeRecord];
		// Twice as wide and as high as before, turned over; what stood on the left within the group stands on the right, about the group's centre.
		const centre = 457200 + 8595360 / 2;
		const mirrored = (x: number): number => 2 * centre - (457200 + (x - 457200) * 2);
		expect([Math.round(text.width), Math.round(text.height), Math.round(picture.width), Math.round(picture.height)]).toEqual([7315200, 731520, 2194560, 1097280]);
		expect([Math.round(text.x + text.width / 2), Math.round(picture.x + picture.width / 2)]).toEqual([mirrored(2286000), mirrored(4206240)].map(Math.round));
		expect([text.y, picture.y, text.flipH, picture.flipH]).toEqual([365760, 1645920, true, true]);
		expect(deckProblems(wide)).toEqual([]);
	});

	it('P02 objects are copied: a step down and to the right, ids of their own, names that say they are copies, right after what they copy; a picture shares its picture part', async () => {
		const source = await DocxPackage.open(fixture('演示.pptx'));
		const pkg = await DocxPackage.open(fixture('演示.pptx'));
		const before = standing(source);
		const made = duplicateIn(pkg, SLIDE, [2, 4]);
		expect(made).toEqual([5, 6]);
		expect(boxes(pkg).slice(0, 2)).toEqual([
			['shape', 457200, 365760, 3657600, 731520, 0],
			['shape', 457200 + 256000, 365760 + 256000, 3657600, 731520, 0],
		]);
		expect(shapesIn(pkg, SLIDE).map((one) => one.name)).toEqual(['Text 0', 'Text 0 副本', 'Shape 1', 'Image 0', 'Image 0 副本']);
		// The copy of the picture shows the same picture part, by the same relationship.
		expect(flat(pkg, SLIDE).match(/r:embed="rId1"/g)?.length).toBe(2);
		expect(pkg.has('ppt/media/image-1-1.png')).toBe(true);
		for (const [name, bytes] of before) if (name !== SLIDE) expect(standing(pkg).get(name), name).toBe(bytes);
		expect(deckProblems(pkg)).toEqual([]);
	});

	it('P02 the paragraphs of a text get a bullet and the spacing of their lines, as PowerPoint writes them', async () => {
		const pkg = await DocxPackage.open(fixture('演示.pptx'));
		setBulletIn(pkg, SLIDE, 2, 'dot');
		expect(flat(pkg, SLIDE)).toMatch(/<a:pPr indent="-342900" marL="342900"><a:buChar char="•"\/><\/a:pPr>/);
		setBulletIn(pkg, SLIDE, 2, 'number');
		expect(flat(pkg, SLIDE)).toMatch(/<a:pPr indent="-342900" marL="342900"><a:buAutoNum type="arabicPeriod"\/><\/a:pPr>/);
		expect(flat(pkg, SLIDE)).not.toContain('buChar');
		setBulletIn(pkg, SLIDE, 2, 'none');
		expect(flat(pkg, SLIDE)).toMatch(/<a:pPr><a:buNone\/><\/a:pPr>/);
		setLineSpacingIn(pkg, SLIDE, 2, 150);
		expect(flat(pkg, SLIDE)).toMatch(/<a:pPr><a:lnSpc><a:spcPct val="150000"\/><\/a:lnSpc><a:buNone\/><\/a:pPr>/);
		setLineSpacingIn(pkg, SLIDE, 2, null);
		expect(flat(pkg, SLIDE)).not.toContain('lnSpc');
		// The other text of the slide is left as it was.
		expect(flat(pkg, SLIDE)).toMatch(/<a:t>甲<\/a:t>/);
	});

	it('P02 a fill is made see-through, and solid again; a picture is cropped, and replaced by another that gets a part of its own', async () => {
		const pkg = await DocxPackage.open(fixture('演示.pptx'));
		// The title has no fill; the shape under it has one, that can be made see-through.
		setFillAlphaIn(pkg, SLIDE, 3, 40);
		expect(flat(pkg, SLIDE)).toMatch(/<a:srgbClr val="4472C4"><a:alpha val="40000"\/><\/a:srgbClr>/);
		setFillAlphaIn(pkg, SLIDE, 3, null);
		expect(flat(pkg, SLIDE)).not.toContain('<a:alpha');
		expect(() => setFillAlphaIn(pkg, SLIDE, 2, 40)).toThrow('没有可以设透明度');
		cropPictureIn(pkg, SLIDE, 4, { left: 10, top: 0, right: 5, bottom: 20 });
		expect(flat(pkg, SLIDE)).toMatch(/<a:blip r:embed="rId1"\/><a:srcRect l="10000" r="5000" b="20000"\/><a:stretch>/);
		expect(boxes(pkg)[2]!.slice(1, 5)).toEqual([3657600, 1645920, 1097280, 1097280]);
		replacePictureIn(pkg, SLIDE, 4, new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10, 1]), 'image/png');
		expect(flat(pkg, SLIDE)).toMatch(/<a:blip r:embed="rId4"\/><a:stretch>/);
		expect([...pkg.parts.keys()].filter((one) => one.startsWith('ppt/media/'))).toEqual(['ppt/media/image-1-1.png', 'ppt/media/image1.png']);
		expect(pkg.relationshipsOfType(SLIDE, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image').map((one) => one.target)).toEqual(['../media/image-1-1.png', '../media/image1.png']);
		expect(deckProblems(pkg)).toEqual([]);
	});

	it('P02 cells of a table are merged — what each held goes on in the cell that remains — and a table is given a style PowerPoint knows', async () => {
		const base = await deckChanged(fixture('表格.pptx'), numberedIds);
		const pkg = await DocxPackage.open(base);
		const table = shapesIn(pkg, SLIDE).find((one) => one.kind === 'table')!;
		expect([table.id, table.text]).toEqual([3, '地区\n产品\n金额\n华东\n笔\n20\n华北\n本\n35']);
		// The heading row into one cell, and the two cells under it in the first column into one.
		mergeCellsIn(pkg, SLIDE, table.id, { row: 0, column: 0 }, { row: 0, column: 2 });
		mergeCellsIn(pkg, SLIDE, table.id, { row: 1, column: 0 }, { row: 2, column: 0 });
		const cellText = (row: number): string[] => {
			const tree = pkg.xml(SLIDE)!;
			const rows = tree.getElementsByTagNameNS(PPT.a, 'tr');
			return Array.from(rows[row]!.getElementsByTagNameNS(PPT.a, 'tc')).map((one) => Array.from(one.getElementsByTagNameNS(PPT.a, 't')).map((each) => each.textContent).join('|'));
		};
		expect([cellText(0), cellText(1), cellText(2)]).toEqual([['地区|产品|金额'], ['华东|华北', '笔', '20'], ['', '本', '35']]);
		// What the cell that remains spans is said of the cell itself; under it an empty cell stays to mark where the merge reaches.
		expect(flat(pkg, SLIDE)).toMatch(/<a:tc gridSpan="3">/);
		expect(flat(pkg, SLIDE)).toMatch(/<a:tc gridSpan="1" rowSpan="2">/);
		expect(flat(pkg, SLIDE)).toMatch(/<a:tc gridSpan="1" vMerge="1"><a:txBody><a:bodyPr\/><a:lstStyle\/><a:p\/><\/a:txBody>/);
		expect(flat(pkg, SLIDE).match(/<a:tc[ >]/g)?.length).toBe(7);
		expect(() => mergeCellsIn(pkg, SLIDE, table.id, { row: 0, column: 0 }, { row: 5, column: 1 })).toThrow('没有这么多行');
		setTableStyleIn(pkg, SLIDE, table.id, 'banded');
		expect(flat(pkg, SLIDE)).toMatch(/<a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>\{5C22544A-7EE6-4342-B048-85BDC9FD1C3A\}<\/a:tableStyleId><\/a:tblPr>/);
		setTableStyleIn(pkg, SLIDE, table.id, 'none');
		expect(flat(pkg, SLIDE)).toMatch(/<a:tblPr\/>/);
		expect(slidesIn(pkg).map((one) => one.title)).toEqual(['销售表']);
		expect(deckProblems(pkg)).toEqual([]);
	});

	it('P02 objects are taken away: a picture only they led to goes with its part, a chart with its part and the workbook it embeds; what the slide keeps stays', async () => {
		const pkg = await DocxPackage.open(fixture('演示.pptx'));
		expect(removeShapesIn(pkg, SLIDE, [4])).toEqual([4]);
		expect(shapesIn(pkg, SLIDE).map((one) => one.id)).toEqual([2, 3]);
		// The picture's part is gone, with the relationship that led to it; the notes and the layout stay.
		expect([...pkg.parts.keys()].filter((one) => one.startsWith('ppt/media/'))).toEqual([]);
		expect(pkg.relationshipsOfType(SLIDE, '').map((one) => one.target).sort()).toEqual(['../notesSlides/notesSlide1.xml', '../slideLayouts/slideLayout1.xml']);
		expect(pkg.has('ppt/notesSlides/notesSlide1.xml')).toBe(true);
		expect(deckProblems(pkg)).toEqual([]);
		expect(() => removeShapesIn(pkg, SLIDE, [4])).toThrow('要删除的对象不在幻灯片上');
		// The chart on 丙, copied and then taken away twice over: the part each had goes, and the workbook with the last of them.
		const charts = await DocxPackage.open(fixture('演示.pptx'));
		const chart = shapesIn(charts, CHART_SLIDE).find((one) => one.kind === 'chart')!;
		const copies = duplicateIn(charts, CHART_SLIDE, [chart.id]);
		const parts = (folder: string): string[] => [...charts.parts.keys()].filter((one) => one.startsWith(folder)).sort();
		expect([copies.length, parts('ppt/charts/chart')]).toEqual([1, ['ppt/charts/chart1.xml', 'ppt/charts/chart2.xml']]);
		expect(parts('ppt/embeddings/').length).toBeGreaterThan(0);
		removeShapesIn(charts, CHART_SLIDE, [chart.id]);
		expect([parts('ppt/charts/chart'), parts('ppt/embeddings/').length > 0]).toEqual([['ppt/charts/chart2.xml'], true]);
		removeShapesIn(charts, CHART_SLIDE, copies);
		expect([parts('ppt/charts/chart'), parts('ppt/embeddings/')]).toEqual([[], []]);
		expect(deckProblems(charts)).toEqual([]);
	});

	it('P02 objects change places in the order of the slide: over all, under all, or one place up or down past those not chosen, keeping their own order', async () => {
		const pkg = await DocxPackage.open(fixture('演示.pptx'));
		reorderIn(pkg, SLIDE, [2], 'front');
		expect(names(pkg)).toEqual(['Shape 1', 'Image 0', 'Text 0']);
		reorderIn(pkg, SLIDE, [2], 'back');
		expect(names(pkg)).toEqual(['Text 0', 'Shape 1', 'Image 0']);
		reorderIn(pkg, SLIDE, [2, 4], 'back');
		expect(names(pkg)).toEqual(['Text 0', 'Image 0', 'Shape 1']);
		reorderIn(pkg, SLIDE, [2, 4], 'forward');
		expect(names(pkg)).toEqual(['Shape 1', 'Text 0', 'Image 0']);
		reorderIn(pkg, SLIDE, [2, 4], 'backward');
		expect(names(pkg)).toEqual(['Text 0', 'Image 0', 'Shape 1']);
		expect(() => reorderIn(pkg, SLIDE, [99], 'front')).toThrow('要改变层级的对象不在幻灯片上');
		expect(deckProblems(pkg)).toEqual([]);
	});

	it('P02 objects are pasted onto another slide: a picture there leads to the same picture part by a relationship of that slide, and a chart gets a chart part of its own', async () => {
		const pkg = await DocxPackage.open(fixture('演示.pptx'));
		const image = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
		const made = pasteInto(pkg, SLIDE, SLIDES[1], [2, 4]);
		expect(made).toEqual([4, 5]);
		expect(names(pkg, SLIDES[1])).toEqual(['Text 0', 'Text 1', 'Text 0 副本', 'Image 0 副本']);
		const leading = pkg.relationshipsOfType(SLIDES[1], image);
		expect(leading.map((one) => one.target)).toEqual(['../media/image-1-1.png']);
		expect(flat(pkg, SLIDES[1])).toContain(`<a:blip r:embed="${leading[0]!.id}"/>`);
		// A second picture pasted there leads to the part by the relationship made for the first.
		pasteInto(pkg, SLIDE, SLIDES[1], [4]);
		expect([pkg.relationshipsOfType(SLIDES[1], image).length, flat(pkg, SLIDES[1]).match(/<a:blip r:embed="/g)?.length]).toEqual([1, 2]);
		expect([...pkg.parts.keys()].filter((one) => one.startsWith('ppt/media/'))).toEqual(['ppt/media/image-1-1.png']);
		const chart = shapesIn(pkg, CHART_SLIDE).find((one) => one.kind === 'chart')!;
		pasteInto(pkg, CHART_SLIDE, SLIDES[1], [chart.id]);
		const chartParts = [...pkg.parts.keys()].filter((one) => one.startsWith('ppt/charts/chart')).sort();
		expect(chartParts).toEqual(['ppt/charts/chart1.xml', 'ppt/charts/chart2.xml']);
		// The copy's chart leads to the workbook the first embeds, by the same path from the charts' folder.
		const own = pkg.relationshipsOfType('ppt/charts/chart1.xml', '')[0];
		expect(pkg.relationshipsOfType('ppt/charts/chart2.xml', '')).toEqual(own ? [own] : []);
		expect(deckProblems(pkg)).toEqual([]);
	});

	it('P02 what an object says is written over in paragraphs that keep the size and the colour of the first run; a picture has nowhere to write', async () => {
		const pkg = await DocxPackage.open(fixture('演示.pptx'));
		setTextIn(pkg, SLIDE, 2, ['标题一', '第二段：中文', '']);
		expect(shapesIn(pkg, SLIDE)[0]!.text).toBe('标题一\n第二段：中文\n');
		expect(flat(pkg, SLIDE)).toMatch(/<a:p><a:pPr indent="0" marL="0"><a:buNone\/><\/a:pPr><a:r><a:rPr lang="en-US" sz="3200" dirty="0"><a:solidFill><a:srgbClr val="000000"\/><\/a:solidFill><\/a:rPr><a:t>标题一<\/a:t><\/a:r><a:endParaRPr lang="en-US" sz="3200" dirty="0"\/><\/a:p>/);
		expect(flat(pkg, SLIDE)).toMatch(/<a:t>第二段：中文<\/a:t>/);
		expect(flat(pkg, SLIDE)).toMatch(/<a:p><a:pPr indent="0" marL="0"><a:buNone\/><\/a:pPr><a:endParaRPr lang="en-US" sz="3200" dirty="0"\/><\/a:p><\/p:txBody>/);
		expect(flat(pkg, SLIDE)).not.toContain('<a:t>甲</a:t>');
		expect(() => setTextIn(pkg, SLIDE, 4, ['x'])).toThrow('没有可以写文字的地方');
		expect(deckProblems(pkg)).toEqual([]);
	});

	it('P02 the size of the slides is read from the presentation part, in the units the file counts in', async () => {
		const pkg = await DocxPackage.open(fixture('演示.pptx'));
		expect(slideSizeIn(pkg)).toEqual({ width: 12192000, height: 6858000 });
	});
});
