import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { DocxPackage, NS, childIn, childrenIn, elementsIn, parseXml } from '../../src/office/docx/package';
import { addMasterPictureIn, copyMasterIn, inheritanceIn, layoutChangeIn, mastersIn, resetSlideIn, setHolderBoxIn, setLayoutIn, setMasterBackgroundIn, setMasterTextIn, setThemeFontsIn, themeIn } from '../../src/office/pptx/masters';
import { deckProblems, relationsReading, slidesIn } from '../../src/office/pptx/slides';

const fixture = (): Uint8Array => new Uint8Array(readFileSync(join(import.meta.dirname, '../fixtures/source/母版.pptx')));
const MASTER = 'ppt/slideMasters/slideMaster1.xml';
const FIRST = 'ppt/slideLayouts/slideLayout1.xml';
const SECOND = 'ppt/slideLayouts/slideLayout2.xml';
const THEME = 'ppt/theme/theme1.xml';
const SLIDES = ['ppt/slides/slide1.xml', 'ppt/slides/slide2.xml', 'ppt/slides/slide3.xml'] as const;
/** Where the master puts its title and its body, in EMU. */
const TITLE_BOX = { x: 838200, y: 365125, width: 10515600, height: 1325563 };
const BODY_BOX = { x: 838200, y: 1825625, width: 10515600, height: 4608013 };
const P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const RELATIONSHIP = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const LAYOUT = `${RELATIONSHIP}/slideLayout`;
const IMAGE = `${RELATIONSHIP}/image`;
const open = async (): Promise<DocxPackage> => DocxPackage.open(fixture());
/** The bytes of every part but the ones named: to show that nothing else was written. */
const others = (pkg: DocxPackage, apart: string[]): Record<string, Uint8Array> => Object.fromEntries([...pkg.parts.entries()].filter(([name]) => !apart.includes(name)).map(([name, bytes]) => [name, new Uint8Array(bytes)]));
const flat = (pkg: DocxPackage, part: string): string => pkg.text(part).replace(/>\s+</g, '><');
/** Gives the first run of a page's placeholder a colour and a size of the page's own, as the editor writes them. */
function colourFirstRun(pkg: DocxPackage, part: string, id: number, colour: string, size: number): void {
	const doc = pkg.xml(part)!;
	const tree = childIn(childIn(doc.documentElement, P, 'cSld'), P, 'spTree')!;
	const shape = childrenIn(tree, P, 'sp').find((one) => childIn(childIn(one, P, 'nvSpPr'), P, 'cNvPr')!.getAttribute('id') === String(id))!;
	const run = childIn(childrenIn(childIn(shape, P, 'txBody'), NS.a, 'p')[0]!, NS.a, 'r')!;
	const props = childIn(run, NS.a, 'rPr')!;
	props.setAttribute('sz', String(size));
	const fill = doc.createElementNS(NS.a, 'a:solidFill');
	const rgb = doc.createElementNS(NS.a, 'a:srgbClr');
	rgb.setAttribute('val', colour);
	fill.appendChild(rgb);
	props.appendChild(fill);
	pkg.setXml(part, doc);
}

/** Gives the first object of a page a transform of its own. */
function placeFirst(pkg: DocxPackage, part: string, box: { x: number; y: number; width: number; height: number }, rotationUnits = 0): void {
	const doc = pkg.xml(part)!;
	const tree = childIn(childIn(doc.documentElement, P, 'cSld'), P, 'spTree')!;
	const props = childIn(childrenIn(tree, P, 'sp')[0]!, P, 'spPr')!;
	const xfrm = doc.createElementNS(NS.a, 'a:xfrm');
	if (rotationUnits) xfrm.setAttribute('rot', String(rotationUnits));
	const off = doc.createElementNS(NS.a, 'a:off');
	off.setAttribute('x', String(box.x));
	off.setAttribute('y', String(box.y));
	const ext = doc.createElementNS(NS.a, 'a:ext');
	ext.setAttribute('cx', String(box.width));
	ext.setAttribute('cy', String(box.height));
	xfrm.appendChild(off);
	xfrm.appendChild(ext);
	props.insertBefore(xfrm, props.firstChild);
	pkg.setXml(part, doc);
}

describe('masters, layouts and themes: the chain from a slide up, what is inherited and what a page sets itself (P03)', () => {
	it('P03 the masters are listed with their layouts, the slides each layout serves and the theme, and every placeholder of a master or a layout is named by its type and its index', async () => {
		const pkg = await open();
		const masters = mastersIn(pkg);
		expect(masters).toEqual([
			{
				part: MASTER, id: '2147483648', name: null, theme: THEME, background: 'FFFFFF',
				slides: SLIDES,
				holders: [
					{ id: 2, name: 'Title Placeholder 1', placeholder: { type: 'title', index: null }, box: TITLE_BOX },
					{ id: 3, name: 'Content Placeholder 2', placeholder: { type: 'obj', index: 1 }, box: BODY_BOX },
				],
				layouts: [
					{ part: FIRST, id: '2147483649', name: '标题和内容', type: null, master: MASTER, slides: SLIDES, holders: [
						{ id: 2, name: 'Title', placeholder: { type: 'title', index: null }, box: TITLE_BOX },
						{ id: 3, name: 'Content', placeholder: { type: 'obj', index: 1 }, box: BODY_BOX },
					] },
					{ part: SECOND, id: '2147483650', name: '仅标题', type: null, master: MASTER, slides: [], holders: [
						{ id: 2, name: 'Title', placeholder: { type: 'title', index: null }, box: TITLE_BOX },
					] },
				],
			},
		]);
		expect(deckProblems(pkg)).toEqual([]);
	});

	it('P03 the theme of a master is read: its colours and the fonts it gives titles and bodies', async () => {
		const pkg = await open();
		const theme = themeIn(pkg, MASTER)!;
		expect([theme.part, theme.name, theme.majorLatin, theme.minorLatin]).toEqual([THEME, 'Office Theme', 'Calibri Light', 'Calibri']);
		expect([theme.colours.dk1, theme.colours.lt1, theme.colours.accent1, theme.colours.hlink]).toEqual(['000000', 'FFFFFF', '4472C4', '0563C1']);
		expect(themeIn(pkg, FIRST)).toBeNull();
	});

	it('P03 what a page inherits and what it sets itself are told apart: the place of a placeholder comes from its layout, the size, colour and font of its text from the master and the theme, until the page writes its own', async () => {
		const pkg = await open();
		let told = inheritanceIn(pkg, SLIDES[1]);
		expect(told.map((one) => [one.id, one.name, one.placeholder, one.box, one.boxFrom, one.own, one.inherited])).toEqual([
			[2, 'Title 1', { type: 'title', index: null }, TITLE_BOX, 'layout', null, { size: 4400, colour: '000000', font: 'Calibri Light', sizeFrom: 'master', colourFrom: 'theme', fontFrom: 'theme' }],
			[3, 'Content 2', { type: 'obj', index: 1 }, BODY_BOX, 'layout', null, { size: 3200, colour: '000000', font: 'Calibri', sizeFrom: 'master', colourFrom: 'theme', fontFrom: 'theme' }],
		]);
		// The page writes a colour and a size of its own on its title, and a place of its own.
		colourFirstRun(pkg, SLIDES[1], 2, 'FF0000', 5200);
		placeFirst(pkg, SLIDES[1], { x: 1000000, y: 2000000, width: 3000000, height: 1000000 });
		told = inheritanceIn(pkg, SLIDES[1]);
		expect(told[0]!.own).toEqual({ size: 5200, colour: 'FF0000', font: null });
		expect([told[0]!.box, told[0]!.boxFrom]).toEqual([{ x: 1000000, y: 2000000, width: 3000000, height: 1000000 }, 'page']);
		// What is inherited is unchanged by what the page set.
		expect(told[0]!.inherited).toEqual({ size: 4400, colour: '000000', font: 'Calibri Light', sizeFrom: 'master', colourFrom: 'theme', fontFrom: 'theme' });
		// A slide with no placeholder of its own tells of nothing.
		expect(inheritanceIn(pkg, 'ppt/notesSlides/notesSlide1.xml')).toEqual([]);
	});

	it('P03 the title style of the master is recoloured and resized where the master keeps it, and what the pages inherit follows; nothing else is written', async () => {
		const pkg = await open();
		const before = others(pkg, [MASTER]);
		setMasterTextIn(pkg, MASTER, 'title', { colour: '0000FF', size: 5400 });
		const text = flat(pkg, MASTER);
		expect(text).toContain('<p:titleStyle><a:lvl1pPr algn="ctr" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:spcBef><a:spcPct val="0"/></a:spcBef><a:buNone/><a:defRPr sz="5400" kern="1200"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill>');
		// The body style is as it was.
		expect(text).toContain('<p:bodyStyle><a:lvl1pPr marL="342900" indent="-342900" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:spcBef><a:spcPct val="20000"/></a:spcBef><a:buFont typeface="Arial" pitchFamily="34" charset="0"/><a:buChar char="•"/><a:defRPr sz="3200" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill>');
		expect(inheritanceIn(pkg, SLIDES[1])[0]!.inherited).toMatchObject({ size: 5400, colour: '0000FF' });
		expect(inheritanceIn(pkg, SLIDES[1])[1]!.inherited).toMatchObject({ size: 3200, colour: '000000' });
		for (const [name, bytes] of Object.entries(before)) expect(pkg.bytesOf(name), name).toEqual(bytes);
		expect(deckProblems(pkg)).toEqual([]);
		// The body in the same way.
		setMasterTextIn(pkg, MASTER, 'body', { colour: '44546A' });
		expect(inheritanceIn(pkg, SLIDES[1])[1]!.inherited).toMatchObject({ colour: '44546A' });
		expect(inheritanceIn(pkg, SLIDES[1])[0]!.inherited).toMatchObject({ colour: '0000FF' });
	});

	it('P03 the background of the master is set where the master keeps it, ahead of its objects; a layout or a slide that sets none shows it', async () => {
		const pkg = await open();
		setMasterBackgroundIn(pkg, MASTER, 'FFF8DC');
		expect(flat(pkg, MASTER)).toContain('<p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFF8DC"/></a:solidFill><a:effectLst/></p:bgPr></p:bg><p:spTree>');
		expect(mastersIn(pkg)[0]!.background).toBe('FFF8DC');
		// The sample has a background already; one that has none gets it in the same place.
		const doc = pkg.xml(MASTER)!;
		const cSld = childIn(doc.documentElement, P, 'cSld')!;
		cSld.removeChild(childIn(cSld, P, 'bg')!);
		pkg.setXml(MASTER, doc);
		expect(mastersIn(pkg)[0]!.background).toBeNull();
		setMasterBackgroundIn(pkg, MASTER, '112233');
		expect(flat(pkg, MASTER)).toContain('<p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="112233"/></a:solidFill><a:effectLst/></p:bgPr></p:bg><p:spTree>');
		expect(deckProblems(pkg)).toEqual([]);
	});

	it('P03 a placeholder of the master or of a layout is moved and resized where it stands, by its type and index; the other parts are not written', async () => {
		const pkg = await open();
		setHolderBoxIn(pkg, MASTER, { type: 'obj', index: 1 }, { x: 1000000, y: 2200000, width: 9000000, height: 4000000 });
		expect(mastersIn(pkg)[0]!.holders[1]!.box).toEqual({ x: 1000000, y: 2200000, width: 9000000, height: 4000000 });
		// The layout has a placeholder of the same name, and it is not the one moved.
		expect(mastersIn(pkg)[0]!.layouts[0]!.holders[1]!.box).toEqual(BODY_BOX);
		setHolderBoxIn(pkg, FIRST, { type: 'title', index: null }, { x: 500000, y: 300000, width: 11000000, height: 1200000 });
		expect(mastersIn(pkg)[0]!.layouts[0]!.holders[0]!.box).toEqual({ x: 500000, y: 300000, width: 11000000, height: 1200000 });
		expect(mastersIn(pkg)[0]!.holders[0]!.box).toEqual(TITLE_BOX);
		// The page follows its layout.
		expect(inheritanceIn(pkg, SLIDES[1])[0]!.box).toEqual({ x: 500000, y: 300000, width: 11000000, height: 1200000 });
		expect(() => setHolderBoxIn(pkg, SECOND, { type: 'obj', index: 1 }, { x: 0, y: 0, width: 1, height: 1 })).toThrow('布局 ppt/slideLayouts/slideLayout2.xml 没有「obj 1」占位符');
		expect(() => setHolderBoxIn(pkg, SLIDES[1], { type: 'title', index: null }, { x: 0, y: 0, width: 1, height: 1 })).toThrow('不是母版或布局部件');
	});

	it('P03 a picture shared by every page is put on the master: a part of its own, a relationship of the master, and a picture at the end of the master\'s objects', async () => {
		const pkg = await open();
		const png = new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10, 1]);
		const id = addMasterPictureIn(pkg, MASTER, { bytes: png, contentType: 'image/png' }, { x: 10820400, y: 5486400, width: 914400, height: 914400 }, '页角图标');
		expect(id).toBe(4);
		expect([...pkg.parts.keys()].filter((one) => one.startsWith('ppt/media/'))).toEqual(['ppt/media/image-1-1.png', 'ppt/media/image1.png']);
		const leading = pkg.relationshipsOfType(MASTER, IMAGE);
		expect(leading.map((one) => one.target)).toEqual(['../media/image1.png']);
		const tree = childIn(childIn(pkg.xml(MASTER)!.documentElement, P, 'cSld'), P, 'spTree')!;
		const last = childrenIn(tree, P, 'pic')[0]!;
		expect(tree.childNodes.item(tree.childNodes.length - 1)).toBe(last);
		const named = childIn(childIn(last, P, 'nvPicPr'), P, 'cNvPr')!;
		expect([named.getAttribute('id'), named.getAttribute('name'), elementsIn(last, NS.a, 'blip')[0]!.getAttributeNS(NS.r, 'embed')]).toEqual(['4', '页角图标', leading[0]!.id]);
		expect(flat(pkg, MASTER)).toContain('<a:off x="10820400" y="5486400"/><a:ext cx="914400" cy="914400"/>');
		expect(deckProblems(pkg)).toEqual([]);
		// A second one takes a number and a name nothing uses.
		expect(addMasterPictureIn(pkg, MASTER, { bytes: png, contentType: 'image/png' }, { x: 0, y: 0, width: 1, height: 1 }, '页角图标')).toBe(5);
		expect([...pkg.parts.keys()].filter((one) => one.startsWith('ppt/media/'))).toEqual(['ppt/media/image-1-1.png', 'ppt/media/image1.png', 'ppt/media/image2.png']);
	});

	it('P03 the fonts of the theme are set: the ones titles and bodies take, in Latin and for East Asian text', async () => {
		const pkg = await open();
		const before = others(pkg, [THEME]);
		setThemeFontsIn(pkg, THEME, { majorEastAsian: '思源黑体', minorLatin: 'Arial' });
		expect(themeIn(pkg, MASTER)).toMatchObject({ majorLatin: 'Calibri Light', majorEastAsian: '思源黑体', minorLatin: 'Arial' });
		expect(inheritanceIn(pkg, SLIDES[1]).map((one) => one.inherited.font)).toEqual(['Calibri Light', 'Arial']);
		for (const [name, bytes] of Object.entries(before)) expect(pkg.bytesOf(name), name).toEqual(bytes);
		expect(() => setThemeFontsIn(pkg, MASTER, { minorLatin: 'Arial' })).toThrow('不是主题部件');
	});

	it('P03 what a page set itself is taken off it again, placeholder by placeholder or all at once, and its text stays', async () => {
		const pkg = await open();
		colourFirstRun(pkg, SLIDES[1], 2, 'FF0000', 5200);
		colourFirstRun(pkg, SLIDES[1], 3, '00FF00', 2800);
		// The title alone.
		expect(resetSlideIn(pkg, SLIDES[1], [2])).toEqual({ reset: [2], skipped: [] });
		let told = inheritanceIn(pkg, SLIDES[1]);
		expect([told[0]!.own, told[1]!.own]).toEqual([null, { size: 2800, colour: '00FF00', font: null }]);
		expect(told.map((one) => one.text)).toEqual(['乙', '正文']);
		expect(flat(pkg, SLIDES[1])).not.toContain('val="FF0000"');
		// An object that is no placeholder, and a placeholder the page does not have, are skipped and said so.
		expect(resetSlideIn(pkg, SLIDES[0], [3, 9])).toEqual({ reset: [], skipped: [3, 9] });
		// Everything the page set itself, with a place of its own too.
		placeFirst(pkg, SLIDES[1], { x: 1000000, y: 2000000, width: 3000000, height: 1000000 }, 5400000);
		told = inheritanceIn(pkg, SLIDES[1]);
		expect(told[0]!.boxFrom).toBe('page');
		expect(resetSlideIn(pkg, SLIDES[1])).toEqual({ reset: [2, 3], skipped: [] });
		told = inheritanceIn(pkg, SLIDES[1]);
		expect(told.map((one) => [one.own, one.boxFrom, one.text])).toEqual([[null, 'layout', '乙'], [null, 'layout', '正文']]);
		expect(flat(pkg, SLIDES[1])).not.toMatch(/sz="|srgbClr|rot=/);
		expect(deckProblems(pkg)).toEqual([]);
	});

	it('P03 a slide moved to another layout keeps what matches a placeholder there and keeps the rest as an object of its own, standing where it stood', async () => {
		const pkg = await open();
		// What would happen, told before anything is written.
		expect(layoutChangeIn(pkg, SLIDES[1], SECOND)).toEqual({
			layout: SECOND,
			matched: [{ id: 2, name: 'Title 1', from: { type: 'title', index: null }, to: { type: 'title', index: null } }],
			kept: [{ id: 3, name: 'Content 2', placeholder: { type: 'obj', index: 1 }, box: BODY_BOX, reason: '布局「仅标题」没有「obj 1」占位符' }],
		});
		const told = setLayoutIn(pkg, SLIDES[1], SECOND);
		expect(told.kept.map((one) => one.id)).toEqual([3]);
		// The slide leads to the new layout, and the new layout serves it alone now.
		expect(pkg.relationshipsOfType(SLIDES[1], LAYOUT).map((one) => one.target)).toEqual(['../slideLayouts/slideLayout2.xml']);
		const masters = mastersIn(pkg);
		expect(masters[0]!.layouts.map((one) => one.slides)).toEqual([[SLIDES[0], SLIDES[2]], [SLIDES[1]]]);
		// The title is a placeholder still; the body is an object of the page's own, standing where the layout had it, its text as it was.
		const text = flat(pkg, SLIDES[1]);
		expect(text).toContain('<p:cNvPr id="2" name="Title 1"/>');
		expect(text).toContain('<p:ph type="title"/>');
		expect(text).toContain('<p:cNvPr id="3" name="Content 2"/>');
		expect(text).not.toContain('<p:ph type="obj"');
		expect(text).toContain('<a:off x="838200" y="1825625"/><a:ext cx="10515600" cy="4608013"/>');
		expect(text).toContain('<a:t>正文</a:t>');
		expect(inheritanceIn(pkg, SLIDES[1]).map((one) => one.id)).toEqual([2]);
		expect(deckProblems(pkg)).toEqual([]);
		// What is no placeholder is not matched: moving back, the body stays an object of the page's own.
		const back = setLayoutIn(pkg, SLIDES[1], FIRST);
		expect([back.matched.map((one) => one.id), back.kept]).toEqual([[2], []]);
		expect(flat(pkg, SLIDES[1])).not.toContain('<p:ph type="obj"');
		// A part that is no layout is refused.
		expect(() => setLayoutIn(pkg, SLIDES[1], MASTER)).toThrow('不是幻灯片布局部件');
		expect(() => setLayoutIn(pkg, SLIDES[1], 'ppt/slideLayouts/slideLayout9.xml')).toThrow('包里没有布局部件');
		expect(() => layoutChangeIn(pkg, SLIDES[1], 'ppt/presentation.xml')).toThrow('不是幻灯片布局部件');
	});

	it('P03 a master is copied for the pages that are to have a style of their own: with the layouts they use, registered in the presentation, and the other master left as it was', async () => {
		const pkg = await open();
		const masterBefore = pkg.text(MASTER);
		const firstBefore = pkg.text(FIRST);
		const made = copyMasterIn(pkg, MASTER, [FIRST], [SLIDES[1]]);
		expect(made).toEqual({ master: 'ppt/slideMasters/slideMaster2.xml', layouts: [[FIRST, 'ppt/slideLayouts/slideLayout3.xml']], id: '2147483651' });
		const copy = made.master;
		const layoutCopy = made.layouts[0]![1];
		// The copy holds what the master held, and says it is a copy.
		expect(pkg.text(copy)).toContain('<a:defRPr sz="4400" kern="1200">');
		expect(pkg.text(copy)).toContain('<a:t>单击编辑母版标题样式</a:t>');
		// It lists the one layout copied for it, by a number nothing else has, and leads to that layout — by the relationship it had — and to the theme the first master leads to.
		expect(flat(pkg, copy)).toContain('<p:sldLayoutIdLst><p:sldLayoutId id="2147483652" r:id="rId1"/></p:sldLayoutIdLst>');
		const relationList = (part: string): Array<[string, string]> => relationsReading(pkg, part).map((one) => [one.type.split('/').pop() ?? '', one.target]);
		expect(relationList(copy)).toEqual([['slideLayout', '../slideLayouts/slideLayout3.xml'], ['theme', '../theme/theme1.xml']]);
		expect(relationList(layoutCopy)).toEqual([['slideMaster', '../slideMasters/slideMaster2.xml']]);
		// The presentation lists the new master after the first, and every number in its lists is the only one of its value.
		const presentation = pkg.xml('ppt/presentation.xml')!;
		const masters = childrenIn(childIn(presentation.documentElement, P, 'sldMasterIdLst'), P, 'sldMasterId');
		expect(masters.map((one) => [one.getAttribute('id'), one.getAttributeNS(NS.r, 'id') || one.getAttribute('r:id')])).toEqual([['2147483648', 'rId1'], ['2147483651', 'rId10']]);
		// Read on a copy, so that the master itself is left as the file holds it.
		const numbers = [...masters, ...elementsIn(parseXml(pkg.text(copy), copy), P, 'sldLayoutId'), ...elementsIn(parseXml(pkg.text(MASTER), MASTER), P, 'sldLayoutId')].map((one) => one.getAttribute('id'));
		expect(new Set(numbers).size).toBe(5);
		// The page chosen leads to the copied layout; the other pages still lead to the first layout.
		expect(pkg.relationshipsOfType(SLIDES[1], LAYOUT).map((one) => one.target)).toEqual(['../slideLayouts/slideLayout3.xml']);
		expect(pkg.relationshipsOfType(SLIDES[0], LAYOUT).map((one) => one.target)).toEqual(['../slideLayouts/slideLayout1.xml']);
		// The first master and its layout are as they were, to the byte.
		expect([pkg.text(MASTER), pkg.text(FIRST)]).toEqual([masterBefore, firstBefore]);
		expect(deckProblems(pkg)).toEqual([]);
		// The chain says what serves what now.
		const told = mastersIn(pkg);
		expect(told.map((one) => [one.part, one.slides, one.layouts.map((each) => each.part)])).toEqual([[MASTER, [SLIDES[0], SLIDES[2]], [FIRST, SECOND]], [copy, [SLIDES[1]], [layoutCopy]]]);
		expect(slidesIn(pkg).map((one) => one.layout)).toEqual([FIRST, layoutCopy, FIRST]);
		// A style set on the copy reaches its page alone.
		setMasterTextIn(pkg, copy, 'title', { colour: '00AA00' });
		expect([inheritanceIn(pkg, SLIDES[1])[0]!.inherited.colour, inheritanceIn(pkg, SLIDES[0])[0]!.inherited.colour]).toEqual(['00AA00', '000000']);
		expect(() => copyMasterIn(pkg, MASTER, [SECOND], [SLIDES[0]])).toThrow('幻灯片 ppt/slides/slide1.xml 不用布局 ppt/slideLayouts/slideLayout2.xml');
	});

	it('P03 a file whose master list, layouts or themes do not stand together is said to be wrong', async () => {
		const pkg = await open();
		expect(() => copyMasterIn(pkg, THEME, [FIRST], [SLIDES[1]])).toThrow('不是母版部件');
		// The presentation's list names a master that is not there.
		const doc = pkg.xml('ppt/presentation.xml')!;
		const list = childIn(doc.documentElement, P, 'sldMasterIdLst')!;
		const gone = doc.createElementNS(P, 'p:sldMasterId');
		gone.setAttribute('id', '2147483653');
		gone.setAttributeNS(NS.r, 'r:id', 'rId99');
		list.appendChild(gone);
		pkg.setXml('ppt/presentation.xml', doc);
		expect(deckProblems(pkg)).toEqual(['母版列表里的关系 rId99 没有对应的母版']);
	});
});
