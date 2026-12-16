/**
 * A workbook in the plugin's editor, by the first three points of chapter 09's X01: opening it changes nothing in it; cells are selected,
 * edited, copied and moved to; and the sheets, their rows, columns, sizes, merges and frozen panes are changed by the plugin's controls.
 */
import { deflateSync } from 'node:zlib';
import type { Locator, Page } from '@playwright/test';
import type { Element as XmlElement } from '@xmldom/xmldom';
import { DocxPackage, parseXml } from '../../src/office/docx/package';
import type { Calculation } from '../../src/office/xlsx/workbook';
import { anchorBetween, insertChart, seriesFrom } from '../../src/office/xlsx/charts';
import { insertPivot, writePivot } from '../../src/office/xlsx/pivot';
import { changedBy, legacyHash, lockStructure, protectLocked, withArrays, withExtension, withLink, type Change } from './xlsx-samples';
import { BookPage, at, expect, fixtureBytes, partsOf, range, sameBytes, test, textOf, toBytes } from './xlsx-harness';

test.describe.configure({ timeout: 120_000 });

const DETAIL = '明细';
const SUMMARY = '汇总';
const HIDDEN = '隐藏';
const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

const dialog = (page: Page): Locator => page.locator('.anyview-dialog');

/** The sample with a change made in its parts. */
async function changed(change: (pkg: DocxPackage, text: (part: string) => string) => void): Promise<Uint8Array> {
	const pkg = await DocxPackage.open(new Uint8Array(fixtureBytes('销量.xlsx')));
	change(pkg, (part) => pkg.text(part));
	return new Uint8Array(await pkg.bytes());
}

/** The sample whose summary sheet is protected from changes. */
const protectedSample = (): Promise<Uint8Array> =>
	changed((pkg, text) => pkg.setText('xl/worksheets/sheet2.xml', text('xl/worksheets/sheet2.xml').replace('<sheetFormatPr', '<sheetProtection sheet="1" objects="1" scenarios="1"/><sheetFormatPr')));

/** The sample whose dates count from 1904. */
const dated1904 = (): Promise<Uint8Array> => changed((pkg, text) => pkg.setText('xl/workbook.xml', text('xl/workbook.xml').replace('<workbookPr ', '<workbookPr date1904="1" ')));

/** The sample with a formula that fills three cells at once, in H8:H10. */
const withArray = (): Promise<Uint8Array> =>
	changed((pkg, text) => pkg.setText('xl/worksheets/sheet1.xml', text('xl/worksheets/sheet1.xml').replace('</sheetData>', '<row r="8"><c r="G8"><v>3</v></c><c r="H8"><f t="array" ref="H8:H10">G8:G10*2</f><v>6</v></c></row><row r="9"><c r="G9"><v>5</v></c></row><row r="10"><c r="G10"><v>7</v></c></row></sheetData>')));

/** The sample with a function the engine does not know and two that reach outside the workbook, one with the result a file stored. */
const withUncomputable = (): Promise<Uint8Array> =>
	changed((pkg, text) =>
		pkg.setText('xl/worksheets/sheet1.xml', text('xl/worksheets/sheet1.xml').replace('</sheetData>', '<row r="22"><c r="H22"><f>FOO(1)</f></c><c r="H23" t="str"><f>WEBSERVICE("http://example.invalid/")</f><v>old</v></c><c r="H24"><f>RTD("x","y","z")</f></c></row></sheetData>')),
	);

/** A picture of one colour as a PNG file, 8 pixels by 8. */
function picture(rgb: [number, number, number]): Uint8Array {
	const table = Array.from({ length: 256 }, (_, n) => {
		let c = n;
		for (let bit = 0; bit < 8; bit++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
		return c >>> 0;
	});
	const crc = (bytes: number[]): number => {
		let c = 0xffffffff;
		for (const one of bytes) c = (table[(c ^ one) & 0xff] ?? 0) ^ (c >>> 8);
		return (c ^ 0xffffffff) >>> 0;
	};
	const chunk = (type: string, data: number[]): number[] => {
		const body = [...type.split('').map((one) => one.charCodeAt(0)), ...data];
		const size = data.length;
		const sum = crc(body);
		return [(size >>> 24) & 255, (size >>> 16) & 255, (size >>> 8) & 255, size & 255, ...body, (sum >>> 24) & 255, (sum >>> 16) & 255, (sum >>> 8) & 255, sum & 255];
	};
	const raw = Array.from({ length: 8 }, () => [0, ...Array.from({ length: 8 }, () => rgb).flat()]);
	return new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10, ...chunk('IHDR', [0, 0, 0, 8, 0, 0, 0, 8, 8, 2, 0, 0, 0]), ...chunk('IDATA', [...deflateSync(new Uint8Array(raw.flat()))]), ...chunk('IEND', [])]);
}

/** The sample with a picture and a chart on its first sheet. */
async function withDrawing(): Promise<Uint8Array> {
	const pkg = await DocxPackage.open(new Uint8Array(fixtureBytes('销量.xlsx')));
	const types = pkg.xml('[Content_Types].xml');
	if (!types) throw new Error('the sample has no content types');
	for (const [part, type] of [
		['/xl/drawings/drawing1.xml', 'application/vnd.openxmlformats-officedocument.drawing+xml'],
		['/xl/charts/chart1.xml', 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml'],
		['/xl/media/image1.png', 'image/png'],
	] as const) {
		const entry = types.createElementNS('http://schemas.openxmlformats.org/package/2006/content-types', 'Override');
		entry.setAttribute('PartName', part);
		entry.setAttribute('ContentType', type);
		types.documentElement?.appendChild(entry);
	}
	pkg.setText(
		'xl/drawings/drawing1.xml',
		'<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
			'<xdr:twoCellAnchor><xdr:from><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>8</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>9</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>' +
			'<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="Picture 1"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:twoCellAnchor>' +
			'<xdr:twoCellAnchor><xdr:from><xdr:col>9</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>13</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>9</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>' +
			'<xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="3" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>',
	);
	pkg.setText(
		'xl/drawings/_rels/drawing1.xml.rels',
		'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/></Relationships>',
	);
	pkg.setText(
		'xl/charts/chart1.xml',
		'<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:title><c:tx><c:rich><a:p><a:r><a:t>金额</a:t></a:r></a:p></c:rich></c:tx></c:title><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/><c:cat><c:strRef><c:f>明细!$A$2:$A$5</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>明细!$E$2:$E$5</c:f><c:numCache><c:ptCount val="4"/><c:pt idx="0"><c:v>20</c:v></c:pt><c:pt idx="1"><c:v>15</c:v></c:pt><c:pt idx="2"><c:v>20</c:v></c:pt><c:pt idx="3"><c:v>10</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:axPos val="b"/></c:catAx><c:valAx><c:axId val="2"/><c:axPos val="l"/></c:valAx></c:plotArea></c:chart></c:chartSpace>',
	);
	pkg.add('xl/media/image1.png', picture([200, 40, 40]));
	pkg.addRelationship('xl/worksheets/sheet1.xml', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing', '../drawings/drawing1.xml');
	pkg.setText('xl/worksheets/sheet1.xml', pkg.text('xl/worksheets/sheet1.xml').replace('</worksheet>', '<drawing r:id="rId1"/></worksheet>'));
	return new Uint8Array(await pkg.bytes());
}

type Look = { sides: string[]; bold: boolean; italic: boolean; strike: boolean; size: number | null; font: string | null; color: string | null; fill: string | null; align: string[]; numberFormat: string };

/** What the file says of a cell's look, read from its parts: borders, font, fill, alignment and number format. */
function lookOf(parts: Map<string, Uint8Array>, sheetPart: string, a1: string): Look {
	const none: Look = { sides: [], bold: false, italic: false, strike: false, size: null, font: null, color: null, fill: null, align: [], numberFormat: 'General' };
	const sheet = parseXml(new TextDecoder().decode(parts.get(sheetPart) ?? new Uint8Array()), sheetPart);
	const cell = [...Array.from(sheet.getElementsByTagNameNS(MAIN, 'c'))].find((one) => one.getAttribute('r') === a1);
	if (!cell) return none;
	const styles = parseXml(new TextDecoder().decode(parts.get('xl/styles.xml') ?? new Uint8Array()), 'xl/styles.xml');
	const listed = (name: string, item: string): XmlElement[] => Array.from(styles.getElementsByTagNameNS(MAIN, name)[0]?.getElementsByTagNameNS(MAIN, item) ?? []);
	const xf = listed('cellXfs', 'xf')[Number(cell.getAttribute('s') ?? '0')];
	if (!xf) return none;
	const font = listed('fonts', 'font')[Number(xf.getAttribute('fontId') ?? '0')];
	const pattern = listed('fills', 'fill')[Number(xf.getAttribute('fillId') ?? '0')]?.getElementsByTagNameNS(MAIN, 'patternFill')[0];
	const border = listed('borders', 'border')[Number(xf.getAttribute('borderId') ?? '0')];
	const alignment = xf.getElementsByTagNameNS(MAIN, 'alignment')[0];
	const formatId = xf.getAttribute('numFmtId') ?? '0';
	const custom = listed('numFmts', 'numFmt').find((one) => one.getAttribute('numFmtId') === formatId)?.getAttribute('formatCode');
	const rgb = (one: XmlElement | undefined | null): string | null => {
		const value = one?.getAttribute('rgb') ?? '';
		return /^[0-9a-f]{8}$/i.test(value) ? `#${value.slice(2).toLowerCase()}` : null;
	};
	return {
		sides: ['left', 'right', 'top', 'bottom'].filter((side) => border?.getElementsByTagNameNS(MAIN, side)[0]?.hasAttribute('style')),
		bold: !!font?.getElementsByTagNameNS(MAIN, 'b').length,
		italic: !!font?.getElementsByTagNameNS(MAIN, 'i').length,
		strike: !!font?.getElementsByTagNameNS(MAIN, 'strike').length,
		size: Number(font?.getElementsByTagNameNS(MAIN, 'sz')[0]?.getAttribute('val') ?? Number.NaN),
		font: font?.getElementsByTagNameNS(MAIN, 'name')[0]?.getAttribute('val') ?? null,
		color: rgb(font?.getElementsByTagNameNS(MAIN, 'color')[0]),
		fill: rgb(pattern?.getElementsByTagNameNS(MAIN, 'fgColor')[0] ?? pattern?.getElementsByTagNameNS(MAIN, 'bgColor')[0]),
		align: [alignment?.getAttribute('horizontal'), alignment?.getAttribute('vertical'), alignment?.getAttribute('wrapText') === '1' ? 'wrap' : null].filter((one): one is string => !!one),
		numberFormat: custom ?? (formatId === '0' ? 'General' : formatId === '9' ? '0%' : formatId === '14' ? 'm/d/yy' : `#${formatId}`),
	};
}

/** The number format a cell has, as the engine reports it. */
async function formatOf(book: BookPage, a1: string, sheet = 0): Promise<string | undefined> {
	const structured = await book.engine<{ content: { sheets: { cells: { anchor: { a1: string }; numberFormat: string }[] }[] } }>('exportStructured', []);
	return structured.content.sheets[sheet]?.cells.find((one) => one.anchor.a1 === a1)?.numberFormat;
}

/** Waits until a change made through a control has ended and the controls say something, and says what. */
async function said(book: BookPage): Promise<{ text: string; tone: string }> {
	await book.idle();
	await expect.poll(async () => (await book.said()).text, { timeout: 8000 }).not.toBe('');
	return book.said();
}

test.describe('a workbook opened, selected in and edited (chapter 09, X01)', () => {
	test('X01.1 opening the workbook changes nothing in it, and its sheets are told apart by ids that edits go by', async ({ page }) => {
		const book = new BookPage(page);
		await book.open();
		const catalog = await book.catalog();
		expect(catalog.map((one) => [one.name, one.visibility, one.editable])).toEqual([
			[DETAIL, 'visible', true],
			[SUMMARY, 'visible', true],
			[HIDDEN, 'hidden', true],
		]);
		const ids = catalog.map((one) => one.id);
		for (const id of ids) expect(id).toMatch(/^sheet:\d+$/);
		expect(new Set(ids).size).toBe(3);
		// Saved without a change, every part is as it was: the sheets in their order and state, what is frozen, merged, wide and tall, the formats, the pictures.
		const saved = await book.export();
		const source = await partsOf(new Uint8Array(fixtureBytes('销量.xlsx')));
		expect([...saved.keys()].sort()).toEqual([...source.keys()].sort());
		for (const [name, bytes] of source) expect(sameBytes(bytes, saved.get(name)), name).toBe(true);
		// What is read of the structure is what the file says.
		expect(await book.book('freezeState')).toEqual({ columns: 1, rows: 1 });
		expect([await book.book('columnWidth', [0]), await book.book('columnWidth', [2]), await book.book('columnWidth', [6])]).toEqual([12, 10, null]);
		expect(await book.book('rowHeight', [0])).toBeNull();
		expect(await book.book('merges')).toEqual([]);
		expect(await book.shown(DETAIL, range(1, 4, 4, 4))).toEqual([['20'], ['15'], ['20'], ['10']]);
		expect(await formatOf(book, 'E2')).toBe('General');
		await book.select(SUMMARY, at(0, 0));
		expect(await book.book('merges')).toEqual(['A1:C1']);
		expect(await book.book('freezeState')).toEqual({ columns: 0, rows: 0 });
		expect(await book.shown(SUMMARY, range(0, 0, 1, 2))).toEqual([['销售汇总', '', ''], ['', '65', '']]);
		// A name is for showing; an edit goes by the id, here to a sheet that is hidden.
		await book.book('apply', [[{ op: 'setCellInputs', target: { sheetId: ids[2] ?? '', range: { kind: 'a1', a1: 'B2' } }, inputs: [['x']] }]]);
		expect(await book.cells(HIDDEN, at(1, 1))).toEqual([['x']]);
		expect(await book.cells(SUMMARY, at(1, 1))).toEqual([['=SUM(明细!E2:E5)']]);
		expect(await book.part('xl/worksheets/sheet3.xml')).toContain('<c r="B2" t="inlineStr"><is><t xml:space="preserve">x</t></is></c>');
		expect(await book.catalog()).toEqual(catalog);
	});

	test('X01.2 cells, ranges, rows and columns are selected; an address or a name is gone to; the sheets are changed by their tabs and by the list', async ({ page }) => {
		const book = new BookPage(page);
		await book.open();
		await book.clickCell(1, 2);
		await expect.poll(() => book.selection()).toEqual([DETAIL, 2, 1, 2, 1]);
		// A drag from one cell to another selects the rectangle of them.
		await book.drag(await book.middle(0, 1), await book.middle(2, 3));
		await expect.poll(() => book.selection()).toEqual([DETAIL, 1, 0, 3, 2]);
		// A header selects the column or the row whole.
		await book.shadow().locator('[data-testid="xlsx-column-headers"] [data-col="2"]').click();
		await expect.poll(() => book.selection()).toEqual([DETAIL, 0, 2, 1_048_575, 2]);
		await book.shadow().locator('[data-testid="xlsx-row-headers"] [data-row="3"]').click();
		await expect.poll(() => book.selection()).toEqual([DETAIL, 3, 0, 3, 16_383]);
		// The engine's name box takes one cell of the sheet shown.
		const nameBox = book.shadow().locator('[data-testid="xlsx-name-box"]');
		await nameBox.fill('D3');
		await nameBox.press('Enter');
		await expect.poll(() => book.selection()).toEqual([DETAIL, 2, 3, 2, 3]);
		// Not a range, a cell of another sheet or a name: the plugin's address box takes those.
		await nameBox.fill('汇总!B2');
		await nameBox.press('Enter');
		expect(await book.selection()).toEqual([DETAIL, 2, 3, 2, 3]);
		const address = book.tools().getByLabel('跳转到地址或名称');
		await address.fill('汇总!B2');
		await address.press('Enter');
		await expect.poll(() => book.selection()).toEqual([SUMMARY, 1, 1, 1, 1]);
		await address.fill('B3:D5');
		await address.press('Enter');
		await expect.poll(() => book.selection()).toEqual([SUMMARY, 2, 1, 4, 3]);
		await book.book('defineName', ['单价', '明细!$D$2:$D$5']);
		await address.fill('明细!C2:D3');
		await address.press('Enter');
		await expect.poll(() => book.selection()).toEqual([DETAIL, 1, 2, 2, 3]);
		await address.fill('单价');
		await address.press('Enter');
		await expect.poll(() => book.selection()).toEqual([DETAIL, 1, 3, 4, 3]);
		// The box shows where the user is.
		await expect(address).toHaveValue('D2:D5');
		// What is neither an address nor a name is said, and nothing moves.
		await address.fill('没有这个名字');
		await address.press('Enter');
		await expect.poll(async () => (await book.said()).tone).toBe('error');
		expect((await book.said()).text).toContain('没有地址或名称');
		expect(await book.selection()).toEqual([DETAIL, 1, 3, 4, 3]);
		// The engine's tabs, with the plugin's list beside them; the hidden sheet is listed as hidden.
		const tabs = book.shadow().locator('[data-testid="xlsx-sheet-tabs"] [role="tab"]');
		expect(await tabs.allTextContents()).toEqual([DETAIL, SUMMARY, HIDDEN]);
		await tabs.nth(1).click();
		await expect.poll(() => book.selection()).toEqual([SUMMARY, 0, 0, 0, 0]);
		expect(await tabs.nth(1).getAttribute('aria-selected')).toBe('true');
		const list = book.tools().locator('select[aria-label="工作表"]');
		expect(await list.locator('option').allTextContents()).toEqual([DETAIL, SUMMARY, `${HIDDEN}（隐藏）`]);
		// The plugin's list comes back to a sheet where the user was last on it.
		await list.selectOption(DETAIL);
		await expect.poll(() => book.selection()).toEqual([DETAIL, 1, 3, 4, 3]);
		expect(await list.inputValue()).toBe(DETAIL);
		// Going to a cell of a hidden sheet by the plugin's address box shows that sheet, and does not show it in the workbook.
		await address.fill('隐藏!A1');
		await address.press('Enter');
		await expect.poll(() => book.selection()).toEqual([HIDDEN, 0, 0, 0, 0]);
		expect((await book.catalog()).map((one) => one.visibility)).toEqual(['visible', 'visible', 'hidden']);
	});

	test('X01.2 typing, editing in the cell and in the formula bar, confirming and cancelling, and the fill handle', async ({ page }) => {
		const book = new BookPage(page);
		await book.open();
		const editor = book.shadow().locator('[data-testid="xlsx-cell-editor"]');
		const formula = book.shadow().locator('[data-testid="xlsx-formula-input"]');
		// Typing writes the cell selected; Enter confirms and moves down.
		await book.clickCell(0, 5);
		await page.keyboard.type('7');
		await expect(editor).toBeVisible();
		await page.keyboard.press('Enter');
		await expect.poll(() => book.cells(DETAIL, at(5, 0))).toEqual([['7']]);
		await expect.poll(() => book.selection()).toEqual([DETAIL, 6, 0, 6, 0]);
		// A double click opens the cell with what it holds; Escape leaves it as it was.
		await book.doubleClickCell(0, 5);
		await expect(editor).toBeVisible();
		await expect(editor).toHaveValue('7');
		await editor.fill('8');
		await page.keyboard.press('Escape');
		await expect(editor).toHaveCount(0);
		expect(await book.cells(DETAIL, at(5, 0))).toEqual([['7']]);
		// F2 opens it too; Enter confirms.
		await book.clickCell(0, 5);
		await page.keyboard.press('F2');
		await expect(editor).toBeVisible();
		await editor.fill('8');
		await page.keyboard.press('Enter');
		await expect.poll(() => book.cells(DETAIL, at(5, 0))).toEqual([['8']]);
		// The formula bar takes a formula, without its `=` in the file.
		await book.clickCell(1, 5);
		await expect(formula).toBeEditable();
		await formula.fill('=A6*3');
		await formula.press('Enter');
		await expect.poll(() => book.cells(DETAIL, at(5, 1))).toEqual([['=A6*3']]);
		expect(await book.shown(DETAIL, at(5, 1))).toEqual([['24']]);
		expect(await book.part('xl/worksheets/sheet1.xml')).toContain('<c r="B6"><f>A6*3</f><v>24</v></c>');
		// It shows what the cell selected holds.
		await book.clickCell(4, 1);
		await expect(formula).toHaveValue('=C2*D2');
		// The fill handle carries a formula down, moved as a copy moves it.
		await book.select(DETAIL, at(4, 4));
		const handle = await book.box('[data-testid="xlsx-fill-handle"]');
		const below = await book.middle(4, 5);
		await book.drag({ x: handle.x + handle.width / 2, y: handle.y + handle.height / 2 }, { x: below.x, y: below.y + 6 });
		await expect.poll(() => book.cells(DETAIL, at(5, 4))).toEqual([['=C6*D6']]);
		// Everything done is one file when saved.
		expect(await book.cells(DETAIL, range(5, 0, 5, 4))).toEqual([['8', '=A6*3', '', '', '=C6*D6']]);
	});

	test('X01.2 typing at the pace of a person is not cut off: nothing asks the editor while a cell is open; a save made on its own waits, and one asked for takes what was typed', async ({ page }) => {
		const book = new BookPage(page);
		await book.open();
		const editor = book.shadow().locator('[data-testid="xlsx-cell-editor"]');
		const formula = book.shadow().locator('[data-testid="xlsx-formula-input"]');
		// A moment on the cell first, as anyone has before typing: the controls have refreshed, and the editor has told all it has to tell.
		await book.select(DETAIL, at(9, 1), true);
		await page.waitForTimeout(900);
		// Every call of the editor's API commits and closes a cell that is open to typing, so nothing of the plugin's asks it while one is.
		await page.keyboard.type('slowly typed', { delay: 450 });
		await expect(editor).toHaveValue('slowly typed');
		// The mount says a cell is open, which a save made on its own waits for: what the engine writes meanwhile ends the typing.
		expect(await book.typing()).toBe(true);
		// A save asked for takes what was typed, as a spreadsheet's own save does.
		await book.book('settleInput', []);
		await expect(editor).toHaveCount(0);
		expect(await book.typing()).toBe(false);
		expect(await book.cells(DETAIL, at(9, 1))).toEqual([['slowly typed']]);
		expect(textOf(await book.export(), 'xl/worksheets/sheet1.xml')).toContain('slowly typed');
		// The same of the formula bar of the editor, which keeps the cell open while it is typed in.
		await book.select(DETAIL, at(10, 1));
		await formula.click();
		await page.keyboard.type('=1+1', { delay: 450 });
		expect(await book.typing()).toBe(true);
		await expect(formula).toHaveValue('=1+1');
		await book.book('settleInput', []);
		await expect.poll(() => book.cells(DETAIL, at(10, 1))).toEqual([['=1+1']]);
		expect(await book.typing()).toBe(false);
	});

	test('X01.2 copying, cutting, pasting and clearing by the controls; a paste that would write a cell that may not be written changes nothing', async ({ page }) => {
		const book = new BookPage(page);
		await book.open();
		await book.select(DETAIL, range(1, 2, 4, 3));
		await book.button('复制', '剪贴板').click();
		expect((await said(book)).text).toBe('复制了 4 行 2 列');
		await book.select(DETAIL, at(1, 6));
		await expect(book.button('粘贴', '剪贴板')).toBeEnabled();
		await book.button('粘贴', '剪贴板').click();
		expect((await said(book)).text).toBe('粘贴了 4 行 2 列');
		expect(await book.cells(DETAIL, range(1, 6, 4, 7))).toEqual(await book.cells(DETAIL, range(1, 2, 4, 3)));
		// Formulas move as a copy moves them.
		await book.select(DETAIL, range(1, 4, 4, 4));
		await book.button('复制', '剪贴板').click();
		await book.select(DETAIL, at(1, 5));
		await book.button('粘贴', '剪贴板').click();
		await expect.poll(() => book.cells(DETAIL, range(1, 5, 4, 5))).toEqual([['=D2*E2'], ['=D3*E3'], ['=D4*E4'], ['=D5*E5']]);
		// A number format comes along with what the cell holds.
		await book.select(DETAIL, at(1, 6));
		await book.book('setNumberFormat', [{ type: 'custom', pattern: '0.00' }]);
		await book.button('复制', '剪贴板').click();
		await book.select(DETAIL, at(1, 8));
		await book.button('粘贴', '剪贴板').click();
		await expect.poll(() => formatOf(book, 'I2')).toBe('0.00');
		expect(await book.cells(DETAIL, at(1, 8))).toEqual([['2']]);
		// Cutting empties the cells; pasting gives them elsewhere.
		await book.select(DETAIL, at(1, 8));
		await book.button('剪切', '剪贴板').click();
		expect((await said(book)).text).toBe('剪切了 1 行 1 列');
		await book.select(DETAIL, at(2, 8));
		await book.button('粘贴', '剪贴板').click();
		await expect.poll(() => book.cells(DETAIL, at(2, 8))).toEqual([['2']]);
		expect(await book.cells(DETAIL, at(1, 8))).toEqual([['']]);
		// Clearing empties a cell and keeps its format.
		await book.select(DETAIL, at(2, 8));
		await book.button('清空', '剪贴板').click();
		await expect.poll(() => book.cells(DETAIL, at(2, 8))).toEqual([['']]);
		expect(await formatOf(book, 'I3')).toBe('0.00');
		// Pasting over a cell under a merged one is refused before anything is written, and says why.
		const title = await book.cells(SUMMARY, range(0, 0, 1, 2));
		await book.select(DETAIL, range(1, 0, 1, 2));
		await book.button('复制', '剪贴板').click();
		await book.select(SUMMARY, range(0, 1, 0, 3));
		await book.button('粘贴', '剪贴板').click();
		const refused = await said(book);
		expect(refused.tone).toBe('error');
		expect(refused.text).toContain('不能写入');
		expect(await book.cells(SUMMARY, range(0, 0, 1, 3))).toEqual(title.map((line) => [...line, '']));
		expect(await book.part('xl/worksheets/sheet2.xml')).toContain('<mergeCells count="1"><mergeCell ref="A1:C1"/></mergeCells>');
	});

	test('X01.3 rows and columns are inserted and deleted through the controls, and every reference follows them; the history goes across the reopening', async ({ page }) => {
		const book = new BookPage(page);
		await book.open();
		const rows = (): Promise<string[][]> => book.cells(DETAIL, range(0, 0, 7, 1));
		const names = (): Promise<string[][]> => book.cells(DETAIL, range(0, 0, 4, 4));
		// One row above the third: as many as are selected.
		await book.select(DETAIL, at(2, 0));
		await book.button('↑ 上方插入行').click();
		await expect.poll(rows).toEqual([['地区', '产品'], ['华东', '笔'], ['', ''], ['华北', '纸'], ['华东', '纸'], ['华北', '笔'], ['', ''], ['', '']]);
		expect(await book.cells(SUMMARY, at(1, 1))).toEqual([['=SUM(明细!E2:E6)']]);
		expect(await book.book('freezeState')).toEqual({ columns: 1, rows: 1 });
		expect(await book.part('xl/worksheets/sheet1.xml')).toContain('<dimension ref="A1:E6"/>');
		// Two rows below the third and fourth.
		await book.select(DETAIL, range(2, 0, 3, 0));
		await book.button('↓ 下方插入行').click();
		await expect.poll(rows).toEqual([['地区', '产品'], ['华东', '笔'], ['', ''], ['华北', '纸'], ['', ''], ['', ''], ['华东', '纸'], ['华北', '笔']]);
		expect(await book.cells(SUMMARY, at(1, 1))).toEqual([['=SUM(明细!E2:E8)']]);
		// Deleting the three rows that are empty brings the table back.
		await book.select(DETAIL, range(2, 0, 2, 0));
		await book.button('删除行').click();
		await expect.poll(() => book.cells(DETAIL, at(4, 0))).toEqual([['']]);
		await book.select(DETAIL, range(3, 0, 4, 0));
		await book.button('删除行').click();
		await expect.poll(rows).toEqual([['地区', '产品'], ['华东', '笔'], ['华北', '纸'], ['华东', '纸'], ['华北', '笔'], ['', ''], ['', ''], ['', '']]);
		expect(await book.cells(SUMMARY, at(1, 1))).toEqual([['=SUM(明细!E2:E5)']]);
		// A column to the left of the second.
		await book.select(DETAIL, at(0, 1));
		await book.button('← 左侧插入列').click();
		await expect.poll(names).toEqual([
			['地区', '', '产品', '数量', '单价'],
			['华东', '', '笔', '2', '10'],
			['华北', '', '纸', '3', '5'],
			['华东', '', '纸', '4', '5'],
			['华北', '', '笔', '1', '10'],
		]);
		expect(await book.cells(SUMMARY, at(1, 1))).toEqual([['=SUM(明细!F2:F5)']]);
		expect(await book.shown(DETAIL, at(1, 5))).toEqual([['20']]);
		expect(await book.book('freezeState')).toEqual({ columns: 1, rows: 1 });
		// A column to the right of it, then both gone again.
		await book.select(DETAIL, at(0, 1));
		await book.button('→ 右侧插入列').click();
		await expect.poll(() => book.cells(DETAIL, at(0, 2))).toEqual([['']]);
		await book.select(DETAIL, range(0, 1, 0, 2));
		await book.button('删除列').click();
		await expect.poll(names).toEqual([
			['地区', '产品', '数量', '单价', '金额'],
			['华东', '笔', '2', '10', '=C2*D2'],
			['华北', '纸', '3', '5', '=C3*D3'],
			['华东', '纸', '4', '5', '=C4*D4'],
			['华北', '笔', '1', '10', '=C5*D5'],
		]);
		expect(await book.cells(SUMMARY, at(1, 1))).toEqual([['=SUM(明细!E2:E5)']]);
		// Undoing takes back the changes made in the file, one by one, across the reopening each needs; redoing brings them back.
		for (let step = 0; step < 7; step++) await book.button('撤销').click();
		await expect.poll(rows).toEqual([['地区', '产品'], ['华东', '笔'], ['华北', '纸'], ['华东', '纸'], ['华北', '笔'], ['', ''], ['', ''], ['', '']]);
		expect(await book.cells(SUMMARY, at(1, 1))).toEqual([['=SUM(明细!E2:E5)']]);
		await book.button('重做').click();
		await expect.poll(rows).toEqual([['地区', '产品'], ['华东', '笔'], ['', ''], ['华北', '纸'], ['华东', '纸'], ['华北', '笔'], ['', ''], ['', '']]);
	});

	test('X01.3 where the grid has no room to show a workbook changed in the file, nothing is written to what is going, the workbook as it was is shown again, with what was edited in it, the change is not kept, and why is said', async ({ page }) => {
		const book = new BookPage(page);
		await book.open();
		await book.select(DETAIL, at(2, 0), true);
		// An edit of the engine's own, which is among what is shown again.
		expect(await page.evaluate(() => window.__anyviewHarness.officeXlsxSetC2('9'))).toMatchObject({ ok: true });
		await expect.poll(() => book.cells(DETAIL, at(1, 2))).toEqual([['9']]);
		const rows = (): Promise<string[][]> => book.cells(DETAIL, range(0, 0, 4, 2));
		// The controls take all the room: the grid has none to paint in, and the editor says a workbook is shown once the grid has painted it.
		await page.evaluate(() => document.querySelector('#office-host')?.classList.add('no-room'));
		await expect.poll(async () => (await book.box('[data-testid="xlsx-scroll"]')).height).toBe(0);
		// The editor is asked for a workbook twice: the changed one, then — where that is not shown in time — the one as it was. The grid is given its room as that one is asked for.
		const roomAgain = page.evaluate(
			() =>
				new Promise<void>((resolve, reject) => {
					const whole = window as unknown as { __asks: number };
					whole.__asks = 0;
					window.__anyviewHarness.officeBook('onReload', [
						() => {
							whole.__asks += 1;
							if (whole.__asks === 2) {
								document.querySelector('#office-host')?.classList.remove('no-room');
								resolve();
							}
						},
					]).catch(reject);
				}),
		);
		const started = Date.now();
		await book.button('↑ 上方插入行').click();
		// From when the file was read to when another is shown, what the editor holds is going, and nothing is written to it: a key typed into the grid is not taken, and why is said.
		await expect.poll(() => page.evaluate(() => (window as unknown as { __asks: number }).__asks)).toBe(1);
		await book.shadow().locator('[data-testid="xlsx-scroll"]').focus();
		await page.keyboard.type('7');
		// The editor opens as it always does; what was typed in it is not written to what is going.
		await page.keyboard.press('Enter');
		await expect(book.shadow().locator('[data-testid="xlsx-cell-editor"]')).toHaveCount(0);
		await expect.poll(() => book.said()).toEqual({ text: '工作簿正在完成上一步改动，稍候再输入', tone: 'info' });
		// The editor is held off while the change is at work: the veil is over it, and goes when the change has ended.
		const veil = page.locator('.anyview-xlsx-editor .anyview-word-wait');
		await expect(veil).not.toHaveClass(/anyview-hidden/);
		await expect.poll(() => book.said(), { timeout: 20_000 }).toEqual({ text: '编辑器没有及时显示出工作簿', tone: 'error' });
		await expect(veil).toHaveClass(/anyview-hidden/);
		// Not given up at once: a reopening takes well under a second, and only one that does not come is.
		expect(Date.now() - started).toBeGreaterThanOrEqual(11_000);
		await roomAgain;
		expect(await book.book('busy')).toBe(false);
		// An error is not gone at the next refresh of the controls.
		await page.waitForTimeout(700);
		expect(await book.said()).toEqual({ text: '编辑器没有及时显示出工作簿', tone: 'error' });
		expect(await rows()).toEqual([
			['地区', '产品', '数量'],
			['华东', '笔', '9'],
			['华北', '纸', '3'],
			['华东', '纸', '4'],
			['华北', '笔', '1'],
		]);
		expect(await book.cells(SUMMARY, at(1, 1))).toEqual([['=SUM(明细!E2:E5)']]);
		expect((await book.box('[data-testid="xlsx-grid"]')).height).toBeGreaterThan(100);
		expect(await book.shown(DETAIL, at(1, 0))).toEqual([['华东']]);
		// What was edited before is still a step of its own across the reopening the coming back needed.
		await book.button('撤销', '历史').click();
		await expect.poll(() => book.cells(DETAIL, at(1, 2))).toEqual([['2']]);
		// With room, the same control does its work.
		await book.select(DETAIL, at(2, 0));
		await book.button('↑ 上方插入行').click();
		await expect.poll(rows).toEqual([
			['地区', '产品', '数量'],
			['华东', '笔', '2'],
			['', '', ''],
			['华北', '纸', '3'],
			['华东', '纸', '4'],
		]);
	});

	test('X01.3 widths and heights are set through the controls and by the engine\'s own handles; rows and columns are frozen and released', async ({ page }) => {
		const book = new BookPage(page);
		await book.open();
		// A width by the dialog.
		await book.select(DETAIL, at(0, 1));
		await book.button('列宽…').click();
		await dialog(page).getByLabel('列宽（字符）').fill('20');
		await dialog(page).getByRole('button', { name: '确定' }).click();
		await expect.poll(() => book.book('columnWidth', [1])).toBe(20);
		expect(await book.part('xl/worksheets/sheet1.xml')).toContain('<col min="2" max="2" width="20" customWidth="1"/>');
		expect([await book.book('columnWidth', [0]), await book.book('columnWidth', [2])]).toEqual([12, 10]);
		// A height by the dialog, for two rows at once.
		await book.select(DETAIL, range(1, 0, 2, 0));
		await book.button('行高…').click();
		await expect(dialog(page).getByLabel('行高（磅）')).toHaveValue('');
		await dialog(page).getByLabel('行高（磅）').fill('30');
		await dialog(page).getByRole('button', { name: '确定' }).click();
		await expect.poll(() => book.book('rowHeight', [2])).toBe(30);
		expect(await book.part('xl/worksheets/sheet1.xml')).toMatch(/<row r="2"[^>]*ht="30" customHeight="1"/);
		// The engine's own handle on a header changes a width, and the file says so.
		const before = await book.box('[data-testid="xlsx-column-headers"] [data-col="3"]');
		const grip = await book.box('[data-resize-axis="col"][data-resize-index="3"]');
		await book.drag({ x: grip.x + grip.width / 2, y: grip.y + grip.height / 2 }, { x: grip.x + 60, y: grip.y + grip.height / 2 });
		const after = await book.box('[data-testid="xlsx-column-headers"] [data-col="3"]');
		expect(after.width).toBeGreaterThan(before.width + 30);
		await book.book('refreshFile', []);
		expect(await book.book('columnWidth', [3])).toBeGreaterThan(13);
		// Leaving the field empty takes the width away again.
		await book.select(DETAIL, at(0, 1));
		await book.button('列宽…').click();
		await expect(dialog(page).getByLabel('列宽（字符）')).toHaveValue('20');
		await dialog(page).getByLabel('列宽（字符）').fill('');
		await dialog(page).getByRole('button', { name: '确定' }).click();
		await expect.poll(() => book.book('columnWidth', [1])).toBeNull();
		// The sheet comes with its first row and column frozen.
		const dividers = book.shadow().locator('[data-testid="xlsx-freeze-divider"]');
		expect(await book.button('取消冻结首行').count()).toBe(1);
		expect(await book.button('取消冻结首列').count()).toBe(1);
		expect(await dividers.count()).toBe(2);
		await book.button('取消冻结').click();
		await expect.poll(() => book.book('freezeState')).toEqual({ columns: 0, rows: 0 });
		await expect(dividers).toHaveCount(0);
		expect(await book.part('xl/worksheets/sheet1.xml')).toContain('<sheetView workbookViewId="0"><selection activeCell=');
		await book.button('冻结首行').click();
		await expect.poll(() => book.book('freezeState')).toEqual({ columns: 0, rows: 1 });
		expect(await book.part('xl/worksheets/sheet1.xml')).toContain('<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>');
		await expect(book.shadow().locator('[data-testid="xlsx-freeze-divider"][data-axis="row"]')).toHaveCount(1);
		await book.button('冻结首列').click();
		await expect.poll(() => book.book('freezeState')).toEqual({ columns: 1, rows: 1 });
		// Freezing to a cell keeps everything above and left of it.
		await book.select(DETAIL, at(2, 2));
		await book.button('冻结至当前单元格').click();
		await expect.poll(() => book.book('freezeState')).toEqual({ columns: 2, rows: 2 });
		expect(await book.part('xl/worksheets/sheet1.xml')).toContain('<pane xSplit="2" ySplit="2" topLeftCell="C3" activePane="bottomRight" state="frozen"/>');
		await expect(dividers).toHaveCount(2);
		// Pressing again what is frozen releases it.
		await book.button('取消冻结首行').click();
		await expect.poll(() => book.book('freezeState')).toEqual({ columns: 2, rows: 0 });
	});

	test('X01.3 cells are merged into one and split again', async ({ page }) => {
		const book = new BookPage(page);
		await book.open();
		await book.select(DETAIL, at(6, 0));
		expect(await book.button('合并单元格').isDisabled()).toBe(true);
		expect(await book.button('拆分单元格').isDisabled()).toBe(true);
		await book.book('apply', [[{ op: 'setCellInputs', target: { sheetId: 'sheet:0', range: { kind: 'a1', a1: 'A7' } }, inputs: [['合计']] }]]);
		await book.select(DETAIL, range(6, 0, 6, 2));
		await book.button('合并单元格').click();
		expect((await said(book)).text).toBe('合并了 A7:C7');
		expect(await book.book('merges')).toEqual(['A7:C7']);
		expect(await book.part('xl/worksheets/sheet1.xml')).toContain('<mergeCells count="1"><mergeCell ref="A7:C7"/></mergeCells>');
		// The merged cell is written at its first cell wherever in it the user is, and it is the engine's own history.
		expect(await book.cells(DETAIL, range(6, 0, 6, 2))).toEqual([['合计', '', '']]);
		// A click inside the merged cell lands on its first cell, wherever in it.
		await book.clickCell(2, 6);
		await expect.poll(() => book.selection()).toEqual([DETAIL, 6, 0, 6, 0]);
		// Splitting the title of the summary sheet.
		await book.select(SUMMARY, at(0, 0));
		await book.button('拆分单元格').click();
		expect((await said(book)).text).toBe('拆开了 1 处合并');
		expect(await book.book('merges')).toEqual([]);
		expect(await book.cells(SUMMARY, range(0, 0, 0, 2))).toEqual([['销售汇总', '', '']]);
		expect(await book.part('xl/worksheets/sheet2.xml')).not.toContain('mergeCells');
		expect(await book.button('合并单元格').isDisabled()).toBe(true);
		await book.select(SUMMARY, range(0, 0, 0, 2));
		await book.button('合并单元格').click();
		expect(await book.book('merges')).toEqual(['A1:C1']);
		// Undoing is the engine's own here.
		await book.button('撤销').click();
		await expect.poll(() => book.book('merges')).toEqual([]);
	});

	test('X01.3 sheets are inserted, named again, moved, copied, hidden, shown and deleted; the last one shown stays', async ({ page }) => {
		const book = new BookPage(page);
		await book.open();
		// Inserted after the sheet selected.
		await book.select(SUMMARY, at(0, 0));
		await book.button('插入', '工作表').click();
		await expect.poll(() => book.sheetNames()).toEqual([DETAIL, SUMMARY, 'Sheet1', HIDDEN]);
		await expect.poll(() => book.selection()).toEqual(['Sheet1', 0, 0, 0, 0]);
		expect(await book.cells('Sheet1', at(0, 0))).toEqual([['']]);
		expect(await book.part('xl/workbook.xml')).toContain('<sheet sheetId="4" name="Sheet1" r:id="rId7"/>');
		// Named again, with a name that is checked.
		await book.button('重命名', '工作表').click();
		await dialog(page).getByLabel('新的名称（最多 31 个字符）').fill('a/b');
		await dialog(page).getByRole('button', { name: '确定' }).click();
		await expect.poll(async () => (await book.said()).tone).toBe('error');
		expect((await book.said()).text).toContain('不能包含');
		expect(await book.sheetNames()).toEqual([DETAIL, SUMMARY, 'Sheet1', HIDDEN]);
		await book.button('重命名', '工作表').click();
		await dialog(page).getByLabel('新的名称（最多 31 个字符）').fill('测试');
		await dialog(page).getByRole('button', { name: '确定' }).click();
		await expect.poll(() => book.sheetNames()).toEqual([DETAIL, SUMMARY, '测试', HIDDEN]);
		expect(await book.part('xl/workbook.xml')).toContain('<sheet sheetId="4" name="测试" r:id="rId7"/>');
		// Naming the sheet with the data again renames what points at it.
		await book.select(DETAIL, at(0, 0));
		await book.book('defineName', ['数据', '明细!$A$1:$E$5']);
		await book.book('renameSheet', ['数据明细']);
		expect(await book.sheetNames()).toEqual(['数据明细', SUMMARY, '测试', HIDDEN]);
		expect(await book.cells(SUMMARY, at(1, 1))).toEqual([['=SUM(数据明细!E2:E5)']]);
		expect((await book.book<{ name: string; refersTo: string }[]>('definedNames', [])).map((one) => [one.name, one.refersTo])).toEqual([['数据', '数据明细!$A$1:$E$5']]);
		await book.button('撤销', '历史').click();
		await expect.poll(() => book.sheetNames()).toEqual([DETAIL, SUMMARY, '测试', HIDDEN]);
		expect(await book.cells(SUMMARY, at(1, 1))).toEqual([['=SUM(明细!E2:E5)']]);
		// Moved left, past the sheet with the summary, and right again.
		await book.select('测试', at(0, 0));
		await book.button('◀', '工作表').click();
		await expect.poll(() => book.sheetNames()).toEqual([DETAIL, '测试', SUMMARY, HIDDEN]);
		await book.button('◀', '工作表').click();
		await expect.poll(() => book.sheetNames()).toEqual(['测试', DETAIL, SUMMARY, HIDDEN]);
		expect(await book.part('xl/workbook.xml')).toMatch(/<sheets><sheet sheetId="4" name="测试"[^>]*\/><sheet sheetId="1" name="明细"[^>]*\/>/);
		await book.button('▶', '工作表').click();
		await expect.poll(() => book.sheetNames()).toEqual([DETAIL, '测试', SUMMARY, HIDDEN]);
		await book.button('▶', '工作表').click();
		await expect.poll(() => book.sheetNames()).toEqual([DETAIL, SUMMARY, '测试', HIDDEN]);
		expect(await book.part('xl/workbook.xml')).toMatch(/<sheet sheetId="2" name="汇总"[^>]*\/><sheet sheetId="4" name="测试"[^>]*\/>/);
		// Copied with everything on it.
		await book.select(DETAIL, at(0, 0));
		await book.button('复制', '工作表').click();
		await expect.poll(() => book.sheetNames()).toEqual([DETAIL, '明细 副本', SUMMARY, '测试', HIDDEN]);
		expect(await book.cells('明细 副本', range(0, 0, 1, 4))).toEqual(await book.cells(DETAIL, range(0, 0, 1, 4)));
		expect(await book.book('freezeState')).toEqual({ columns: 1, rows: 1 });
		expect([...(await book.export()).keys()].filter((one) => one.startsWith('xl/worksheets/')).length).toBe(5);
		// Hidden, listed as hidden, and shown again by the menu.
		await book.button('隐藏', '工作表').click();
		await expect.poll(async () => (await book.catalog()).find((one) => one.name === '明细 副本')?.visibility).toBe('hidden');
		expect((await book.catalog()).map((one) => [one.name, one.visibility])).toEqual([
			[DETAIL, 'visible'],
			['明细 副本', 'hidden'],
			[SUMMARY, 'visible'],
			['测试', 'visible'],
			[HIDDEN, 'hidden'],
		]);
		expect(await book.tools().locator('select[aria-label="工作表"]').locator('option').allTextContents()).toContain('明细 副本（隐藏）');
		await book.button('显示…', '工作表').click();
		expect(await dialog(page).getByRole('menuitem').allTextContents()).toEqual(['明细 副本', HIDDEN]);
		await dialog(page).getByRole('menuitem', { name: '明细 副本' }).click();
		await expect.poll(() => book.sheetNames()).toEqual([DETAIL, '明细 副本', SUMMARY, '测试', HIDDEN]);
		await expect.poll(() => book.selection()).toEqual(['明细 副本', 0, 0, 0, 0]);
		expect((await book.catalog()).map((one) => one.visibility)).toEqual(['visible', 'visible', 'visible', 'visible', 'hidden']);
		// Deleted after a confirmation; a formula that pointed at it is left with an error.
		// A name with a space in it is quoted in a reference.
		await book.select(SUMMARY, at(2, 0));
		await book.book('apply', [[{ op: 'setFormulas', target: target('A3', 'sheet:2'), formulas: [["'明细 副本'!A1"]] }]]);
		expect(await book.shown(SUMMARY, at(2, 0))).toEqual([['地区']]);
		await book.select('明细 副本', at(0, 0));
		await book.button('删除', '工作表').click();
		expect((await dialog(page).textContent()) ?? '').toContain('删除工作表「明细 副本」');
		await dialog(page).getByRole('button', { name: '删除' }).click();
		await expect.poll(() => book.sheetNames()).toEqual([DETAIL, SUMMARY, '测试', HIDDEN]);
		// The reference as a whole is left with nothing: `#REF!` on its own, as the unit tests of the package say.
		expect(await book.cells(SUMMARY, at(2, 0))).toEqual([['=#REF!']]);
		expect([...(await book.export()).keys()].filter((one) => one.startsWith('xl/worksheets/')).length).toBe(4);
		// Deleted with its parts; the parts nothing leads to any more are gone.
		expect([...(await book.export()).keys()].sort()).toEqual([...(await partsOf(new Uint8Array(fixtureBytes('销量.xlsx')))).keys(), 'xl/worksheets/sheet4.xml'].sort());
		// The last sheet shown is neither deleted nor hidden.
		await book.select(SUMMARY, at(0, 0));
		await book.button('隐藏', '工作表').click();
		await expect.poll(async () => (await book.catalog()).find((one) => one.name === SUMMARY)?.visibility).toBe('hidden');
		await book.select('测试', at(0, 0));
		await book.button('隐藏', '工作表').click();
		await expect.poll(async () => (await book.catalog()).find((one) => one.name === '测试')?.visibility).toBe('hidden');
		await expect(book.button('删除', '工作表')).toBeDisabled();
		await expect(book.button('隐藏', '工作表')).toBeDisabled();
		await expect(book.book('deleteSheet', [])).rejects.toThrow('最后一张可见的工作表');
		await expect(book.book('hideSheet', [])).rejects.toThrow('最后一张可见的工作表');
		expect((await book.catalog()).map((one) => one.visibility)).toEqual(['visible', 'hidden', 'hidden', 'hidden']);
	});
});

// The engine's own copy and paste by the keyboard go through the clipboard of the browser, which a page may use only with leave.
test.describe('with the clipboard of the browser', () => {
	test.use({ permissions: ['clipboard-read', 'clipboard-write'] });

	test('X01.2 copying, cutting and pasting by the keyboard; Delete clears; the history of the engine and of the workbook undo and redo', async ({ page }) => {
		const book = new BookPage(page);
		await book.open();
		await book.clickCell(0, 1);
		await page.keyboard.press('Control+C');
		await expect.poll(() => page.evaluate(() => navigator.clipboard.readText())).toBe('华东');
		await book.clickCell(6, 1);
		await page.keyboard.press('Control+V');
		await expect.poll(() => book.cells(DETAIL, at(1, 6))).toEqual([['华东']]);
		await page.keyboard.press('Control+X');
		await expect.poll(() => book.cells(DETAIL, at(1, 6))).toEqual([['']]);
		await book.clickCell(6, 2);
		await page.keyboard.press('Control+V');
		await expect.poll(() => book.cells(DETAIL, at(2, 6))).toEqual([['华东']]);
		await page.keyboard.press('Delete');
		await expect.poll(() => book.cells(DETAIL, at(2, 6))).toEqual([['']]);
		// The engine's history, by its own buttons and by the plugin's, which go on where the engine's ends.
		await book.shadow().locator('[data-testid="xlsx-undo"]').click();
		await expect.poll(() => book.cells(DETAIL, at(2, 6))).toEqual([['华东']]);
		await book.button('重做').click();
		await expect.poll(() => book.cells(DETAIL, at(2, 6))).toEqual([['']]);
		await book.button('撤销').click();
		await expect.poll(() => book.cells(DETAIL, at(2, 6))).toEqual([['华东']]);
		// Before the clearing came the pasting, and before that the cutting.
		await book.button('撤销').click();
		await expect.poll(() => book.cells(DETAIL, at(2, 6))).toEqual([['']]);
		expect(await book.cells(DETAIL, at(1, 6))).toEqual([['']]);
		await book.button('撤销').click();
		await expect.poll(() => book.cells(DETAIL, at(1, 6))).toEqual([['华东']]);
		await expect(book.button('重做')).toBeEnabled();
		await book.button('重做').click();
		await expect.poll(() => book.cells(DETAIL, at(1, 6))).toEqual([['']]);
		// A paste by the keyboard of a block of cells over a cell under a merged one is refused as a whole.
		await book.select(DETAIL, range(1, 0, 1, 2));
		await page.keyboard.press('Control+C');
		await book.select(SUMMARY, range(0, 1, 0, 3));
		await page.keyboard.press('Control+V');
		await page.waitForTimeout(300);
		expect(await book.cells(SUMMARY, range(0, 0, 0, 3))).toEqual([['销售汇总', '', '', '']]);
		// The plugin's history ends where the engine's changes end, and a change in the file follows them.
		await book.select(DETAIL, at(0, 0));
		await book.button('取消冻结首列').click();
		await expect.poll(() => book.book('freezeState')).toEqual({ columns: 0, rows: 1 });
		await book.button('撤销').click();
		await expect.poll(() => book.book('freezeState')).toEqual({ columns: 1, rows: 1 });
		await book.button('重做').click();
		await expect.poll(() => book.book('freezeState')).toEqual({ columns: 0, rows: 1 });
	});

	test('X03.3 a paste by the keyboard over cells whose rule does not allow what is pasted is refused as a whole, and the first cell that would fail is named; what the rule allows is pasted', async ({ page }) => {
		const book = new BookPage(page);
		await book.open();
		await book.select(DETAIL, range(1, 1, 4, 1));
		await book.button('数据验证…').click();
		await dialog(page).locator('input[name="source"]').fill('笔,纸');
		await dialog(page).getByRole('button', { name: '确定' }).click();
		await statusSays(book, 'B2:B5 只能填这些值：笔、纸', 'info');
		// Two regions are copied and pasted over the product of the last two rows: neither is in the list.
		await book.select(DETAIL, range(1, 0, 2, 0), true);
		await page.keyboard.press('Control+C');
		await expect.poll(() => page.evaluate(() => navigator.clipboard.readText())).toContain('华东');
		await book.select(DETAIL, at(3, 1), true);
		await page.keyboard.press('Control+V');
		await statusSays(book, '没有写入：B4 只能是列表里的一个值：笔、纸', 'error');
		expect(await book.cells(DETAIL, range(1, 1, 4, 1))).toEqual([['笔'], ['纸'], ['纸'], ['笔']]);
		// A cut of a cell the rule does not let be left empty is refused the same way.
		await book.select(DETAIL, range(1, 1, 4, 1));
		await book.button('数据验证…').click();
		await dialog(page).locator('input[name="allowBlank"]').uncheck();
		await dialog(page).getByRole('button', { name: '确定' }).click();
		await statusSays(book, 'B2:B5 只能填这些值：笔、纸', 'info');
		await book.clickCell(1, 2);
		await page.keyboard.press('Control+X');
		await statusSays(book, '没有写入：B3 不能留空', 'error');
		expect(await book.cells(DETAIL, at(2, 1))).toEqual([['纸']]);
		// A value the list holds is pasted.
		await book.select(DETAIL, at(1, 1), true);
		await page.keyboard.press('Control+C');
		await book.select(DETAIL, at(3, 1), true);
		await page.keyboard.press('Control+V');
		await expect.poll(() => book.cells(DETAIL, at(3, 1))).toEqual([['笔']]);
	});
});

/** A target of an edit step: a rectangle of the first sheet, by its address. */
const target = (a1: string, sheet = 'sheet:0') => ({ sheetId: sheet, range: { kind: 'a1' as const, a1 } });
const write = (book: BookPage, a1: string, values: unknown[][], sheet = 'sheet:0') => book.book('apply', [[{ op: 'setCellValues', target: target(a1, sheet), values }]]);

test.describe('values, formats and looks (chapter 09, X01.4)', () => {
	test('X01.4 a number, text, a boolean, an error, nothing and a formula are told apart, by what is typed as by what is given', async ({ page }) => {
		const book = new BookPage(page);
		await book.open();
		await book.select(DETAIL, at(7, 0));
		await write(book, 'A8:F9', [
			[{ kind: 'number', value: 42 }, { kind: 'text', value: '文本' }, { kind: 'bool', value: false }, { kind: 'error', value: '#N/A' }, { kind: 'empty' }, { kind: 'text', value: '=1+1' }],
			[{ kind: 'number', value: -3.5 }, { kind: 'number', value: 0 }, { kind: 'bool', value: true }, { kind: 'empty' }, { kind: 'empty' }, { kind: 'empty' }],
		]);
		await book.book('apply', [[{ op: 'setFormulas', target: target('E8'), formulas: [['1/0']] }]]);
		const read = await book.read(DETAIL, range(7, 0, 8, 5));
		expect(read.map((line) => line.map((one) => one.value.kind))).toEqual([
			['number', 'text', 'bool', 'error', 'error', 'text'],
			['number', 'number', 'bool', 'empty', 'empty', 'empty'],
		]);
		expect(read[0]?.map((one) => one.value.value)).toEqual([42, '文本', false, '#N/A', '#DIV/0!', '=1+1']);
		expect(await book.shown(DETAIL, range(7, 0, 8, 5))).toEqual([
			['42', '文本', 'FALSE', '#N/A', '#DIV/0!', '=1+1'],
			['-3.5', '0', 'TRUE', '', '', ''],
		]);
		expect(read[0]?.[4]?.formula).toBe('1/0');
		// What is typed is taken as what it looks like: a number, a text, a boolean with its own spelling.
		const typed = async (column: number, text: string): Promise<{ kind: string; value: unknown; shown: string }> => {
			await book.select(DETAIL, at(9, column), true);
			await page.keyboard.type(text);
			await page.keyboard.press('Enter');
			await expect.poll(async () => (await book.read(DETAIL, at(9, column)))[0]?.[0]?.value.kind).not.toBe('empty');
			const one = (await book.read(DETAIL, at(9, column)))[0]?.[0];
			return { kind: String(one?.value.kind), value: one?.value.value, shown: String(one?.displayText) };
		};
		expect(await typed(0, '42')).toEqual({ kind: 'number', value: 42, shown: '42' });
		expect(await typed(1, 'text')).toEqual({ kind: 'text', value: 'text', shown: 'text' });
		expect(await typed(2, 'TRUE')).toEqual({ kind: 'bool', value: true, shown: 'TRUE' });
		expect(await typed(3, '=A8*2')).toEqual({ kind: 'number', value: 84, shown: '84' });
		expect((await book.read(DETAIL, at(9, 3)))[0]?.[0]?.formula).toBe('A8*2');
	});

	test('X01.4 the dates of 1904 are not those of 1900; formats change how a value shows and not what it is; leading zeros stay only in text', async ({ page }) => {
		const book = new BookPage(page);
		await book.open();
		const dated = async (): Promise<{ shown: string; kept: string | undefined }> => {
			await book.select(DETAIL, at(9, 0));
			await write(book, 'A10', [[{ kind: 'number', value: 45292 }]]);
			await book.select(DETAIL, at(9, 0));
			await book.book('setNumberFormat', [{ type: 'custom', pattern: 'yyyy-mm-dd' }]);
			return { shown: (await book.shown(DETAIL, at(9, 0)))[0]?.[0] ?? '', kept: (await book.part('xl/worksheets/sheet1.xml')).match(/<c r="A10"[^>]*><v>([^<]*)<\/v>/)?.[1] };
		};
		expect(await dated()).toEqual({ shown: '2024-01-01', kept: '45292' });
		// The same number, in a workbook whose dates count from the 4th of January 1904, is four years and a day later.
		await book.load(await dated1904());
		expect(await dated()).toEqual({ shown: '2028-01-02', kept: '45292' });
		expect(await book.part('xl/workbook.xml')).toContain('<workbookPr date1904="1"');
		// A format is a way of showing: the number stays.
		await book.load(new Uint8Array(fixtureBytes('销量.xlsx')));
		await book.select(DETAIL, at(11, 0));
		await write(book, 'A12', [[{ kind: 'number', value: 12.5 }]]);
		const formatted = async (format: unknown): Promise<string> => {
			await book.select(DETAIL, at(11, 0));
			await book.book('setNumberFormat', [format]);
			return (await book.shown(DETAIL, at(11, 0)))[0]?.[0] ?? '';
		};
		expect(await formatted('currency')).toBe('$12.50');
		expect(await formatted('percent')).toBe('1250.00%');
		expect(await formatted('scientific')).toBe('1.25E+01');
		expect(await formatted({ type: 'custom', pattern: '#,##0.00" 元"' })).toBe('12.50 元');
		expect(await formatted({ type: 'custom', pattern: '0' })).toBe('13');
		expect(await formatOf(book, 'A12')).toBe('0');
		expect((await book.read(DETAIL, at(11, 0)))[0]?.[0]?.value).toEqual({ kind: 'number', value: 12.5 });
		expect(await book.part('xl/worksheets/sheet1.xml')).toMatch(/<c r="A12"[^>]*><v>12\.5<\/v>/);
		// Decimal places come and go.
		await book.select(DETAIL, at(11, 1));
		await write(book, 'B12', [[{ kind: 'number', value: 3.14159 }]]);
		await book.select(DETAIL, at(11, 1));
		await book.book('command', ['decimalPlaces', { direction: 'increase' }]);
		await book.book('command', ['decimalPlaces', { direction: 'increase' }]);
		expect(await book.shown(DETAIL, at(11, 1))).toEqual([['3.14']]);
		expect(await formatOf(book, 'B12')).toBe('0.00');
		await book.book('command', ['decimalPlaces', { direction: 'decrease' }]);
		expect(await book.shown(DETAIL, at(11, 1))).toEqual([['3.1']]);
		expect(await formatOf(book, 'B12')).toBe('0.0');
		expect(await book.part('xl/worksheets/sheet1.xml')).toMatch(/<c r="B12"[^>]*><v>3\.14159<\/v>/);
		// A zero at the head is kept only where the cell is text.
		await book.select(DETAIL, at(10, 0), true);
		await page.keyboard.type('001');
		await page.keyboard.press('Enter');
		await expect.poll(async () => (await book.read(DETAIL, at(10, 0)))[0]?.[0]?.value).toEqual({ kind: 'number', value: 1 });
		await book.select(DETAIL, at(10, 1), true);
		await book.button('文本格式').click();
		await expect.poll(() => formatOf(book, 'B11')).toBe('@');
		// The control took the keyboard; the grid has it again.
		await book.select(DETAIL, at(10, 1), true);
		await page.keyboard.type('001');
		await page.keyboard.press('Enter');
		await expect.poll(async () => (await book.read(DETAIL, at(10, 1)))[0]?.[0]?.value).toEqual({ kind: 'text', value: '001' });
		expect(await book.shown(DETAIL, at(10, 1))).toEqual([['001']]);
		expect(await book.cells(DETAIL, range(10, 0, 10, 1))).toEqual([['1', '001']]);
	});

	test("X01.4 borders, alignment, wrapping, colours and fonts are given by the engine's commands and written to the file", async ({ page }) => {
		const book = new BookPage(page);
		await book.open();
		const none = { sides: [], bold: false, italic: false, strike: false, size: 11, font: 'Calibri', color: null, fill: null, align: [], numberFormat: 'General' };
		await book.select(DETAIL, range(1, 0, 2, 1));
		for (const [id, args] of [
			['bold', null],
			['italic', null],
			['strikethrough', null],
			['fontFamily', { family: 'SimSun' }],
			['fontSize', { points: 14 }],
			['textColor', { color: '#ff0000' }],
			['fillColor', { color: '#ffff00' }],
			['borderStyle', { value: 'solid' }],
			['borderColor', { color: '#0000ff' }],
			['borderPreset', { value: 'all' }],
			['horizontalAlignment', { value: 'center' }],
			['verticalAlignment', { value: 'middle' }],
			['textWrapping', { value: 'wrap' }],
		] as const) {
			expect(await book.book('command', [id, args])).toMatchObject({ ok: true });
		}
		const parts = await book.export();
		const look = (a1: string) => lookOf(parts, 'xl/worksheets/sheet1.xml', a1);
		expect(look('A2')).toEqual({ sides: ['left', 'right', 'top', 'bottom'], bold: true, italic: true, strike: true, size: 14, font: 'SimSun', color: '#ff0000', fill: '#ffff00', align: ['center', 'center', 'wrap'], numberFormat: 'General' });
		expect(look('B3')).toEqual(look('A2'));
		expect(look('C2')).toEqual(none);
		// An outer border goes round the rectangle and not through it; one side of it alone goes on that side.
		await book.select(DETAIL, range(1, 2, 2, 3));
		await book.book('command', ['borderPreset', { value: 'outer' }]);
		const outlined = await book.export();
		expect(['C2', 'D2', 'C3', 'D3'].map((a1) => lookOf(outlined, 'xl/worksheets/sheet1.xml', a1).sides)).toEqual([
			['left', 'top'],
			['right', 'top'],
			['left', 'bottom'],
			['right', 'bottom'],
		]);
		await book.book('command', ['borderPreset', { value: 'none' }]);
		const cleared = await book.export();
		expect(['C2', 'D2', 'C3', 'D3'].map((a1) => lookOf(cleared, 'xl/worksheets/sheet1.xml', a1).sides)).toEqual([[], [], [], []]);
		// What was given is taken back by undoing, one thing at a time.
		for (let step = 0; step < 13; step++) await book.button('撤销').click();
		expect(lookOf(await book.export(), 'xl/worksheets/sheet1.xml', 'A2')).toEqual(none);
	});

	test('X01.4 a conditional rule colours the cells whose value meets it, as the grid shows and as the file keeps; clearing takes it away', async ({ page }) => {
		const book = new BookPage(page);
		await book.open();
		// The column holds 20, 15, 20 and 10.
		await book.select(DETAIL, range(1, 6, 1, 6));
		expect(await book.painted(4, 4)).toEqual(['#ffffff', '#ffffff', '#ffffff', '#ffffff']);
		await book.select(DETAIL, range(1, 4, 4, 4));
		await book.button('条件格式…').click();
		const form = dialog(page);
		expect(await form.getByLabel('填充颜色').inputValue()).toBe('#ffd54a');
		await form.getByLabel('条件').selectOption('greaterThan');
		await form.getByLabel('数值').fill('17');
		await form.getByLabel('填充颜色').fill('#ffff00');
		await form.getByRole('button', { name: '确定' }).click();
		expect((await said(book)).text).toBe('条件格式：大于 17');
		expect(await book.book('conditions')).toEqual([{ sqref: 'E2:E5', kind: 'cellIs', operator: 'greaterThan', formulas: ['17'], priority: 1, dxf: '0', fill: '#ffff00' }]);
		const sheet = await book.part('xl/worksheets/sheet1.xml');
		expect(sheet).toContain('<conditionalFormatting sqref="E2:E5"><cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>17</formula></cfRule></conditionalFormatting>');
		expect(await book.part('xl/styles.xml')).toContain('<dxfs count="1"><dxf><fill><patternFill><bgColor rgb="FFFFFF00"/></patternFill></fill></dxf></dxfs>');
		// What the grid paints: the two cells above 17 are yellow, the others are not.
		await book.select(DETAIL, at(8, 6));
		expect(await book.painted(4, 4)).toEqual(['#ffff00', '#ffffff', '#ffff00', '#ffffff']);
		// A rule between two values: the two cells that are 2 and 3 take it.
		await book.select(DETAIL, range(1, 2, 4, 2));
		await book.button('条件格式…').click();
		await form.getByLabel('条件').selectOption('between');
		await form.getByLabel('数值').fill('2');
		await form.getByLabel('上限（只在“介于”和“不介于”时用）').fill('3');
		await form.getByLabel('填充颜色').fill('#c6efce');
		await form.getByRole('button', { name: '确定' }).click();
		expect((await said(book)).text).toBe('条件格式：介于 2 到 3');
		await book.select(DETAIL, at(8, 6));
		expect(await book.painted(2, 4)).toEqual(['#c6efce', '#c6efce', '#ffffff', '#ffffff']);
		// Changed values are coloured by the rule as they change.
		await book.select(DETAIL, at(4, 4));
		await write(book, 'E5', [[{ kind: 'number', value: 18 }]]);
		await book.select(DETAIL, at(8, 6));
		expect(await book.painted(4, 4)).toEqual(['#ffff00', '#ffffff', '#ffff00', '#ffff00']);
		// Clearing takes away the rules that name the cells selected, and only those.
		await book.select(DETAIL, range(1, 4, 4, 4));
		await book.button('清除条件格式').click();
		expect((await said(book)).text).toBe('去掉了 1 处条件格式');
		expect(await book.book('conditions')).toEqual([{ sqref: 'C2:C5', kind: 'cellIs', operator: 'between', formulas: ['2', '3'], priority: 2, dxf: '1', fill: '#c6efce' }]);
		await book.select(DETAIL, at(8, 6));
		expect(await book.painted(4, 4)).toEqual(['#ffffff', '#ffffff', '#ffffff', '#ffffff']);
		expect(await book.painted(2, 4)).toEqual(['#c6efce', '#c6efce', '#ffffff', '#ffffff']);
		await book.select(DETAIL, range(1, 2, 4, 2));
		await book.button('清除条件格式').click();
		expect(await book.book('conditions')).toEqual([]);
		expect(await book.part('xl/worksheets/sheet1.xml')).not.toContain('conditionalFormatting');
		expect(await book.part('xl/styles.xml')).not.toContain('<dxfs count="2"/>');
		await book.select(DETAIL, range(1, 6, 1, 6));
		await book.button('清除条件格式').click();
		expect((await said(book)).text).toBe('选中的单元格没有条件格式');
	});
});

test.describe('acceptance, protection and phones (chapter 09, X01.5)', () => {
	test('X01.5 a sheet is added, named "测试" and moved; rows and columns inserted in it are undone; opened again, the merged title, the sheet it opens at, the frozen row and how an amount shows are as they were', async ({ page }) => {
		const book = new BookPage(page);
		await book.open();
		await book.select(DETAIL, at(0, 0));
		await book.button('插入', '工作表').click();
		await expect.poll(() => book.sheetNames()).toEqual([DETAIL, 'Sheet1', SUMMARY, HIDDEN]);
		await book.button('重命名', '工作表').click();
		await dialog(page).getByLabel('新的名称（最多 31 个字符）').fill('测试');
		await dialog(page).getByRole('button', { name: '确定' }).click();
		await expect.poll(() => book.sheetNames()).toEqual([DETAIL, '测试', SUMMARY, HIDDEN]);
		// Moved to the left and to the right.
		await book.select('测试', at(0, 0));
		await book.button('◀', '工作表').click();
		await expect.poll(() => book.sheetNames()).toEqual(['测试', DETAIL, SUMMARY, HIDDEN]);
		await book.button('▶', '工作表').click();
		await expect.poll(() => book.sheetNames()).toEqual([DETAIL, '测试', SUMMARY, HIDDEN]);
		// A merged title, an amount with a formula under a currency format, and the first row frozen.
		// Typed into the formula bar, which takes any characters; the cell selected gets it.
		const typed = async (column: number, row: number, text: string): Promise<void> => {
			await book.clickCell(column, row);
			const formula = book.shadow().locator('[data-testid="xlsx-formula-input"]');
			await formula.fill(text);
			await formula.press('Enter');
		};
		await typed(0, 0, '合计');
		await typed(1, 1, '=SUM(明细!E2:E5)');
		await expect.poll(() => book.shown('测试', at(1, 1))).toEqual([['65']]);
		await expect.poll(() => book.cells('测试', at(0, 0))).toEqual([['合计']]);
		await book.select('测试', range(0, 0, 0, 1));
		await book.button('合并单元格').click();
		expect(await book.book('merges')).toEqual(['A1:B1']);
		await book.select('测试', at(1, 1));
		await book.book('setNumberFormat', [{ type: 'custom', pattern: '#,##0.00' }]);
		expect(await book.shown('测试', at(1, 1))).toEqual([['65.00']]);
		await book.button('冻结首行').click();
		expect(await book.book('freezeState')).toEqual({ columns: 0, rows: 1 });
		// A column before the amount and a row above the title; then both undone.
		await book.select('测试', at(1, 1));
		await book.button('← 左侧插入列').click();
		await expect.poll(() => book.cells('测试', range(0, 0, 1, 2))).toEqual([['合计', '', ''], ['', '', '=SUM(明细!E2:E5)']]);
		await book.select('测试', at(0, 0));
		await book.button('↑ 上方插入行').click();
		await expect.poll(() => book.cells('测试', range(0, 0, 2, 2))).toEqual([['', '', ''], ['合计', '', ''], ['', '', '=SUM(明细!E2:E5)']]);
		await book.button('撤销').click();
		await expect.poll(() => book.cells('测试', range(0, 0, 1, 2))).toEqual([['合计', '', ''], ['', '', '=SUM(明细!E2:E5)']]);
		await book.button('撤销').click();
		await expect.poll(() => book.cells('测试', range(0, 0, 1, 2))).toEqual([['合计', '', ''], ['', '=SUM(明细!E2:E5)', '']]);
		// What is read of the file is read again after the editor has it; it is asked until it says the same.
		await expect.poll(() => book.book('merges')).toEqual(['A1:B1']);
		expect(await book.book('freezeState')).toEqual({ columns: 0, rows: 1 });
		// Closed and opened again: where it opens, what is merged, frozen and how the amount shows.
		const saved = await book.bytes();
		await book.load(saved);
		expect(await book.sheetNames()).toEqual([DETAIL, '测试', SUMMARY, HIDDEN]);
		await expect.poll(() => book.selection()).toEqual(['测试', 0, 0, 0, 0]);
		expect(await book.book('merges')).toEqual(['A1:B1']);
		expect(await book.book('freezeState')).toEqual({ columns: 0, rows: 1 });
		expect(await book.cells('测试', range(0, 0, 1, 1))).toEqual([['合计', ''], ['', '=SUM(明细!E2:E5)']]);
		expect(await book.shown('测试', at(1, 1))).toEqual([['65.00']]);
		expect(await formatOf(book, 'B2', 1)).toBe('#,##0.00');
		expect(await book.shadow().locator('[data-testid="xlsx-sheet-tabs"] [role="tab"]').evaluateAll((ones) => ones.filter((one) => one.getAttribute('aria-selected') === 'true').map((one) => one.textContent))).toEqual(['测试']);
		const parts = await book.export();
		expect(textOf(parts, 'xl/workbook.xml')).toMatch(/<workbookView[^>]*activeTab="1"/);
		expect(textOf(parts, 'xl/worksheets/sheet4.xml')).toMatch(/<sheetView[^>]*tabSelected="1"/);
		expect(textOf(parts, 'xl/worksheets/sheet4.xml')).toContain('<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>');
		expect(textOf(parts, 'xl/worksheets/sheet4.xml')).toContain('<mergeCells count="1"><mergeCell ref="A1:B1"/></mergeCells>');
		expect(textOf(parts, 'xl/worksheets/sheet4.xml')).toMatch(/<c r="B2" s="\d+"><f>SUM\(明细!E2:E5\)<\/f><v>65<\/v><\/c>/);
		expect(textOf(parts, 'xl/styles.xml')).toMatch(/<numFmt numFmtId="\d+" formatCode="#,##0\.00"\/>/);
	});

	test('X01.3 a sheet with a picture and a chart on it is copied with them, each with relationships of its own, and what the chart plots follows a new name', async ({ page }) => {
		const book = new BookPage(page);
		await book.open({ bytes: await withDrawing() });
		expect(await book.problems()).toEqual(['', '']);
		await book.select(DETAIL, at(0, 0));
		await book.button('复制', '工作表').click();
		await expect.poll(() => book.sheetNames()).toEqual([DETAIL, '明细 副本', SUMMARY, HIDDEN]);
		const saved = await book.export();
		expect([...saved.keys()].filter((one) => /^xl\/(drawings|charts)\//.test(one)).sort()).toEqual([
			'xl/charts/chart1.xml',
			'xl/charts/chart2.xml',
			'xl/drawings/_rels/drawing1.xml.rels',
			'xl/drawings/_rels/drawing2.xml.rels',
			'xl/drawings/drawing1.xml',
			'xl/drawings/drawing2.xml',
		]);
		const flat = (parts: Map<string, Uint8Array>, name: string): string => textOf(parts, name).replace(/\n/g, '');
		expect(flat(saved, 'xl/worksheets/sheet1.xml')).toMatch(/<drawing r:id="[^"]+"\/>/);
		expect(flat(saved, 'xl/worksheets/sheet4.xml')).toMatch(/<drawing r:id="[^"]+"\/>/);
		expect(flat(saved, 'xl/worksheets/_rels/sheet1.xml.rels')).toContain('Target="../drawings/drawing1.xml"');
		expect(flat(saved, 'xl/worksheets/_rels/sheet4.xml.rels')).toContain('Target="../drawings/drawing2.xml"');
		// Each drawing leads to a chart and to the picture, by names of its own.
		const images = (rels: string): string[] => [...rels.matchAll(/relationships\/image" Target="([^"]+)"/g)].map((one) => one[1] ?? '');
		expect(flat(saved, 'xl/drawings/_rels/drawing1.xml.rels')).toContain('Target="../charts/chart1.xml"');
		expect(flat(saved, 'xl/drawings/_rels/drawing2.xml.rels')).toContain('Target="../charts/chart2.xml"');
		for (const drawing of ['drawing1', 'drawing2']) {
			const targets = images(flat(saved, `xl/drawings/_rels/${drawing}.xml.rels`));
			expect(targets).toHaveLength(1);
			expect(sameBytes(saved.get(`xl/${targets[0]?.replace('../', '') ?? ''}`), picture([200, 40, 40])), drawing).toBe(true);
			expect(flat(saved, `xl/drawings/${drawing}.xml`)).toContain('<a:blip r:embed="rId2"/>');
		}
		// The copy's chart plots the copy's cells; the original's still the original's.
		expect(textOf(saved, 'xl/charts/chart2.xml')).toContain("<c:f>'明细 副本'!$A$2:$A$5</c:f>");
		expect(textOf(saved, 'xl/charts/chart1.xml')).toContain('<c:f>明细!$A$2:$A$5</c:f>');
		await book.book('renameSheet', ['数据']);
		const renamed = await book.export();
		expect(textOf(renamed, 'xl/charts/chart2.xml')).toContain('<c:f>数据!$A$2:$A$5</c:f>');
		expect(textOf(renamed, 'xl/charts/chart1.xml')).toContain('<c:f>明细!$A$2:$A$5</c:f>');
	});

	test('X01.2 a cell that may not be written is left as it was, and why is said: on a protected sheet, and where one formula fills several cells', async ({ page }) => {
		const book = new BookPage(page);
		await book.open({ bytes: await protectedSample() });
		expect((await book.catalog()).map((one) => [one.name, one.editable])).toEqual([[DETAIL, true], [SUMMARY, false], [HIDDEN, true]]);
		await book.select(SUMMARY, at(1, 1));
		await expect.poll(async () => (await book.said()).text).toContain('这张工作表受保护');
		const editor = book.shadow().locator('[data-testid="xlsx-cell-editor"]');
		for (const open of [() => book.clickCell(1, 1), () => book.doubleClickCell(1, 1)]) {
			await open();
			await page.keyboard.type('9');
			await page.keyboard.press('Enter');
			await page.waitForTimeout(150);
			await expect(editor).toHaveCount(0);
		}
		expect(await book.cells(SUMMARY, range(0, 0, 1, 2))).toEqual([['销售汇总', '', ''], ['', '=SUM(明细!E2:E5)', '']]);
		// Nothing of what changes a sheet protected from changes is done, and each says why.
		const refused = (run: () => Promise<unknown>): Promise<void> => expect(run()).rejects.toThrow(/受保护|不能写入/);
		await book.select(SUMMARY, at(2, 0));
		await refused(() => book.book('insertRows', ['above']));
		await refused(() => book.book('deleteColumns', []));
		await refused(() => book.book('setColumnWidth', [20]));
		await refused(() => book.book('setRowHeight', [30]));
		await refused(() => book.book('freeze', ['rows']));
		await refused(() => book.book('addCondition', [{ comparison: 'greaterThan', values: [1], fill: '#ffff00' }]));
		await book.select(SUMMARY, range(2, 0, 2, 1));
		await refused(() => book.book('merge', []));
		await book.select(SUMMARY, range(2, 0, 2, 1));
		await refused(() => book.book('clear', []));
		await book.book('copy', []);
		await book.select(SUMMARY, at(3, 0));
		await refused(() => book.book('paste', []));
		await refused(() => write(book, 'B4', [[{ kind: 'number', value: 1 }]], 'sheet:1'));
		// The editor still answers after all that.
		expect(await book.cells(SUMMARY, range(0, 0, 3, 2))).toEqual([['销售汇总', '', ''], ['', '=SUM(明细!E2:E5)', ''], ['', '', ''], ['', '', '']]);
		expect(await book.book('freezeState')).toEqual({ columns: 0, rows: 0 });
		// What is of the workbook rather than of the sheet is still done.
		await book.book('renameSheet', ['汇总二']);
		expect(await book.sheetNames()).toEqual([DETAIL, '汇总二', HIDDEN]);
		// One formula filling three cells: no cell of it is written alone, and all of them may be cleared together.
		await book.load(await withArray());
		expect(await book.cells(DETAIL, range(7, 6, 9, 7))).toEqual([['3', '=G8:G10*2'], ['5', '10'], ['7', '14']]);
		await book.select(DETAIL, at(8, 7));
		await expect.poll(async () => (await book.said()).text).toContain('数组公式');
		await book.clickCell(7, 8);
		await page.keyboard.type('x');
		await page.keyboard.press('Enter');
		await expect(editor).toHaveCount(0);
		expect(await book.cells(DETAIL, at(8, 7))).toEqual([['10']]);
		await book.clickCell(7, 7);
		await page.keyboard.type('9');
		await page.keyboard.press('Enter');
		await expect(editor).toHaveCount(0);
		expect(await book.cells(DETAIL, range(7, 7, 9, 7))).toEqual([['=G8:G10*2'], ['10'], ['14']]);
		await book.select(DETAIL, range(7, 7, 9, 7));
		await page.keyboard.press('Delete');
		await expect.poll(() => book.cells(DETAIL, range(7, 7, 9, 7))).toEqual([[''], [''], ['']]);
		expect(await book.cells(DETAIL, at(0, 0))).toEqual([['地区']]);
	});

	test('a workbook shown read-only is changed by nothing, and every way of changing it says so', async ({ page }) => {
		const book = new BookPage(page);
		await book.open({ readOnly: true });
		expect(await book.sheetNames()).toEqual([DETAIL, SUMMARY, HIDDEN]);
		expect(await book.cells(DETAIL, range(0, 0, 1, 4))).toEqual([
			['地区', '产品', '数量', '单价', '金额'],
			['华东', '笔', '2', '10', '=C2*D2'],
		]);
		await expect(book.tools().locator('button')).toHaveCount(0);
		await book.clickCell(0, 6);
		await page.keyboard.type('7');
		await page.keyboard.press('Enter');
		await expect(book.shadow().locator('[data-testid="xlsx-cell-editor"]')).toHaveCount(0);
		expect(await book.cells(DETAIL, at(6, 0))).toEqual([['']]);
		for (const run of [
			() => write(book, 'A7', [[{ kind: 'number', value: 7 }]]),
			() => book.book('insertRows', ['above']),
			() => book.book('insertSheet', []),
			() => book.book('renameSheet', ['别的名字']),
			() => book.book('deleteSheet', []),
			() => book.book('setColumnWidth', [20]),
			() => book.book('freeze', ['none']),
			() => book.book('addCondition', [{ comparison: 'greaterThan', values: [1], fill: '#ffff00' }]),
			() => book.book('defineName', ['名称', '明细!A1']),
			() => book.book('clear', []),
			() => book.book('command', ['bold', null]),
			() => book.book('undo', []),
			() => book.book('redo', []),
		]) {
			await expect(run()).rejects.toThrow('只读');
		}
		expect(await book.sheetNames()).toEqual([DETAIL, SUMMARY, HIDDEN]);
		// Read-only, the plugin offers no way of saving; the engine's own file is the one it was given.
		const saved = await partsOf(toBytes(Object.values(await book.engine<Record<string, number>>('save', []))));
		const source = await partsOf(new Uint8Array(fixtureBytes('销量.xlsx')));
		for (const [name, bytes] of source) expect(sameBytes(bytes, saved.get(name)), name).toBe(true);
	});
});

/** What the file writes of a cell: its formula, if one, and its result; entities are read as the characters they stand for. A text kept in the cell is its result. */
function filed(parts: Map<string, Uint8Array>, part: string, a1: string): { formula: string | null; value: string | null; type: string | null } {
	const whole = textOf(parts, part).match(new RegExp(`<c r="${a1}"(?: [^>]*)?>.*?</c>`))?.[0] ?? '';
	const plain = (one: string | undefined): string | null => (one === undefined ? null : one.replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&lt;/g, '<').replace(/&amp;/g, '&'));
	const type = whole.match(/ t="([^"]+)"/)?.[1] ?? null;
	const value = type === 'inlineStr' ? plain(whole.match(/<t[^>]*>(.*?)<\/t>/)?.[1]) : plain(whole.match(/<v>(.*?)<\/v>/)?.[1]);
	return { formula: plain(whole.match(/<f[^>]*>(.*?)<\/f>/)?.[1]), value, type };
}

/** The literal values of a column of a sheet as the file writes them, a shared string by its text; what a formula shows is not among them. */
function literals(parts: Map<string, Uint8Array>, part: string, column: string, rows: number[]): (string | number | null)[] {
	const strings = [...Array.from(textOf(parts, 'xl/sharedStrings.xml').matchAll(/<si>(.*?)<\/si>/gs))].map((one) => (one[1] ?? '').replace(/<[^>]+>/g, ''));
	return rows.map((row) => {
		const one = filed(parts, part, `${column}${row}`);
		if (one.formula !== null || one.value === null) return null;
		return one.type === 's' ? (strings[Number(one.value)] ?? '') : one.type === null || one.type === 'n' ? Number(one.value) : one.value;
	});
}

/** Figures worked out from the literal values alone, apart from the engine: each row's amount, the total, and the total of each region. */
function workedOut(parts: Map<string, Uint8Array>, first: number, last: number): { amounts: number[]; total: number; regions: Record<string, number> } {
	const regions = literals(parts, 'xl/worksheets/sheet1.xml', 'A', Array.from({ length: last - first + 1 }, (_, n) => first + n));
	const quantities = literals(parts, 'xl/worksheets/sheet1.xml', 'C', Array.from({ length: last - first + 1 }, (_, n) => first + n));
	const prices = literals(parts, 'xl/worksheets/sheet1.xml', 'D', Array.from({ length: last - first + 1 }, (_, n) => first + n));
	const amounts = quantities.map((one, n) => (typeof one === 'number' ? one * Number(prices[n]) : 0));
	const total = amounts.reduce((sum, one) => sum + one, 0);
	const byRegion: Record<string, number> = {};
	regions.forEach((region, n) => (byRegion[String(region)] = (byRegion[String(region)] ?? 0) + (amounts[n] ?? 0)));
	return { amounts, total, regions: byRegion };
}

test.describe('formulas and what depends on them (chapter 09, X02)', () => {
	test('X02.1 a formula typed with its = goes into the file without it and what depends on it follows; the receipt says what moved; what the engine refuses is said and changes nothing', async ({ page }) => {
		const book = new BookPage(page);
		await book.open();
		const formula = book.shadow().locator('[data-testid="xlsx-formula-input"]');
		// The handbook's batch, as one: C2 is 4 and E2 is C2*D2. The receipt names the cells that moved, and the sheets they are on.
		expect(await book.book('apply', [[{ op: 'setCellInputs', target: target('C2'), inputs: [['4']] }, { op: 'setFormulas', target: target('E2'), formulas: [['C2*D2']] }]])).toEqual({
			applied: true,
			changed: ['明细!E2', '汇总!B2'],
			sheets: ['明细', '汇总'],
		});
		expect(await book.shown(DETAIL, at(1, 4))).toEqual([['40']]);
		expect(await book.cells(SUMMARY, at(1, 1))).toEqual([['=SUM(明细!E2:E5)']]);
		expect(await book.shown(SUMMARY, at(1, 1))).toEqual([['85']]);
		expect(await book.book('calculationState')).toEqual({ cycle: [], limited: [], uncomputed: [], exhausted: false, unrefreshed: false });
		// Typed in the formula bar with its =: the cell keeps the formula without it, and shows its result.
		await book.select(DETAIL, at(1, 5));
		await formula.fill('=E2/4');
		await formula.press('Enter');
		await expect.poll(() => book.cells(DETAIL, at(1, 5))).toEqual([['=E2/4']]);
		expect(await book.shown(DETAIL, at(1, 5))).toEqual([['10']]);
		expect(filed(await book.export(), 'xl/worksheets/sheet1.xml', 'F2')).toEqual({ formula: 'E2/4', value: '10', type: null });
		// What the engine refuses — a formula that does not parse — is said, writes nothing, and leaves the selection where it was.
		await book.select(DETAIL, at(2, 5));
		await expect(book.book('apply', [[{ op: 'setFormulas', target: target('F3'), formulas: [['SUM(']] }]])).rejects.toThrow('修改的内容无效');
		expect(await book.cells(DETAIL, at(2, 5))).toEqual([['']]);
		expect(await book.selection()).toEqual([DETAIL, 2, 5, 2, 5]);
		// A batch read against a version the workbook has moved on from is refused with that reason, and is not made again elsewhere.
		const stale = await book.engine<{ ok: boolean; failure?: { code: string } }>('applyEdits', [
			{ expectVersion: 'a-version-the-workbook-has-left', source: 'host', history: 'separate', steps: [{ op: 'setCellInputs', target: target('F4'), inputs: [['7']] }] },
		]);
		expect([stale.ok, stale.failure?.code]).toEqual([false, 'stale-version']);
		expect(await book.cells(DETAIL, at(3, 5))).toEqual([['']]);
	});

	test('X02.4 references follow the structure: a fill and a paste move relative and mixed references each as they should and leave absolute ones, quoted names and string constants; a deleted reference is an error, and the chain of calculation is not left stale', async ({ page }) => {
		const book = new BookPage(page);
		await book.open();
		const formula = book.shadow().locator('[data-testid="xlsx-formula-input"]');
		// A sheet whose name has a space in it is quoted wherever it is named.
		const NAMED = '销售 明细';
		await book.book('renameSheet', [NAMED]);
		expect(await book.cells(SUMMARY, at(1, 1))).toEqual([["=SUM('销售 明细'!E2:E5)"]]);
		await book.select(NAMED, at(1, 5));
		await formula.fill('=C2*$D$2');
		await formula.press('Enter');
		await expect.poll(() => book.cells(NAMED, at(1, 5))).toEqual([['=C2*$D$2']]);
		// Filled down one row: the relative reference moves, the absolute one stays.
		await book.select(NAMED, at(1, 5));
		const handle = await book.box('[data-testid="xlsx-fill-handle"]');
		const below = await book.middle(5, 2);
		await book.drag({ x: handle.x + handle.width / 2, y: handle.y + handle.height / 2 }, { x: below.x, y: below.y + 6 });
		await expect.poll(() => book.cells(NAMED, at(2, 5))).toEqual([['=C3*$D$2']]);
		// Copied and pasted a row down and a column across: as far as it went.
		await book.select(NAMED, at(1, 5));
		await book.book('copy', []);
		await book.select(NAMED, at(2, 6));
		await book.book('paste', []);
		expect(await book.cells(NAMED, at(2, 6))).toEqual([['=D3*$D$2']]);
		// Mixed references move each its own way; a string constant, and a sheet's name in quotes, are not references to move.
		await book.book('apply', [[{ op: 'setFormulas', target: target('H3', 'sheet:0'), formulas: [['"C2*&A1"&\'销售 明细\'!B2+$D4+D$4']] }]]);
		await book.select(NAMED, at(2, 7));
		await book.book('copy', []);
		await book.select(NAMED, at(3, 8));
		await book.book('paste', []);
		expect(await book.cells(NAMED, at(3, 8))).toEqual([["=\"C2*&A1\"&'销售 明细'!C3+$D5+E$4"]]);
		// The rows the summary adds are deleted: its formula is left with a real error, not with a zero, and the file says so.
		await book.select(NAMED, range(1, 0, 4, 4));
		await book.button('删除行', '行和列').click();
		await expect.poll(() => book.cells(SUMMARY, at(1, 1))).toEqual([['=SUM(#REF!)']]);
		expect(await book.shown(SUMMARY, at(1, 1))).toEqual([['#REF!']]);
		const saved = await book.export();
		expect(filed(saved, 'xl/worksheets/sheet2.xml', 'B2')).toEqual({ formula: 'SUM(#REF!)', value: '#REF!', type: 'e' });
		// The chain of calculation names cells that moved: it is dropped, and the file says it is to be calculated when it opens.
		expect(saved.has('xl/calcChain.xml')).toBe(false);
		expect(textOf(saved, 'xl/workbook.xml')).toMatch(/<calcPr[^>]*fullCalcOnLoad="1"/);
	});

	test('X02.5 the handbook figures — C2 is 4, so E2 is 40, the total 85, 华东 60 and 华北 25; a row added makes 105 — as shown, as the file keeps the formulas and their results, and as worked out apart from the engine', async ({ page }) => {
		const book = new BookPage(page);
		await book.open();
		await book.book('apply', [[{ op: 'setCellInputs', target: target('C2'), inputs: [['4']] }]]);
		await book.book('apply', [
			[
				{
					op: 'setFormulas',
					target: target('B4:B5', 'sheet:1'),
					formulas: [
						['SUMIF(明细!A2:A5,"华东",明细!E2:E5)'],
						['SUMIF(明细!A2:A5,"华北",明细!E2:E5)'],
					],
				},
			],
		]);
		expect(await book.shown(SUMMARY, range(1, 1, 4, 1))).toEqual([['85'], [''], ['60'], ['25']]);
		// A row added above the last one takes every range over the data in; the formulas of the rows below move with them.
		await book.select(DETAIL, range(4, 0, 4, 4));
		await book.button('↑ 上方插入行', '行和列').click();
		await write(book, 'A5:D5', [[{ kind: 'text', value: '华南' }, { kind: 'text', value: '笔' }, { kind: 'number', value: 2 }, { kind: 'number', value: 10 }]]);
		await book.book('apply', [[{ op: 'setFormulas', target: target('E5'), formulas: [['C5*D5']] }]]);
		await book.book('apply', [[{ op: 'setFormulas', target: target('B6', 'sheet:1'), formulas: [['SUMIF(明细!A2:A6,"华南",明细!E2:E6)']] }]]);
		expect(await book.shown(DETAIL, range(1, 0, 5, 4))).toEqual([
			['华东', '笔', '4', '10', '40'],
			['华北', '纸', '3', '5', '15'],
			['华东', '纸', '4', '5', '20'],
			['华南', '笔', '2', '10', '20'],
			['华北', '笔', '1', '10', '10'],
		]);
		expect(await book.shown(SUMMARY, range(1, 1, 5, 1))).toEqual([['105'], [''], ['60'], ['25'], ['20']]);
		// The file keeps every formula and its result; the ranges grew and the formulas of the rows moved.
		const saved = await book.export();
		const detail = 'xl/worksheets/sheet1.xml';
		const summary = 'xl/worksheets/sheet2.xml';
		expect([filed(saved, detail, 'E2'), filed(saved, detail, 'E6')]).toEqual([
			{ formula: 'C2*D2', value: '40', type: null },
			{ formula: 'C6*D6', value: '10', type: null },
		]);
		expect(filed(saved, summary, 'B2')).toEqual({ formula: 'SUM(明细!E2:E6)', value: '105', type: null });
		expect([filed(saved, summary, 'B4')?.formula, filed(saved, summary, 'B5')?.formula]).toEqual(['SUMIF(明细!A2:A6,"华东",明细!E2:E6)', 'SUMIF(明细!A2:A6,"华北",明细!E2:E6)']);
		// Worked out from the literal quantities and prices the file writes, apart from the engine: each amount, the total, and each region's.
		const own = workedOut(saved, 2, 6);
		expect(own.amounts).toEqual([40, 15, 20, 20, 10]);
		expect([own.total, own.regions]).toEqual([105, { 华东: 60, 华北: 25, 华南: 20 }]);
		expect(own.amounts.map((one, n) => filed(saved, detail, `E${n + 2}`)?.value)).toEqual(['40', '15', '20', '20', '10']);
		for (const [row, region] of [['4', '华东'], ['5', '华北'], ['6', '华南']] as const) expect(filed(saved, summary, `B${row}`)?.value).toBe(String(own.regions[region]));
	});

	test('X02.5 what a workbook is asked to compute — arithmetic, SUM, AVERAGE, IF, COUNTIF, SUMIF, two lookups, another sheet, and a division by zero — as shown and as the file keeps it, against figures apart from the engine', async ({ page }) => {
		const book = new BookPage(page);
		await book.open();
		await book.book('apply', [
			[
				{
					op: 'setFormulas',
					target: target('H2:H10'),
					formulas: [
						['C2*D2+1'],
						['SUM(E2:E5)'],
						['AVERAGE(C2:C5)'],
						['IF(C2>1,"多","少")'],
						['COUNTIF(A2:A5,"华东")'],
						['SUMIF(A2:A5,"华北",E2:E5)'],
						['VLOOKUP("纸",B2:E5,4,FALSE)'],
						['INDEX(E2:E5,MATCH("纸",B2:B5,0))'],
						['汇总!B2*2'],
					],
				},
				{ op: 'setFormulas', target: target('H11'), formulas: [['1/0']] },
			],
		]);
		// Quantities 2, 3, 4, 1: their mean is 2.5. 华东 is on rows 2 and 4; 华北 on 3 and 5, amounts 15 and 10. 纸 is on row 3, amount 15.
		const shown = ['21', '65', '2.5', '多', '2', '25', '15', '15', '130', '#DIV/0!'];
		expect((await book.shown(DETAIL, range(1, 7, 10, 7))).map((line) => line[0])).toEqual(shown);
		// A formula's own error is a value the cell shows; it is not a formula left uncomputed.
		expect(await book.book('calculationState')).toEqual({ cycle: [], limited: [], uncomputed: [], exhausted: false, unrefreshed: false });
		const saved = await book.export();
		const kept = (a1: string): unknown => filed(saved, 'xl/worksheets/sheet1.xml', a1);
		expect([kept('H2'), kept('H5'), kept('H11')]).toEqual([
			{ formula: 'C2*D2+1', value: '21', type: null },
			{ formula: 'IF(C2>1,"多","少")', value: '多', type: 'str' },
			{ formula: '1/0', value: '#DIV/0!', type: 'e' },
		]);
		expect((await book.cells(DETAIL, range(1, 7, 10, 7))).map((line) => line[0])).toEqual([
			'=C2*D2+1',
			'=SUM(E2:E5)',
			'=AVERAGE(C2:C5)',
			'=IF(C2>1,"多","少")',
			'=COUNTIF(A2:A5,"华东")',
			'=SUMIF(A2:A5,"华北",E2:E5)',
			'=VLOOKUP("纸",B2:E5,4,FALSE)',
			'=INDEX(E2:E5,MATCH("纸",B2:B5,0))',
			'=汇总!B2*2',
			'=1/0',
		]);
	});

	test("X02.3 a circle of references ends and its cells are named; a function the engine does not know, and external data, are not run and keep what the file stored; each is said apart from the others and from a formula's own error", async ({ page }) => {
		const book = new BookPage(page);
		const asked: string[] = [];
		page.on('request', (request) => {
			if (!request.url().startsWith('http://127.0.0.1:4173/') && !request.url().startsWith('blob:')) asked.push(request.url());
		});
		await book.open({ bytes: await withUncomputable() });
		// A circle typed in the grid: the engine stops at it and gives its cells 0; a moment after, the plugin has read where the circle is.
		await book.select(DETAIL, at(19, 7), true);
		await page.keyboard.type('=H21+1');
		await page.keyboard.press('Enter');
		await book.select(DETAIL, at(20, 7), true);
		await page.keyboard.type('=H20+1');
		await page.keyboard.press('Enter');
		await expect.poll(() => book.cells(DETAIL, range(19, 7, 20, 7))).toEqual([['=H21+1'], ['=H20+1']]);
		await expect.poll(async () => (await book.book<Calculation>('calculationState')).cycle).toEqual(['明细!H20', '明细!H21']);
		expect(await book.shown(DETAIL, range(19, 7, 20, 7))).toEqual([['0'], ['0']]);
		// On a cell of the circle, why its result is what it is.
		await book.select(DETAIL, at(20, 7));
		await expect.poll(async () => (await book.said()).text).toContain('循环引用：明细!H20、明细!H21');
		expect((await book.said()).tone).toBe('warning');
		// What the file came with: a function the engine does not know, and two that reach outside. Nothing was asked of the network.
		const state = await book.book<Calculation>('calculationState');
		expect(state.uncomputed).toEqual([
			{ address: '明细!H22', functions: ['FOO'] },
			{ address: '明细!H23', functions: ['WEBSERVICE'] },
			{ address: '明细!H24', functions: ['RTD'] },
		]);
		expect(state.limited).toEqual([]);
		expect(await book.shown(DETAIL, range(21, 7, 23, 7))).toEqual([['#NAME?'], ['old'], ['']]);
		const kept = (await book.cells(DETAIL, range(21, 7, 23, 7))).map((line) => line[0]);
		expect(kept[0]).toBe('=FOO(1)');
		// A function newer than the file format may be written with the marker of the future before its name, as Excel writes it.
		expect(kept[1]).toMatch(/^=(_xlfn\.)?WEBSERVICE\("http:\/\/example\.invalid\/"\)$/);
		expect(kept[2]).toBe('=RTD("x","y","z")');
		await book.select(DETAIL, at(21, 7));
		await expect.poll(async () => (await book.said()).text).toContain('这个公式无法计算（FOO）');
		expect((await book.said()).text).toContain('外部数据和脚本函数不会运行');
		await book.select(DETAIL, at(22, 7));
		await expect.poll(async () => (await book.said()).text).toContain('这个公式无法计算（WEBSERVICE）');
		expect(await book.book('calculationSummary')).toBe(
			'循环引用 2 处：明细!H20、明细!H21（按 0 计算）；3 个公式无法计算，保留原有结果：明细!H22（FOO）、明细!H23（WEBSERVICE）、明细!H24（RTD）',
		);
		expect(asked).toEqual([]);
	});

	test('X02.2 “全部重算” recalculates the workbook in a thread apart from the editor, which ends with its work; what is typed is taken first, the selection stays, and what the user did before is still one step to undo', async ({ page }) => {
		const book = new BookPage(page);
		// Every thread the page makes is counted, and every one ended.
		await page.addInitScript(() => {
			const stats = { created: 0, terminated: 0 };
			(window as unknown as { __workerStats: typeof stats }).__workerStats = stats;
			const Original = window.Worker;
			window.Worker = class extends Original {
				constructor(url: string | URL, options?: WorkerOptions) {
					super(url, options);
					stats.created += 1;
				}
				terminate(): void {
					stats.terminated += 1;
					super.terminate();
				}
			};
		});
		await book.open();
		const stats = (): Promise<{ created: number; terminated: number }> => page.evaluate(() => (window as unknown as { __workerStats: { created: number; terminated: number } }).__workerStats);
		const before = await stats();
		expect(await book.book('canRecalculate', [])).toBe(true);
		await book.button('全部重算', '公式').click();
		await expect.poll(async () => (await said(book)).text).toBe('已重算全部公式，每个公式都有结果');
		const after = await stats();
		expect([after.created - before.created, after.terminated - before.terminated]).toEqual([1, 1]);
		// The figures are still right, and the selection is where it was.
		expect(await book.shown(DETAIL, at(1, 4))).toEqual([['20']]);
		expect(await book.shown(SUMMARY, at(1, 1))).toEqual([['65']]);
		// What the user typed is taken into the recalculation: a cell left open to typing is committed first.
		await book.select(DETAIL, at(1, 2), true);
		await page.keyboard.type('4');
		await expect(book.shadow().locator('[data-testid="xlsx-cell-editor"]')).toHaveValue('4');
		const report = await book.book<Calculation>('recalculateAll', []);
		expect(report).toEqual({ cycle: [], limited: [], uncomputed: [], exhausted: false, unrefreshed: false, warnings: [] });
		expect(await book.cells(DETAIL, at(1, 2))).toEqual([['4']]);
		expect(await book.shown(DETAIL, at(1, 4))).toEqual([['40']]);
		expect(await book.shown(SUMMARY, at(1, 1))).toEqual([['85']]);
		// The editor's own history ended with the reopening; what was typed before is one step to undo.
		expect(await book.book('canUndo', [])).toBe(true);
		await book.button('撤销', '历史').click();
		await expect.poll(() => book.cells(DETAIL, at(1, 2))).toEqual([['2']]);
		expect(await book.shown(SUMMARY, at(1, 1))).toEqual([['65']]);
		// A workbook shown read-only is not recalculated.
		await book.open({ readOnly: true });
		await expect(book.button('全部重算', '公式')).toHaveCount(0);
		await expect(book.book('recalculateAll', [])).rejects.toThrow('只读');
	});
});

/** The sample with its fourth row hidden by hand, as a file made elsewhere has it. */
const rowHiddenByHand = (): Promise<Uint8Array> => changed((pkg, text) => pkg.setText('xl/worksheets/sheet1.xml', text('xl/worksheets/sheet1.xml').replace('<row r="4" ', '<row r="4" hidden="1" ')));

/** The sample with rules kept in its file: whole numbers from 1 to 3 in C, decimals above 5 in D, the days of 2026 in E, none allowing a blank. */
const withRules = (): Promise<Uint8Array> =>
	changed((pkg, text) =>
		pkg.setText(
			'xl/worksheets/sheet1.xml',
			text('xl/worksheets/sheet1.xml').replace(
				'</sheetData>',
				'</sheetData><dataValidations count="3"><dataValidation type="whole" operator="between" allowBlank="0" showInputMessage="1" showErrorMessage="1" sqref="C2:C5"><formula1>1</formula1><formula2>3</formula2></dataValidation><dataValidation type="decimal" operator="greaterThan" allowBlank="0" showInputMessage="1" showErrorMessage="1" sqref="D2:D5"><formula1>5</formula1></dataValidation><dataValidation type="date" operator="between" allowBlank="0" showInputMessage="1" showErrorMessage="1" sqref="E2:E5"><formula1>46023</formula1><formula2>46387</formula2></dataValidation></dataValidations>',
			),
		),
	);

/** The rows the grid has a header for, from 0 as the engine counts them: a hidden row has none. */
const rowHeaders = (page: Page): Promise<string[]> =>
	page.evaluate(() => {
		const ones = (document.querySelector('#office-host .anyview-office-shadow-host') as HTMLElement).shadowRoot?.querySelectorAll('[data-testid="xlsx-row-headers"] [data-row]');
		return ones ? Array.from(ones, (one) => one.getAttribute('data-row') ?? '') : [];
	});

/** What the status line says, once it says it. */
async function statusSays(book: BookPage, text: string, tone: string): Promise<void> {
	await expect.poll(async () => book.said(), { timeout: 8000 }).toEqual({ text, tone });
}

/**
 * Waits until the grid has a header for each of the rows of the data that are shown, in their order, and for none of those that are hidden. The empty
* rows below the data have headers too, and are not looked at.
*/
async function expectRows(page: Page, shown: string[], hidden: string[] = []): Promise<void> {
	await expect
		.poll(async () => {
			const rows = await rowHeaders(page);
			return `${rows.slice(0, shown.length).join(',')}|${hidden.filter((one) => rows.includes(one)).join(',')}`;
		})
		.toBe(`${shown.join(',')}|`);
}

test.describe('sorting, filtering and the rules of what a cell may hold (chapter 09, X03)', () => {
	test('X03.4 filtering by 华东 leaves the two rows that hold it shown in the grid, and the plain SUM is 65 all the same; clearing brings the four rows back', async ({ page }) => {
		const book = new BookPage(page);
		await book.open();
		await book.select(DETAIL, at(1, 0));
		await book.button('筛选…').click();
		const form = dialog(page);
		expect(await form.locator('input[name="area"]').inputValue()).toBe('A1:E5');
		expect(await form.locator('select[name="column"] option').allTextContents()).toEqual(['A：地区', 'B：产品', 'C：数量', 'D：单价', 'E：金额']);
		await form.getByRole('button', { name: '确定' }).click();
		// The values of the column, each with how many rows hold it, and the empty cells among them.
		const values = dialog(page);
		expect(await values.locator('.anyview-dialog-message').textContent()).toBe('“A”这一列有 2 个不同的值。');
		expect(await values.locator('input[type="checkbox"]').evaluateAll((ones) => ones.map((one) => (one.parentElement?.textContent ?? '').trim()))).toEqual(['华东（2 行）', '华北（2 行）', '同时显示空单元格']);
		await values.getByLabel('华东（2 行）').check();
		await values.getByRole('button', { name: '显示这些行' }).click();
		await statusSays(book, '筛选 A1:E5：A 列只显示“华东”，隐藏了 2 行', 'info');
		// The grid has no header for the third and the fifth row: the two rows of 华东 are the second and the fourth.
		await expectRows(page, ['0', '1', '3'], ['2', '4']);
		expect(await book.cells(DETAIL, range(1, 0, 4, 0))).toEqual([['华东'], ['华北'], ['华东'], ['华北']]);
		expect(await book.shown('汇总', at(1, 1))).toEqual([['65']]);
		const sheet = await book.part('xl/worksheets/sheet1.xml');
		expect(sheet).toContain('<autoFilter ref="A1:E5"><filterColumn colId="0"><filters><filter val="华东"/></filters></filterColumn></autoFilter>');
		expect([...sheet.matchAll(/<row r="(\d+)"[^>]*hidden="1"/g)].map((one) => one[1])).toEqual(['3', '5']);
		expect(await book.book('filterState')).toEqual({ area: { first: { column: 1, row: 1 }, last: { column: 5, row: 5 } }, columns: [{ column: 1, condition: { kind: 'values', values: ['华东'], blanks: false } }], hidden: [3, 5], unreadable: false });
		// Clearing shows them again.
		await book.button('清除筛选').click();
		await statusSays(book, '清除了筛选，2 行重新显示', 'info');
		await expectRows(page, ['0', '1', '2', '3', '4']);
		expect(await book.part('xl/worksheets/sheet1.xml')).not.toContain('autoFilter');
		expect(await book.part('xl/worksheets/sheet1.xml')).not.toContain('hidden="1"');
		// With no filter left there is nothing to clear.
		await expect(book.button('清除筛选')).toBeDisabled();
	});

	test('X03.4 a row hidden by hand stays hidden under a filter and after it is cleared; only the rows the filter hid come back', async ({ page }) => {
		const book = new BookPage(page);
		await book.open({ bytes: await rowHiddenByHand() });
		await expectRows(page, ['0', '1', '2', '4'], ['3']);
		// 华北 is in the third and the fifth row; the fourth is hidden by hand all the same. Of the two rows the filter keeps out, one was
		// hidden by hand already: the filter's own count is one.
		await book.select(DETAIL, at(1, 0));
		await book.button('筛选…').click();
		await dialog(page).getByRole('button', { name: '确定' }).click();
		await dialog(page).getByLabel('华北（2 行）').check();
		await dialog(page).getByRole('button', { name: '显示这些行' }).click();
		await statusSays(book, '筛选 A1:E5：A 列只显示“华北”，隐藏了 1 行', 'info');
		await expectRows(page, ['0', '2', '4'], ['1', '3']);
		expect(await book.book('filterState')).toMatchObject({ hidden: [2] });
		expect([...((await book.part('xl/worksheets/sheet1.xml')).matchAll(/<row r="(\d+)"[^>]*hidden="1"/g))].map((one) => one[1])).toEqual(['2', '4']);
		await book.button('清除筛选').click();
		await statusSays(book, '清除了筛选，1 行重新显示', 'info');
		await expectRows(page, ['0', '1', '2', '4'], ['3']);
		expect([...((await book.part('xl/worksheets/sheet1.xml')).matchAll(/<row r="(\d+)"[^>]*hidden="1"/g))].map((one) => one[1])).toEqual(['4']);
		// The second row now matches 华北 and is shown; filtering by it hides what does not, and leaves the row hidden by hand where it is.
		await book.select(DETAIL, at(1, 0));
		await book.button('筛选…').click();
		await dialog(page).getByRole('button', { name: '确定' }).click();
		await dialog(page).getByLabel('华东（2 行）').check();
		await dialog(page).getByRole('button', { name: '显示这些行' }).click();
		await statusSays(book, '筛选 A1:E5：A 列只显示“华东”，隐藏了 2 行', 'info');
		await expectRows(page, ['0', '1'], ['2', '3', '4']);
		// The fourth row holds 华东 and is hidden by hand: clearing does not show it.
		await book.button('清除筛选').click();
		await statusSays(book, '清除了筛选，2 行重新显示', 'info');
		await expectRows(page, ['0', '1', '2', '4'], ['3']);
	});

	test('X03.4 sorting by the amount, largest first, moves each row whole — the product and the region go with it, and the formula of each row still multiplies its own cells; rows of the same amount keep their order; one step undoes it', async ({ page }) => {
		const book = new BookPage(page);
		await book.open();
		await book.select(DETAIL, at(1, 0));
		await book.button('排序…').click();
		const form = dialog(page);
		expect(await form.locator('input[name="area"]').inputValue()).toBe('A1:E5');
		expect(await form.locator('select[name="key1"] option').allTextContents()).toEqual(['A：地区', 'B：产品', 'C：数量', 'D：单价', 'E：金额']);
		// The first row is a heading of text with numbers under it: it is not sorted, and is not among the columns to sort by.
		expect(await form.locator('input[name="header"]').isChecked()).toBe(true);
		await form.locator('select[name="key1"]').selectOption('4');
		await form.locator('select[name="order1"]').selectOption('descending');
		await form.getByRole('button', { name: '排序' }).click();
		await statusSays(book, '按 E 列（金额）降序排序了 4 行', 'info');
		// 20, 20, 15 and 10: the two rows of 20 stay in the order they had.
		expect(await book.cells(DETAIL, range(0, 0, 4, 4))).toEqual([
			['地区', '产品', '数量', '单价', '金额'],
			['华东', '笔', '2', '10', '=C2*D2'],
			['华东', '纸', '4', '5', '=C3*D3'],
			['华北', '纸', '3', '5', '=C4*D4'],
			['华北', '笔', '1', '10', '=C5*D5'],
		]);
		expect(await book.shown(DETAIL, range(1, 4, 4, 4))).toEqual([['20'], ['20'], ['15'], ['10']]);
		expect(await book.shown('汇总', at(1, 1))).toEqual([['65']]);
		expect(await book.part('xl/worksheets/sheet1.xml')).toContain('<sortState ref="A1:E5"><sortCondition ref="E2:E5" descending="1"/></sortState>');
		// Ascending by the product, with the region as the second key: 笔 of 华北, 笔 of 华东, 纸 of 华北, 纸 of 华东.
		await book.select(DETAIL, at(1, 0));
		await book.button('排序…').click();
		await form.locator('select[name="key1"]').selectOption('1');
		await form.locator('select[name="key2"]').selectOption('0');
		await form.getByRole('button', { name: '排序' }).click();
		await statusSays(book, '按 B 列（产品）升序，A 列（地区）升序排序了 4 行', 'info');
		// Chinese is sorted as it sounds: 华北 before 华东.
		expect(await book.cells(DETAIL, range(1, 0, 4, 1))).toEqual([['华北', '笔'], ['华东', '笔'], ['华北', '纸'], ['华东', '纸']]);
		expect(await book.cells(DETAIL, range(1, 4, 4, 4))).toEqual([['=C2*D2'], ['=C3*D3'], ['=C4*D4'], ['=C5*D5']]);
		expect(await book.shown('汇总', at(1, 1))).toEqual([['65']]);
		// Each sort is one step of the history, which goes across the reopening.
		await book.button('撤销').click();
		expect(await book.cells(DETAIL, range(1, 0, 4, 1))).toEqual([['华东', '笔'], ['华东', '纸'], ['华北', '纸'], ['华北', '笔']]);
		await book.button('撤销').click();
		expect(await book.cells(DETAIL, range(1, 0, 4, 4))).toEqual([
			['华东', '笔', '2', '10', '=C2*D2'],
			['华北', '纸', '3', '5', '=C3*D3'],
			['华东', '纸', '4', '5', '=C4*D4'],
			['华北', '笔', '1', '10', '=C5*D5'],
		]);
	});

	test('X03.2 a filter by a text a cell contains and by a range of numbers, with blanks; rows added under a filter are hidden too once its range has grown to them; the filter moves with rows put in above it', async ({ page }) => {
		const book = new BookPage(page);
		await book.open();
		// Amounts 20, 15, 20 and 10: between 15 and 20 leaves the first row out.
		await book.select(DETAIL, at(1, 0));
		await book.button('筛选…').click();
		const form = dialog(page);
		await form.locator('select[name="column"]').selectOption('4');
		await form.locator('select[name="condition"]').selectOption('between');
		await form.locator('input[name="low"]').fill('15');
		await form.locator('input[name="high"]').fill('19');
		await form.getByRole('button', { name: '确定' }).click();
		await statusSays(book, '筛选 A1:E5：E 列只显示不小于15并且不大于19，隐藏了 3 行', 'info');
		await expectRows(page, ['0', '2'], ['1', '3', '4']);
		expect(await book.part('xl/worksheets/sheet1.xml')).toContain('<customFilters and="1"><customFilter operator="greaterThanOrEqual" val="15"/><customFilter operator="lessThanOrEqual" val="19"/></customFilters>');
		// The region begins with 华 in every row: nothing is hidden. The other column's condition is not kept, so the conditions of the
		// column replace the old.
		await book.select(DETAIL, at(1, 0));
		await book.button('筛选…').click();
		await form.locator('select[name="column"]').selectOption('0');
		await form.locator('select[name="condition"]').selectOption('beginsWith');
		await form.locator('input[name="text"]').fill('华');
		await form.getByLabel('保留其他列已设的条件').uncheck();
		await form.getByRole('button', { name: '确定' }).click();
		await statusSays(book, '筛选 A1:E5：A 列只显示开头是“华”，隐藏了 0 行', 'info');
		await expectRows(page, ['0', '1', '2', '3', '4']);
		expect(await book.part('xl/worksheets/sheet1.xml')).toContain('<customFilter operator="beginsWith" val="华"/>');
		// A row put under the filter by the grid is shown until the filter is asked for again: then its range has grown to it, and it is judged.
		await write(book, 'A6', [[{ kind: 'text', value: '华南' }]]);
		await expectRows(page, ['0', '1', '2', '3', '4', '5']);
		await book.select(DETAIL, at(1, 0));
		await book.button('筛选…').click();
		expect(await form.locator('input[name="area"]').inputValue()).toBe('A1:E6');
		await form.locator('select[name="condition"]').selectOption('equal');
		await form.locator('input[name="text"]').fill('华北');
		await form.getByRole('button', { name: '确定' }).click();
		await statusSays(book, '筛选 A1:E6：A 列只显示等于“华北”，隐藏了 3 行', 'info');
		await expectRows(page, ['0', '2', '4'], ['1', '3', '5']);
		expect(await book.book('filterState')).toMatchObject({ area: { first: { column: 1, row: 1 }, last: { column: 5, row: 6 } }, hidden: [2, 4, 6] });
		expect(await book.part('xl/worksheets/sheet1.xml')).toContain('<autoFilter ref="A1:E6">');
		// A row put in above the heading moves the filter, its conditions' columns and the rows it hid, as the file's filter moves.
		await book.select(DETAIL, at(0, 0));
		await book.button('↑ 上方插入行').click();
		await expect.poll(() => book.book('filterState')).toMatchObject({ area: { first: { column: 1, row: 2 }, last: { column: 5, row: 7 } }, hidden: [3, 5, 7] });
		const sheet = await book.part('xl/worksheets/sheet1.xml');
		expect(sheet).toContain('<autoFilter ref="A2:E7"><filterColumn colId="0"><customFilters><customFilter operator="equal" val="华北"/></customFilters></filterColumn></autoFilter>');
		expect([...sheet.matchAll(/<row r="(\d+)"[^>]*hidden="1"/g)].map((one) => one[1])).toEqual(['3', '5', '7']);
		// What the filter hides is not lost, and the formula of the sheet still counts it.
		await book.button('清除筛选').click();
		await statusSays(book, '清除了筛选，3 行重新显示', 'info');
		await expectRows(page, ['0', '1', '2', '3', '4', '5', '6']);
		expect(await book.cells(DETAIL, range(0, 0, 6, 0))).toEqual([[''], ['地区'], ['华东'], ['华北'], ['华东'], ['华北'], ['华南']]);
	});

	test('X03.2 two columns filter at once: what the other column is filtered by goes on unless the dialog clears it', async ({ page }) => {
		const book = new BookPage(page);
		await book.open();
		await book.select(DETAIL, at(1, 0));
		await book.button('筛选…').click();
		const form = dialog(page);
		// Paper is in the third and the fourth row.
		await form.locator('select[name="column"]').selectOption('1');
		await form.getByRole('button', { name: '确定' }).click();
		await dialog(page).getByLabel('纸（2 行）').check();
		await dialog(page).getByRole('button', { name: '显示这些行' }).click();
		await statusSays(book, '筛选 A1:E5：B 列只显示“纸”，隐藏了 2 行', 'info');
		await expectRows(page, ['0', '2', '3'], ['1', '4']);
		// Of the rows with paper, those of 华东: the fourth alone, so three rows are hidden in all. The column's own conditions are shown as they were set.
		await book.select(DETAIL, at(1, 0));
		await book.button('筛选…').click();
		await form.locator('select[name="column"]').selectOption('0');
		await form.getByRole('button', { name: '确定' }).click();
		expect(await dialog(page).getByLabel('华东（2 行）').isChecked()).toBe(false);
		await dialog(page).getByLabel('华东（2 行）').check();
		await dialog(page).getByRole('button', { name: '显示这些行' }).click();
		await statusSays(book, '筛选 A1:E5：A 列只显示“华东”，隐藏了 3 行', 'info');
		await expectRows(page, ['0', '3'], ['1', '2', '4']);
		expect(await book.book('filterState')).toMatchObject({ columns: [{ column: 2, condition: { kind: 'values', values: ['纸'], blanks: false } }, { column: 1, condition: { kind: 'values', values: ['华东'], blanks: false } }], hidden: [2, 3, 5] });
		expect(await book.part('xl/worksheets/sheet1.xml')).toContain('<filterColumn colId="1"><filters><filter val="纸"/></filters></filterColumn><filterColumn colId="0"><filters><filter val="华东"/></filters></filterColumn>');
		// Clearing the region's condition leaves the product's: the third row of paper comes back.
		await book.select(DETAIL, at(1, 0));
		await book.button('筛选…').click();
		await form.locator('select[name="column"]').selectOption('0');
		await form.locator('select[name="condition"]').selectOption('clear');
		await form.getByRole('button', { name: '确定' }).click();
		await statusSays(book, '去掉了 A 列的筛选条件；其他列的条件还在', 'info');
		await expectRows(page, ['0', '2', '3'], ['1', '4']);
		expect(await book.book('filterState')).toMatchObject({ columns: [{ column: 2, condition: { kind: 'values', values: ['纸'], blanks: false } }], hidden: [2, 5] });
		// Not keeping the other column's condition: the filter is the new one alone.
		await book.select(DETAIL, at(1, 0));
		await book.button('筛选…').click();
		await form.locator('select[name="column"]').selectOption('0');
		await form.getByLabel('保留其他列已设的条件').uncheck();
		await form.getByRole('button', { name: '确定' }).click();
		await dialog(page).getByLabel('华北（2 行）').check();
		await dialog(page).getByRole('button', { name: '显示这些行' }).click();
		await statusSays(book, '筛选 A1:E5：A 列只显示“华北”，隐藏了 2 行', 'info');
		await expectRows(page, ['0', '2', '4'], ['1', '3']);
		expect(await book.book('filterState')).toMatchObject({ columns: [{ column: 1, condition: { kind: 'values', values: ['华北'], blanks: false } }] });
	});

	test('X03.3 a list rule: what is not in the list is refused as it is typed, in the cell and in the formula bar, and why is said; the cell keeps what it held once the input is given up; a paste names the first cell that fails and writes nothing; a value is chosen from the list', async ({ page }) => {
		const book = new BookPage(page);
		await book.open();
		await book.select(DETAIL, range(1, 1, 4, 1));
		await book.button('数据验证…').click();
		const form = dialog(page);
		expect(await form.locator('select[name="kind"]').inputValue()).toBe('list');
		expect(await form.locator('input[name="allowBlank"]').isChecked()).toBe(true);
		await form.locator('input[name="source"]').fill('笔,纸');
		await form.getByRole('button', { name: '确定' }).click();
		await statusSays(book, 'B2:B5 只能填这些值：笔、纸', 'info');
		expect(await book.part('xl/worksheets/sheet1.xml')).toContain('<dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="B2:B5"><formula1>"笔,纸"</formula1></dataValidation>');
		// On a cell under the rule, the status line says what it may hold.
		await book.select(DETAIL, at(2, 1));
		await statusSays(book, '只能填这些值：笔、纸', 'info');
		// What is typed and refused stays in the cell, open, until it is changed or given up; nothing reads the editor meanwhile.
		const editor = book.shadow().locator('[data-testid="xlsx-cell-editor"]');
		await book.clickCell(1, 1);
		await page.keyboard.type('m');
		await page.keyboard.press('Enter');
		await expect(editor).toHaveValue('m');
		await statusSays(book, 'B2 只能是列表里的一个值：笔、纸', 'error');
		await expect(book.shadow().locator('[data-testid="xlsx-input-refusal"]')).toContainText('B2 只能是列表里的一个值：笔、纸');
		await expect(page.evaluate(() => window.__anyviewHarness.officeBook('settleInput', []))).rejects.toThrow('B2 只能是列表里的一个值：笔、纸。它还留在单元格里，没有保存：改成允许的值，或按 Esc 放弃它');
		await page.keyboard.press('Escape');
		await expect(editor).toHaveCount(0);
		expect(await book.cells(DETAIL, at(1, 1))).toEqual([['笔']]);
		// A value the list allows is written: the cell is opened and given it, as an input method gives what it composed.
		await page.keyboard.press('F2');
		await editor.fill('纸');
		await page.keyboard.press('Enter');
		await expect.poll(() => book.cells(DETAIL, at(1, 1))).toEqual([['纸']]);
		await expect.poll(() => book.book('lastRefusal')).toBeNull();
		// The formula bar is held to the rule too.
		await book.clickCell(1, 2);
		const formula = book.shadow().locator('[data-testid="xlsx-formula-input"]');
		await formula.fill('x');
		await formula.press('Enter');
		await statusSays(book, 'B3 只能是列表里的一个值：笔、纸', 'error');
		await page.keyboard.press('Escape');
		await expect.poll(() => book.cells(DETAIL, at(2, 1))).toEqual([['纸']]);
		// A paste of what the list does not hold names the first cell it would be written into, and writes nothing.
		await book.select(DETAIL, range(1, 0, 2, 0));
		await book.button('复制', '剪贴板').click();
		await book.select(DETAIL, at(3, 1));
		await book.button('粘贴', '剪贴板').click();
		await statusSays(book, '没有写入：B4 只能是列表里的一个值：笔、纸', 'error');
		expect(await book.cells(DETAIL, range(1, 1, 4, 1))).toEqual([['纸'], ['纸'], ['纸'], ['笔']]);
		// What the list holds is chosen from a menu and written.
		await book.select(DETAIL, at(3, 1));
		await expect(book.button('从列表选择…')).toBeEnabled();
		const menu = dialog(page);
		await book.button('从列表选择…').click();
		expect(await menu.locator('[role="menuitem"]').allTextContents()).toEqual(['笔', '纸']);
		await menu.getByRole('menuitem', { name: '笔', exact: true }).click();
		await statusSays(book, '在 B4 填入了 笔', 'info');
		expect(await book.cells(DETAIL, range(1, 1, 4, 1))).toEqual([['纸'], ['纸'], ['笔'], ['笔']]);
		// A cell under no list has nothing to choose from.
		await book.select(DETAIL, at(1, 0));
		await expect(book.button('从列表选择…')).toBeDisabled();
		await expect(book.button('清除筛选')).toBeDisabled();
		// Taking the rule away: what was refused is written.
		await book.select(DETAIL, range(1, 1, 4, 1));
		await book.button('清除验证').click();
		await statusSays(book, '去掉了 B2:B5 的数据验证', 'info');
		expect(await book.part('xl/worksheets/sheet1.xml')).not.toContain('dataValidation');
		await book.clickCell(1, 1);
		await page.keyboard.type('x');
		await page.keyboard.press('Enter');
		await expect.poll(() => book.cells(DETAIL, at(1, 1))).toEqual([['x']]);
		await book.select(DETAIL, range(1, 1, 4, 1));
		await book.button('清除验证').click();
		await statusSays(book, '选中的单元格没有数据验证', 'info');
	});

	test('X03.3 a whole number, a decimal and a date within ranges: what is outside is refused with why, in a rule kept by the file and in one set here; a blank is refused where it is not allowed; rules are kept as Excel keeps them', async ({ page }) => {
		const book = new BookPage(page);
		await book.open({ bytes: await withRules() });
		const editor = book.shadow().locator('[data-testid="xlsx-cell-editor"]');
		// The cell is opened and given the text, as an input method gives what it composed; Enter is refused.
		const refuse = async (column: number, row: number, typed: string, why: string): Promise<void> => {
			await book.clickCell(column, row);
			await page.keyboard.press('F2');
			await editor.fill(typed);
			await page.keyboard.press('Enter');
			await statusSays(book, why, 'error');
			await page.keyboard.press('Escape');
			await expect(editor).toHaveCount(0);
		};
		await book.select(DETAIL, at(1, 2));
		await statusSays(book, '整数要在 1 到 3 之间', 'info');
		await refuse(2, 1, '5', 'C2 的整数要在 1 到 3 之间');
		await refuse(2, 1, '2.5', 'C2 要填整数');
		await refuse(3, 1, 'abc', 'D2 要填数字');
		await refuse(3, 1, '3', 'D2 的数要大于 5');
		await refuse(4, 1, '2027-01-01', 'E2 的日期要在 2026-01-01 到 2026-12-31 之间');
		await refuse(4, 1, '明天', 'E2 要填日期，如 2026-01-05');
		// A blank is not allowed: Delete is refused too, and the reason stays said.
		await book.clickCell(2, 1);
		await page.keyboard.press('Delete');
		await statusSays(book, 'C2 不能留空', 'error');
		expect(await book.cells(DETAIL, range(1, 2, 1, 4))).toEqual([['2', '10', '=C2*D2']]);
		// A value each rule allows.
		await page.keyboard.type('3');
		await page.keyboard.press('Enter');
		await expect.poll(() => book.shown(DETAIL, at(1, 4))).toEqual([['30']]);
		await refuse(4, 1, '5', 'E2 要填日期，如 2026-01-05');
		// A rule set here is kept as Excel keeps it: the bounds of a date as the file counts days.
		await book.select(DETAIL, range(1, 3, 4, 3));
		await book.button('数据验证…').click();
		const form = dialog(page);
		expect(await form.locator('select[name="kind"]').inputValue()).toBe('decimal');
		expect(await form.locator('select[name="operator"]').inputValue()).toBe('greaterThan');
		expect(await form.locator('input[name="low"]').inputValue()).toBe('5');
		await form.locator('select[name="operator"]').selectOption('between');
		await form.locator('input[name="low"]').fill('5');
		await form.locator('input[name="high"]').fill('20');
		await form.getByRole('button', { name: '确定' }).click();
		await statusSays(book, 'D2:D5 数字要在 5 到 20 之间', 'info');
		// What the rule said of blanks is kept as it was: a blank is not allowed.
		expect(await book.part('xl/worksheets/sheet1.xml')).toContain('<dataValidation type="decimal" operator="between" allowBlank="0" showInputMessage="1" showErrorMessage="1" sqref="D2:D5"><formula1>5</formula1><formula2>20</formula2></dataValidation>');
		await refuse(3, 1, '30', 'D2 的数要在 5 到 20 之间');
		// A date given as a date is kept as a number of days.
		await book.select(DETAIL, range(1, 4, 4, 4));
		await book.button('数据验证…').click();
		await form.locator('select[name="kind"]').selectOption('date');
		await form.locator('input[name="low"]').fill('2026-01-01');
		await form.locator('input[name="high"]').fill('2026-12-31');
		await form.getByRole('button', { name: '确定' }).click();
		await statusSays(book, 'E2:E5 日期要在 2026-01-01 到 2026-12-31 之间', 'info');
		const sheet = await book.part('xl/worksheets/sheet1.xml');
		expect(sheet).toContain('<dataValidation type="date" operator="between" allowBlank="0" showInputMessage="1" showErrorMessage="1" sqref="E2:E5"><formula1>46023</formula1><formula2>46387</formula2></dataValidation>');
		expect(sheet).toContain('<dataValidation type="whole" operator="between" allowBlank="0" showInputMessage="1" showErrorMessage="1" sqref="C2:C5"><formula1>1</formula1><formula2>3</formula2></dataValidation>');
		// Rules that meet the cells selected are taken away; those that do not are kept.
		await book.select(DETAIL, range(1, 2, 4, 2));
		await book.button('清除验证').click();
		await statusSays(book, '去掉了 C2:C5 的数据验证', 'info');
		const left = await book.part('xl/worksheets/sheet1.xml');
		expect(left).not.toContain('type="whole"');
		expect(left).toContain('sqref="D2:D5"');
		expect(left).toContain('sqref="E2:E5"');
	});
});

/** The sample with one chart whose series refer to a sheet that is not there, and a cache of its own. */
const withStaleChart = (): Promise<Uint8Array> =>
	changed((pkg, text) => {
		const types = pkg.xml('[Content_Types].xml');
		if (!types) throw new Error('the sample has no content types');
		for (const [name, type] of [
			['/xl/drawings/drawing1.xml', 'application/vnd.openxmlformats-officedocument.drawing+xml'],
			['/xl/charts/chart1.xml', 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml'],
		] as const) {
			const entry = types.createElementNS('http://schemas.openxmlformats.org/package/2006/content-types', 'Override');
			entry.setAttribute('PartName', name);
			entry.setAttribute('ContentType', type);
			types.documentElement?.appendChild(entry);
		}
		pkg.setText('xl/drawings/drawing1.xml', `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><xdr:twoCellAnchor editAs="twoCell"><xdr:from><xdr:col>6</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>11</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>11</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>`);
		pkg.setText('xl/drawings/_rels/drawing1.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/></Relationships>');
		pkg.setText(
			'xl/charts/chart1.xml',
			'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:title><c:tx><c:rich><a:p><a:r><a:t>别处</a:t></a:r></a:p></c:rich></c:tx></c:title><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/><c:cat><c:strRef><c:f>Nope!$A$1:$A$2</c:f><c:strCache><c:ptCount val="2"/><c:pt idx="0"><c:v>旧甲</c:v></c:pt><c:pt idx="1"><c:v>旧乙</c:v></c:pt></c:strCache></c:strRef></c:cat><c:val><c:numRef><c:f>Nope!$A$1:$A$2</c:f><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>7</c:v></c:pt><c:pt idx="1"><c:v>8</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser><c:axId val="111111111"/><c:axId val="222222222"/></c:barChart><c:catAx><c:axId val="111111111"/><c:axPos val="b"/><c:crossAx val="222222222"/></c:catAx><c:valAx><c:axId val="222222222"/><c:axPos val="l"/><c:crossAx val="111111111"/></c:valAx></c:plotArea></c:chart></c:chartSpace>',
		);
		pkg.addRelationship('xl/worksheets/sheet1.xml', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing', '../drawings/drawing1.xml');
		pkg.setText('xl/worksheets/sheet1.xml', text('xl/worksheets/sheet1.xml').replace('</worksheet>', '<drawing r:id="rId1"/></worksheet>'));
	});

/** The parts of a file that are drawings or charts, in order. */
const drawingParts = (parts: Map<string, Uint8Array>): string[] => [...parts.keys()].filter((one) => /drawing|chart/.test(one)).sort();

/** Clicks the middle of a cell of the grid, where a chart pinned over it is. */
async function clickOver(book: BookPage, column: number, row: number): Promise<void> {
	await book.clickCell(column, row);
	await pageOf(book).waitForTimeout(250);
}

const pageOf = (book: BookPage): Page => book.page;

/**
 * For each column of a chart's place on the grid, where a colour is painted in a run of ten pixels or more from top to bottom — a bar of the chart, not the
 * edge of a letter or the mark of a legend, which are a few pixels at most; -1 where there is none. The place is told by its first and last columns and its first
 * and last rows; by default the columns G to M and the rows 2 to 12, where a chart made by the plugin is put on a desk.
 */
async function topsOf(book: BookPage, color: string, fromColumn = 6, toColumn = 12, fromRow = 1, toRow = 11): Promise<number[]> {
	const col = await book.box(`[data-testid="xlsx-column-headers"] [data-col="${fromColumn}"]`);
	const end = await book.box(`[data-testid="xlsx-column-headers"] [data-col="${toColumn}"]`);
	const row = await book.box(`[data-testid="xlsx-row-headers"] [data-row="${fromRow}"]`);
	const stop = await book.box(`[data-testid="xlsx-row-headers"] [data-row="${toRow}"]`);
	const clip = { x: col.x, y: row.y, width: end.x + end.width - col.x, height: stop.y - row.y };
	const png = await book.page.screenshot({ clip });
	return book.page.evaluate(
		async ({ base64, wanted }) => {
			const binary = atob(base64);
			const bytes = new Uint8Array(binary.length);
			for (let at = 0; at < binary.length; at++) bytes[at] = binary.charCodeAt(at);
			const bitmap = await createImageBitmap(new Blob([bytes]));
			const context = new OffscreenCanvas(bitmap.width, bitmap.height).getContext('2d')!;
			context.drawImage(bitmap, 0, 0);
			const data = context.getImageData(0, 0, bitmap.width, bitmap.height).data;
			const [r, g, b] = [0, 2, 4].map((at) => parseInt(wanted.replace('#', '').slice(at, at + 2), 16));
			const near = (x: number, y: number): boolean => {
				const at = (y * bitmap.width + x) * 4;
				return Math.abs((data[at] ?? 0) - (r ?? 0)) <= 3 && Math.abs((data[at + 1] ?? 0) - (g ?? 0)) <= 3 && Math.abs((data[at + 2] ?? 0) - (b ?? 0)) <= 3;
			};
			return Array.from({ length: bitmap.width }, (_, x) => {
				let top = -1;
				let longest = 0;
				let start = -1;
				for (let y = 0; y <= bitmap.height; y++) {
					if (y < bitmap.height && near(x, y)) start = start < 0 ? y : start;
					else if (start >= 0) {
						if (y - start > longest) [top, longest] = [start, y - start];
						start = -1;
					}
				}
				return longest >= 10 ? top : -1;
			});
		},
		{ base64: png.toString('base64'), wanted: color },
	);
}

/** The bars of one colour on the chart's place, from left to right: where each begins and its top, the highest point of the columns it runs on. */
function barsOf(tops: number[]): Array<{ left: number; top: number }> {
	const out: Array<{ left: number; top: number }> = [];
	let run: { left: number; top: number } | null = null;
	tops.forEach((top, x) => {
		if (top < 0) run = null;
		else if (!run) out.push((run = { left: x, top }));
		else run.top = Math.min(run.top, top);
	});
	return out;
}

test.describe('charts made, changed and taken away (chapter 09, X04)', () => {
	test('X04.1 a column chart is made from the numbers selected, a column a series against the first column, and drawn by the editor; C2 made 4 raises the 金额 column of 华东 from 20 to 40, as the grid paints and as the file keeps the cache; it is undone and redone in one step, and kept through a save, a reopening and another save', async ({ page }) => {
		const book = new BookPage(page);
		await book.open();
		await book.select(DETAIL, range(0, 0, 4, 4));
		await book.button('插入图表…').click();
		const form = dialog(page);
		expect(await form.locator('input[name="area"]').getAttribute('placeholder')).toBe('A1:E5');
		expect(await form.locator('input[name="headerRow"]').isChecked()).toBe(true);
		expect(await form.locator('input[name="categoryColumn"]').isChecked()).toBe(true);
		await form.locator('select[name="palette"]').selectOption('office');
		await form.locator('input[name="title"]').fill('销量');
		await form.getByRole('button', { name: '插入' }).click();
		await statusSays(book, '插入了柱形图“图表 1”（G2:M12），3 个系列', 'info');
		const charts = await book.book<Array<{ id: string; part: string; name: string; objectId: number; stale: string | null; anchor: { from: unknown; to: unknown } }>>('charts');
		expect(charts).toHaveLength(1);
		expect(charts[0]).toMatchObject({ id: 'xl/drawings/drawing1.xml#0', part: 'xl/charts/chart1.xml', name: '图表 1', objectId: 2, stale: null });
		// To the right of the data and under the heading kept still at the top: G2 to M12.
		expect(charts[0]?.anchor).toEqual({ from: { column: 6, row: 1, columnOffset: 0, rowOffset: 0 }, to: { column: 12, row: 11, columnOffset: 0, rowOffset: 0 } });
		// The sheet leads to the drawing, the drawing to the chart; the series refer to the cells, with a cache of what they hold.
		expect(await book.part('xl/worksheets/sheet1.xml')).toMatch(/<drawing r:id="[^"]+"\/>/);
		expect(await book.part('xl/worksheets/_rels/sheet1.xml.rels')).toContain('relationships/drawing" Target="../drawings/drawing1.xml"');
		expect(await book.part('xl/drawings/_rels/drawing1.xml.rels')).toContain('relationships/chart" Target="../charts/chart1.xml"');
		expect(await book.part('[Content_Types].xml')).toContain('PartName="/xl/charts/chart1.xml"');
		const chart = await book.part('xl/charts/chart1.xml');
		expect(chart).toContain('<c:f>明细!$E$2:$E$5</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="4"/><c:pt idx="0"><c:v>20</c:v></c:pt><c:pt idx="1"><c:v>15</c:v></c:pt>');
		expect(chart).toContain('<c:f>明细!$A$2:$A$5</c:f><c:strCache><c:ptCount val="4"/><c:pt idx="0"><c:v>华东</c:v></c:pt>');
		expect(chart).toContain('<c:crossAx val="222222222"/>');
		expect(chart).toContain('<c:crossAx val="111111111"/>');
		// A click over it selects the chart, and the controls for a chart selected are to be used.
		await clickOver(book, 9, 5);
		expect((await book.book<{ chart: string | null }>('selection')).chart).toBe('xl/drawings/drawing1.xml#0');
		await expect(book.shadow().locator('[data-testid="xlsx-chart-selection"]')).toHaveCount(1);
		await expect(book.button('图表…')).toBeEnabled();
		await expect(book.button('删除图表')).toBeEnabled();
		await expect(book.button('刷新图表数据')).toBeEnabled();
		await statusSays(book, '图表 1：柱形图，3 个系列，取自 明细!$C$2:$C$5、明细!$D$2:$D$5、明细!$E$2:$E$5', 'info');
	// What the grid paints: four bars of the third colour, 金额 — 20, 15, 20 and 10 — so the first and the third are of one height, above the second, above the fourth.
	const amount = '#a5a5a5';
	const order = async (): Promise<number[]> => barsOf(await topsOf(book, amount)).map((one) => one.top);
	const before = await order();
	expect(before).toHaveLength(4);
	expect(Math.abs((before[0] ?? 0) - (before[2] ?? 0))).toBeLessThanOrEqual(3);
	expect(before[2] ?? 0).toBeLessThan(before[1] ?? 0);
	expect(before[1] ?? 0).toBeLessThan(before[3] ?? 0);
	// C2 is made 4, so E2 is 40: the first bar of 金额 stands above the third, and the four keep their order by value, once the grid has drawn the change.
	await book.clickCell(2, 1);
	await page.keyboard.type('4');
	await page.keyboard.press('Enter');
	await expect.poll(() => book.shown(DETAIL, at(1, 4))).toEqual([['40']]);
	await expect.poll(async () => {
		const tops = await order();
		return tops.length === 4 && (tops[0] ?? 0) < (tops[2] ?? 0) - 10 && (tops[2] ?? 0) < (tops[1] ?? 0) && (tops[1] ?? 0) < (tops[3] ?? 0);
	}).toBe(true);
		// The cache the file keeps follows the cells.
		await expect.poll(async () => (await book.part('xl/charts/chart1.xml')).includes('<c:pt idx="0"><c:v>40</c:v></c:pt>')).toBe(true);
		// The history: the edit of C2 first, then the making of the chart, which is one step across the reopening; both redone.
		await book.button('撤销').click();
		await expect.poll(() => book.shown(DETAIL, at(1, 4))).toEqual([['20']]);
		await book.button('撤销').click();
		await expect.poll(() => book.book('charts')).toEqual([]);
		expect(drawingParts(await book.export())).toEqual([]);
		await book.button('重做').click();
		await expect.poll(async () => (await book.book<unknown[]>('charts')).length).toBe(1);
		await expect(book.button('删除图表')).toBeDisabled();
		// Saved and opened again, the chart is there to be selected and changed after another change to the cells and another save.
		const saved = await book.bytes();
		await book.load(saved);
		expect((await book.book<Array<{ id: string; name: string }>>('charts')).map((one) => [one.id, one.name])).toEqual([['xl/drawings/drawing1.xml#0', '图表 1']]);
		await book.clickCell(0, 5);
		await page.keyboard.type('x');
		await page.keyboard.press('Enter');
		await expect.poll(() => book.cells(DETAIL, at(5, 0))).toEqual([['x']]);
		const again = await book.export();
		expect(drawingParts(again)).toEqual(['xl/charts/chart1.xml', 'xl/drawings/_rels/drawing1.xml.rels', 'xl/drawings/drawing1.xml']);
		expect(textOf(again, 'xl/drawings/drawing1.xml')).toContain('<xdr:cNvPr id="2" name="图表 1"/>');
		expect(textOf(again, 'xl/charts/chart1.xml')).toContain('<a:t>销量</a:t>');
		await clickOver(book, 9, 5);
		expect((await book.book<{ chart: string | null }>('selection')).chart).toBe('xl/drawings/drawing1.xml#0');
		await expect(book.button('图表…')).toBeEnabled();
	});

	test('X04.1 a line chart is made, and changed through its dialog into a pie of its first series with another title, legend, colour and place; the editor draws what was changed', async ({ page }) => {
		const book = new BookPage(page);
		await book.open();
		await book.select(DETAIL, range(0, 0, 4, 4));
		await book.button('插入图表…').click();
		const form = dialog(page);
		await form.locator('select[name="kind"]').selectOption('line');
		await form.locator('select[name="legend"]').selectOption('b');
		await form.getByRole('button', { name: '插入' }).click();
		await statusSays(book, '插入了折线图“图表 1”（G2:M12），3 个系列', 'info');
		expect(await book.part('xl/charts/chart1.xml')).toContain('<c:lineChart><c:grouping val="standard"/>');
		expect(await book.part('xl/charts/chart1.xml')).toContain('<c:legend><c:legendPos val="b"/></c:legend>');
		await clickOver(book, 9, 5);
		await book.button('图表…').click();
		const edit = dialog(page);
		expect(await edit.locator('.anyview-dialog-message').textContent()).toContain('图表 1，取自 明细!$C$2:$C$5、明细!$D$2:$D$5、明细!$E$2:$E$5');
		expect(await edit.locator('input[name="at"]').inputValue()).toBe('G2');
		await edit.locator('select[name="kind"]').selectOption('pie');
		await edit.locator('input[name="title"]').fill('数量占比');
		await edit.locator('select[name="legend"]').selectOption('t');
		await edit.locator('select[name="palette"]').selectOption('vivid');
		await edit.locator('input[name="at"]').fill('N2');
		await edit.getByRole('button', { name: '确定' }).click();
		await statusSays(book, '改了图表“图表 1”：饼图，1 个系列', 'info');
		const charts = await book.book<Array<{ model: { kind: string; title: string; legend: string | null; series: Array<{ values: string; color: string | null }> }; anchor: { from: { column: number; row: number } } }>>('charts');
		expect(charts[0]?.model).toMatchObject({ kind: 'pie', title: '数量占比', legend: 't', series: [{ values: '明细!$C$2:$C$5', color: '#e15759' }] });
		expect(charts[0]?.anchor.from).toMatchObject({ column: 13, row: 1 });
		const chart = await book.part('xl/charts/chart1.xml');
		expect(chart).toContain('<c:pieChart><c:varyColors val="1"/>');
		expect(chart).not.toContain('<c:catAx');
		expect(chart).toContain('<c:legend><c:legendPos val="t"/></c:legend>');
		expect(chart).toContain('<a:srgbClr val="E15759"/>');
		expect(chart).toContain('<a:t>数量占比</a:t>');
		// The editor paints the pie where it was put.
		expect((await topsOf(book, '#e15759', 13, 19)).filter((one) => one >= 0).length).toBeGreaterThan(50);
		// Changing only the data it takes keeps what it was otherwise set to.
		await clickOver(book, 16, 5);
		await book.button('图表…').click();
		await dialog(page).locator('input[name="area"]').fill('A1:E5');
		await dialog(page).getByRole('button', { name: '确定' }).click();
		await statusSays(book, '改了图表“图表 1”：饼图，1 个系列', 'info');
		expect(await book.part('xl/charts/chart1.xml')).toContain('<c:legend><c:legendPos val="t"/></c:legend>');
	});

	test('X04.1 a chart dragged in the grid moves and its corner dragged makes it bigger, which the editor undoes by its own button; deleting it is a step of the workbook’s history and comes back by the plugin’s undo; a chart whose data cannot be read again is marked and keeps its cache', async ({ page }) => {
		const book = new BookPage(page);
		await book.open();
		await book.select(DETAIL, range(0, 0, 4, 4));
		await book.button('插入图表…').click();
		await dialog(page).getByRole('button', { name: '插入' }).click();
		await statusSays(book, '插入了柱形图“图表 1”（G2:M12），3 个系列', 'info');
		// Selected, then dragged two columns to the right and a row down — not at once after the click, as two clicks close together are a double one.
		await clickOver(book, 9, 5);
		expect((await book.book<{ chart: string | null }>('selection')).chart).toBe('xl/drawings/drawing1.xml#0');
		await page.waitForTimeout(700);
		const spot = await book.middle(9, 5);
		const col = await book.box('[data-testid="xlsx-column-headers"] [data-col="7"]');
		const line = await book.box('[data-testid="xlsx-row-headers"] [data-row="2"]');
		await book.drag(spot, { x: spot.x + col.width * 2, y: spot.y + line.height });
		// What the editor holds moved: its own save says where the chart is now.
		await expect.poll(async () => (await book.part('xl/drawings/drawing1.xml')).includes('<xdr:from><xdr:col>8</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>171450</xdr:rowOff></xdr:from>')).toBe(true);
		await page.keyboard.press('Escape');
		await book.shadow().locator('[data-testid="xlsx-undo"]').click();
		await expect.poll(async () => (await book.part('xl/drawings/drawing1.xml')).includes('<xdr:from><xdr:col>6</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>')).toBe(true);
		// Its lower right corner is dragged two columns right and two rows down — the chart is made bigger — which the editor undoes as well.
		await clickOver(book, 9, 5);
		await expect(book.shadow().locator('[data-testid="xlsx-chart-resize-handle"]')).toHaveCount(8);
		await page.waitForTimeout(700);
		const corner = await book.shadow().locator('[data-testid="xlsx-chart-resize-handle"][data-handle="se"]').boundingBox();
		const wide = await book.box('[data-testid="xlsx-column-headers"] [data-col="10"]');
		const low = await book.box('[data-testid="xlsx-row-headers"] [data-row="5"]');
		const grip = { x: (corner?.x ?? 0) + (corner?.width ?? 0) / 2, y: (corner?.y ?? 0) + (corner?.height ?? 0) / 2 };
		await book.drag(grip, { x: grip.x + wide.width * 2, y: grip.y + low.height * 2 });
		await expect.poll(async () => /<xdr:to><xdr:col>14<\/xdr:col>/.test(await book.part('xl/drawings/drawing1.xml'))).toBe(true);
		await page.keyboard.press('Escape');
		await book.shadow().locator('[data-testid="xlsx-undo"]').click();
		await expect.poll(async () => (await book.part('xl/drawings/drawing1.xml')).includes('<xdr:to><xdr:col>12</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>11</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>')).toBe(true);
		// Deleted once the user says so: nothing of it is left, and the cells are selected again.
		await clickOver(book, 9, 5);
		await expect(book.button('删除图表')).toBeEnabled();
		await book.button('删除图表').click();
		await dialog(page).getByRole('button', { name: '删除' }).click();
		await statusSays(book, '删除了图表“图表 1”', 'info');
		expect(await book.book('charts')).toEqual([]);
		expect(drawingParts(await book.export())).toEqual([]);
		expect((await book.part('xl/worksheets/sheet1.xml'))).not.toContain('<drawing');
		expect((await book.book<{ chart: string | null }>('selection')).chart).toBeNull();
		await expect(book.button('删除图表')).toBeDisabled();
		await book.button('撤销').click();
		await expect.poll(async () => (await book.book<unknown[]>('charts')).length).toBe(1);
		expect(drawingParts(await book.export())).toEqual(['xl/charts/chart1.xml', 'xl/drawings/_rels/drawing1.xml.rels', 'xl/drawings/drawing1.xml']);
		// A chart kept by the file whose references name no sheet of it: the status line says its data cannot be read again, and reading
		// the cells again keeps what it cached.
		await book.open({ bytes: await withStaleChart() });
		await clickOver(book, 9, 5);
		await statusSays(book, 'Chart 1：柱形图，1 个系列，取自 Nope!$A$1:$A$2。有引用指向这个工作簿以外的地方或读不出来的位置，显示和保存的是文件里原有的数值', 'warning');
		await book.button('刷新图表数据').click();
		await statusSays(book, '刷新了 1 个图表的数据；Chart 1：有引用指向这个工作簿以外的地方或读不出来的位置，显示和保存的是文件里原有的数值', 'warning');
		expect(await book.part('xl/charts/chart1.xml')).toContain('<c:pt idx="0"><c:v>7</c:v></c:pt><c:pt idx="1"><c:v>8</c:v></c:pt>');
	});
});

/** The panel of a pivot table's fields, beside the grid. */
const panelOf = (page: Page): Locator => page.locator('.anyview-xlsx-pivot');
/** The chip of a field in that panel, by its name. */
const chipOf = (page: Page, name: string): Locator => panelOf(page).locator('.anyview-xlsx-pivot-chip').filter({ has: page.locator('.anyview-xlsx-pivot-name', { hasText: new RegExp(`^${name}$`) }) });

/**
 * Drags a field into a place of the panel — as the browser tells the page of a drag: begun on the chip, held and let go over the place, and
 * ended — and waits for the status line to say it was. The events are the page's own to make, by a drag's full course with a data store of its
 * own: a drag made by the test browser's pointer under a heavy load now and then begins and is never let go, and a drag made again then hangs
 * with it (the panel's own account of the first shows nothing after the beginning, and nothing at all of the next). That a chip can be taken
 * by a real pointer and let go over a real place is looked at once, in the first case of the chapter, by the pointer itself.
 */
async function dragField(page: Page, book: BookPage, name: string, place: string, said: string): Promise<void> {
	const made = await page.evaluate(
		([field, to]): boolean => {
			const panel = document.querySelector('.anyview-xlsx-pivot');
			const chip = panel && Array.from(panel.querySelectorAll<HTMLElement>('.anyview-xlsx-pivot-chip')).find((one) => one.querySelector('.anyview-xlsx-pivot-name')?.textContent === field);
			const zone = panel?.querySelector<HTMLElement>(`[data-place="${to}"]`);
			if (!chip || !zone) return false;
			const carried = new DataTransfer();
			const told = (target: HTMLElement, kind: string): void => {
				target.dispatchEvent(new DragEvent(kind, { bubbles: true, cancelable: true, dataTransfer: carried }));
			};
			told(chip, 'dragstart');
			told(zone, 'dragenter');
			told(zone, 'dragover');
			told(zone, 'drop');
			told(chip, 'dragend');
			return true;
		},
		[name, place] as const,
	);
	expect(made, `the panel has no field “${name}” and no place “${place}”`).toBe(true);
	await statusSays(book, said, 'info');
}

test.describe('pivot tables made, laid out and refreshed (chapter 09, X05)', () => {
	test('X05.1 a pivot table is made from 明细!A1:E5 on 汇总!A5 and laid out by dragging 地区 to rows, 产品 to columns and 金额 to values: 25, 40 and 65 as the grid shows and as the file keeps the table with its cache; C2 made 4 is said stale and refreshing shows 85; a row added and the data grown to E6 show 105; it all survives a save and a reopening, and comes away whole', async ({ page }) => {
		const book = new BookPage(page);
		await book.open();
		await book.select(DETAIL, range(0, 0, 4, 4));
		await book.button('插入透视表…').click();
		const form = dialog(page);
		expect(await form.locator('input[name="area"]').inputValue()).toBe('明细!A1:E5');
		await form.locator('input[name="at"]').fill('汇总!A5');
		await form.getByRole('button', { name: '插入' }).click();
		await statusSays(book, '插入了透视表“透视表1”（汇总!A5），取自 明细!A1:E5。在字段面板里把字段拖到行、列和值里', 'info');
		// The panel stands beside the grid, with the four places and the five fields not in any of them; the grid keeps most of the width.
		const panel = panelOf(page);
		await expect(panel).toBeVisible();
		await expect(panel.locator('.anyview-xlsx-pivot-zone')).toHaveCount(5);
		expect(await panel.locator('.anyview-xlsx-pivot-zone').evaluateAll((all) => all.map((one) => one.getAttribute('data-place')))).toEqual(['filters', 'columns', 'rows', 'values', 'none']);
		await expect(panel.locator('.anyview-xlsx-pivot-pool .anyview-xlsx-pivot-name')).toHaveText(['地区', '产品', '数量', '单价', '金额']);
		// The places are marked out and the fields shown as chips, where a theme gives the colours and where none does.
		expect(await panel.locator('[data-place="rows"]').evaluate((one) => getComputedStyle(one).borderTopStyle)).toBe('dashed');
		expect(await chipOf(page, '地区').evaluate((one) => getComputedStyle(one).borderTopWidth)).toBe('1px');
		const grid = await book.box('[data-testid="xlsx-scroll"]');
		const whole = await page.locator('.anyview-xlsx-editor').boundingBox();
		expect(whole).not.toBeNull();
		expect(grid.width).toBeGreaterThan((whole?.width ?? 0) * 0.55);
		// 地区 is dragged to rows by the pointer itself — the chip can be taken, and the place lets it go — then 产品 to columns and 金额 to values.
		await chipOf(page, '地区').dragTo(panel.locator('[data-place="rows"]'));
		await statusSays(book, '把“地区”放到行里（汇总!A5）', 'info');
		await dragField(page, book, '产品', 'columns', '把“产品”放到列里（汇总!A5）');
		await dragField(page, book, '金额', 'values', '把“金额”放到值里（汇总!A5:D8）');
		await expect(panel.locator('[data-place="rows"] .anyview-xlsx-pivot-name')).toHaveText(['地区']);
		await expect(panel.locator('[data-place="columns"] .anyview-xlsx-pivot-name')).toHaveText(['产品']);
		await expect(panel.locator('[data-place="values"] .anyview-xlsx-pivot-name')).toHaveText(['金额']);
		// A field of values says how it is added up.
		await expect(panel.locator('[data-place="values"] select')).toHaveValue('sum');
		// The handbook's figures, as the grid shows them: 65 in all, 40 for 华东 and 25 for 华北.
		const report = [
			['求和项:金额', '笔', '纸', '总计'],
			['华北', '10', '15', '25'],
			['华东', '20', '20', '40'],
			['总计', '30', '35', '65'],
		];
		expect(await book.shown(SUMMARY, range(4, 0, 7, 3))).toEqual(report);
		// What the file keeps: the table's definition, its cache with the records, the registration in the workbook and the sheet's reference to the table.
		const table = await book.part('xl/pivotTables/pivotTable1.xml');
		expect(table).toContain('<location ref="A5:D8" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/>');
		expect(table).toContain('<rowFields count="1"><field x="0"/></rowFields>');
		expect(table).toContain('<colFields count="1"><field x="1"/></colFields>');
		expect(table).toContain('<dataField name="求和项:金额" fld="4" subtotal="sum" baseField="0" baseItem="0"/>');
		expect(await book.part('xl/pivotCache/pivotCacheDefinition1.xml')).toContain('<worksheetSource ref="A1:E5" sheet="明细"/>');
		expect(await book.part('xl/pivotCache/pivotCacheRecords1.xml')).toContain('<r><x v="0"/><x v="0"/><n v="2"/><n v="10"/><n v="20"/></r>');
		expect(await book.part('xl/workbook.xml')).toContain('<pivotCaches count="1"><pivotCache cacheId="1" r:id="rId7"/></pivotCaches>');
		expect(await book.part('xl/worksheets/sheet2.xml')).toContain('<pivotTableParts count="1"><pivotTablePart r:id="rId1"/></pivotTableParts>');
		expect(await book.part('xl/worksheets/_rels/sheet2.xml.rels')).toContain('relationships/pivotTable" Target="../pivotTables/pivotTable1.xml"');
		// In the report the status line says what it shows and where its data is.
		await book.clickCell(0, 5);
		await statusSays(book, '透视表“透视表1”，行：地区，列：产品，值：求和（金额），取自 明细!A1:E5', 'info');
		// C2 is made 4 on the sheet of the data: the data changed, which the status line says, and the report shows the old figures until it is refreshed.
		await book.select(DETAIL, at(1, 2), true);
		await page.keyboard.type('4');
		await page.keyboard.press('Enter');
		await expect.poll(() => book.shown(DETAIL, at(1, 4))).toEqual([['40']]);
		await book.select(SUMMARY, at(5, 0));
		await statusSays(book, '透视表“透视表1”，行：地区，列：产品，值：求和（金额），取自 明细!A1:E5。数据变了，透视表还没有刷新', 'warning');
		expect(await book.shown(SUMMARY, at(7, 3))).toEqual([['65']]);
		await book.button('刷新透视表').click();
		await statusSays(book, '刷新了 1 个透视表', 'info');
		expect(await book.shown(SUMMARY, range(4, 0, 7, 3))).toEqual([
			['求和项:金额', '笔', '纸', '总计'],
			['华北', '10', '15', '25'],
			['华东', '40', '20', '60'],
			['总计', '50', '35', '85'],
		]);
		// A row is added to the data — 华南、笔、2、10 with its product — and the data is grown to A1:E6: 105, with 华南 among the rows.
		await book.select(DETAIL, at(5, 0), true);
		const editor = book.shadow().locator('[data-testid="xlsx-cell-editor"]');
		for (const [column, text] of [[0, '华南'], [1, '笔'], [2, '2'], [3, '10']] as const) {
			await book.clickCell(column, 5);
			await page.keyboard.press('F2');
			await editor.fill(text);
			await page.keyboard.press('Enter');
		}
		await book.clickCell(4, 5);
		await page.keyboard.type('=C6*D6');
		await page.keyboard.press('Enter');
		await expect.poll(() => book.shown(DETAIL, at(5, 4))).toEqual([['20']]);
		await book.select(SUMMARY, at(5, 0));
		await panelOf(page).getByRole('button', { name: '改数据区域…' }).click();
		const grown = dialog(page);
		await grown.locator('input[name="area"]').fill('明细!A1:E6');
		await grown.getByRole('button', { name: '确定' }).click();
		await statusSays(book, '透视表“透视表1”改为取自 明细!A1:E6，放在 汇总!A5（A5:D9）', 'info');
		expect(await book.shown(SUMMARY, range(4, 0, 8, 3))).toEqual([
			['求和项:金额', '笔', '纸', '总计'],
			['华北', '10', '15', '25'],
			['华东', '40', '20', '60'],
			['华南', '20', '', '20'],
			['总计', '70', '35', '105'],
		]);
		expect(await book.part('xl/pivotCache/pivotCacheDefinition1.xml')).toContain('<worksheetSource ref="A1:E6" sheet="明细"/>');
		// Saved and opened again, the table is there with its cache, to be laid out further and taken away.
		const saved = await book.bytes();
		expect([...(await book.export()).keys()].filter((one) => /pivot/.test(one)).sort()).toEqual(['xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels', 'xl/pivotCache/pivotCacheDefinition1.xml', 'xl/pivotCache/pivotCacheRecords1.xml', 'xl/pivotTables/_rels/pivotTable1.xml.rels', 'xl/pivotTables/pivotTable1.xml']);
		await book.load(saved);
		expect(await book.shown(SUMMARY, at(8, 3))).toEqual([['105']]);
		await book.clickCell(1, 6);
		await statusSays(book, '透视表“透视表1”，行：地区，列：产品，值：求和（金额），取自 明细!A1:E6', 'info');
		await book.button('删除透视表').click();
		await dialog(page).getByRole('button', { name: '删除' }).click();
		await statusSays(book, '删除了透视表“透视表1”', 'info');
		expect(await book.shown(SUMMARY, range(4, 0, 8, 3))).toEqual([
			['', '', '', ''],
			['', '', '', ''],
			['', '', '', ''],
			['', '', '', ''],
			['', '', '', ''],
		]);
		expect([...(await book.export()).keys()].filter((one) => /pivot/.test(one))).toEqual([]);
		expect(await book.part('xl/workbook.xml')).not.toContain('pivotCaches');
		await expect(panel).toHaveCount(0);
	});

	test('X05.2 how the values are added up is chosen in the panel — count and average give their own figures; a field dragged to 筛选 is kept in the file as a page field; a report is refused where it would cover what the sheet holds, and nothing of it is written; a table taken away is back by one undo, and the chart beside it is there through it all', async ({ page }) => {
		const book = new BookPage(page);
		await book.open();
		// A small block of its own on the sheet of the report, and a chart made from it, beside the place the report goes to.
		await book.select(SUMMARY, at(0, 0));
		for (const [row, column, text] of [[0, 4, '地区'], [0, 5, '金额'], [1, 4, '华北'], [1, 5, '25'], [2, 4, '华东'], [2, 5, '40']] as const) {
			await book.book('writeCell', [{ row, column }, text]);
		}
		await book.select(SUMMARY, range(0, 4, 2, 5));
		await book.button('插入图表…').click();
		await dialog(page).locator('input[name="at"]').fill('H2');
		await dialog(page).getByRole('button', { name: '插入' }).click();
		await expect.poll(async () => (await book.book<unknown[]>('charts')).length).toBe(1);
		await book.select(DETAIL, range(0, 0, 4, 4));
		await book.button('插入透视表…').click();
		await dialog(page).locator('input[name="at"]').fill('汇总!A5');
		await dialog(page).getByRole('button', { name: '插入' }).click();
		await statusSays(book, '插入了透视表“透视表1”（汇总!A5），取自 明细!A1:E5。在字段面板里把字段拖到行、列和值里', 'info');
		const panel = panelOf(page);
		await dragField(page, book, '地区', 'rows', '把“地区”放到行里（汇总!A5）');
		await dragField(page, book, '产品', 'columns', '把“产品”放到列里（汇总!A5）');
		await dragField(page, book, '金额', 'values', '把“金额”放到值里（汇总!A5:D8）');
		expect(await book.shown(SUMMARY, range(4, 0, 7, 3))).toEqual([
			['求和项:金额', '笔', '纸', '总计'],
			['华北', '10', '15', '25'],
			['华东', '20', '20', '40'],
			['总计', '30', '35', '65'],
		]);
		// The average keeps the sum and the count: 65 over 4 records is 16.25, and of the records with a pen 30 over 2 is 15.
		const aggregate = panel.locator('[data-place="values"] select');
		expect(await aggregate.locator('option').evaluateAll((ones) => ones.map((one) => [one.getAttribute('value'), one.textContent]))).toEqual([
			['sum', '求和'],
			['count', '计数'],
			['average', '平均'],
		]);
		await aggregate.selectOption('average');
		await statusSays(book, '“金额”改为平均（透视表“透视表1”）', 'info');
		expect(await book.shown(SUMMARY, range(4, 0, 7, 3))).toEqual([
			['平均值项:金额', '笔', '纸', '总计'],
			['华北', '10', '15', '12.5'],
			['华东', '20', '20', '20'],
			['总计', '15', '17.5', '16.25'],
		]);
		await aggregate.selectOption('count');
		await statusSays(book, '“金额”改为计数（透视表“透视表1”）', 'info');
		expect(await book.shown(SUMMARY, range(4, 0, 7, 3))).toEqual([
			['计数项:金额', '笔', '纸', '总计'],
			['华北', '1', '1', '2'],
			['华东', '1', '1', '2'],
			['总计', '2', '2', '4'],
		]);
		expect(await book.part('xl/pivotTables/pivotTable1.xml')).toContain('<dataField name="计数项:金额" fld="4" subtotal="count" baseField="0" baseItem="0"/>');
		// A field in 筛选 is a page field of the file: the report shows every record until one value is chosen.
		await dragField(page, book, '数量', 'filters', '把“数量”放到筛选里（汇总!A5:D8）');
		await expect(panel.locator('[data-place="filters"] .anyview-xlsx-pivot-name')).toHaveText(['数量']);
		expect(await book.shown(SUMMARY, range(4, 0, 7, 3))).toEqual([
			['计数项:金额', '笔', '纸', '总计'],
			['华北', '1', '1', '2'],
			['华东', '1', '1', '2'],
			['总计', '2', '2', '4'],
		]);
		expect(await book.part('xl/pivotTables/pivotTable1.xml')).toContain('<pageFields count="1"><pageField fld="2" hier="-1"/></pageFields>');
		await book.clickCell(1, 5);
		await statusSays(book, '透视表“透视表1”，筛选：数量，行：地区，列：产品，值：计数（金额），取自 明细!A1:E5', 'info');
		// A report over what the sheet holds is refused before anything is written: A1 is the merged heading and B2 the sum.
		await book.select(DETAIL, range(0, 0, 4, 4));
		await book.button('插入透视表…').click();
		await dialog(page).locator('input[name="at"]').fill('汇总!A1');
		await dialog(page).getByRole('button', { name: '插入' }).click();
		await expect.poll(async () => book.said()).toEqual({ text: '透视表要放在 A1，那里有合并单元格', tone: 'error' });
		expect((await book.book<unknown[]>('pivots', [SUMMARY])).length).toBe(1);
		expect(await book.shown(SUMMARY, at(0, 0))).toEqual([['销售汇总']]);
		expect(await book.cells(SUMMARY, at(1, 1))).toEqual([['=SUM(明细!E2:E5)']]);
		// Taken away, the table is back by one undo, its report and the chart with it.
		await book.select(SUMMARY, at(5, 0));
		expect((await book.book<unknown[]>('charts')).length).toBe(1);
		await book.button('删除透视表').click();
		await dialog(page).getByRole('button', { name: '删除' }).click();
		await statusSays(book, '删除了透视表“透视表1”', 'info');
		expect(await book.shown(SUMMARY, at(5, 0))).toEqual([['']]);
		await book.button('撤销', '历史').click();
		await expect.poll(async () => (await book.book<unknown[]>('pivots', [SUMMARY])).length).toBe(1);
		expect(await book.shown(SUMMARY, range(4, 0, 7, 3))).toEqual([
			['计数项:金额', '笔', '纸', '总计'],
			['华北', '1', '1', '2'],
			['华东', '1', '1', '2'],
			['总计', '2', '2', '4'],
		]);
		expect(await book.part('xl/pivotTables/pivotTable1.xml')).toContain('<pageFields count="1"><pageField fld="2" hier="-1"/></pageFields>');
		expect(await book.part('xl/workbook.xml')).toContain('<pivotCaches count="1">');
		const charts = await book.book<Array<{ part: string; stale: string | null }>>('charts');
		expect(charts.map((one) => [one.part, one.stale])).toEqual([['xl/charts/chart1.xml', null]]);
		expect((await book.export()).has('xl/charts/chart1.xml')).toBe(true);
	});
});

const NOTES = '说明';
const LOCKED = '锁定';
const PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const OFFICE_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const XDR = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
const CHART = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const MADE_UP = ['test', '1234'].join('');

/** A workbook of the regression sample with changes made in its parts by the plugin's own package tools. */
const regression = async (...changes: Change[]): Promise<Uint8Array> => changedBy(new Uint8Array(fixtureBytes('回归.xlsx')), ...changes);
/** Puts a chart and a laid-out pivot table on the sheet 「锁定」, on the sheet while it may still be changed. */
const withObjectsOnLocked: Change = (pkg) => {
	const model = { kind: 'bar' as const, title: '销量', legend: 'r' as const, categoryAxis: '地区', valueAxis: '', series: seriesFrom(pkg, DETAIL, { area: { first: { column: 1, row: 1 }, last: { column: 5, row: 5 } }, headerRow: true, categoryColumn: true }) };
	insertChart(pkg, { sheet: LOCKED, model, anchor: anchorBetween({ column: 7, row: 1 }, { column: 11, row: 9 }) });
	const pivot = insertPivot(pkg, { sheet: LOCKED, name: '', at: { column: 1, row: 5 }, source: { sheet: DETAIL, area: { first: { column: 1, row: 1 }, last: { column: 5, row: 5 } } }, layout: { filters: [], columns: [], rows: [], values: [] } });
	writePivot(pkg, pivot, { sheet: LOCKED, name: pivot.name, at: { column: 1, row: 5 }, source: { sheet: DETAIL, area: { first: { column: 1, row: 1 }, last: { column: 5, row: 5 } } }, layout: { filters: [], columns: [1], rows: [0], values: [{ field: 4, aggregate: 'sum' }] } });
};

type CellInFile = { formula: string | null; value: string | null; type: string | null };
/** What a file says of itself that the regression goes over; all of it read from the parts alone. */
type Audit = {
	sheets: Array<[number, string, string, string | null]>;
	names: Array<Array<string | null>>;
	cells: Record<string, CellInFile>;
	picture: { drawings: string[]; images: string[]; pictures: number[]; from: Array<Array<string | null>> };
	chart: Array<[number, number, number, Array<string | null>]>;
	pivot: { parts: string[]; location: string | null; rows: Array<string | null>; columns: Array<string | null>; data: unknown; source: Array<string | null>; records: number; caches: number; onSheet: number; links: string[] };
	protection: { sheets: Array<string | null>; workbook: string | null };
	notes: Record<string, unknown>;
};

/** What the file says of itself, read from its parts alone: apart from the editor, and apart from what the plugin keeps of the workbook. */
function audited(parts: Map<string, Uint8Array>): Audit {
	const rootOf = (part: string | null): XmlElement | null => {
		const one = part ? parts.get(part) : undefined;
		return one ? parseXml(new TextDecoder().decode(one), part ?? '').documentElement : null;
	};
	const all = (root: XmlElement | null, ns: string, tag: string): XmlElement[] => (root ? Array.from(root.getElementsByTagNameNS(ns, tag)) : []);
	const first = (root: XmlElement | null, ns: string, tag: string): XmlElement | null => all(root, ns, tag)[0] ?? null;
	const attr = (one: XmlElement | null, name: string): string | null => (one ? one.getAttribute(name) : null);
	/** A protection element as text, by the attributes that say what it protects, in a fixed order whatever order the file writes them in. */
	const PROTECTION_ATTRIBUTES = ['workbookPassword', 'password', 'algorithmName', 'hashValue', 'saltValue', 'spinCount', 'sheet', 'objects', 'scenarios', 'formatCells', 'formatColumns', 'formatRows', 'insertColumns', 'insertRows', 'insertHyperlinks', 'lockStructure', 'lockWindows'];
	const tagged = (one: XmlElement | null, tag: string): string | null => {
		if (!one) return null;
		return `<${tag}${PROTECTION_ATTRIBUTES.filter((named) => one.hasAttribute(named)).map((named) => ` ${named}="${one.getAttribute(named)}"`).join('')}/>`;
	};
	// Where a relationship leads, as a path from the root of the package.
	const relsOf = (part: string): Map<string, string> => {
		const cut = part.lastIndexOf('/');
		const folder = part.slice(0, cut);
		const out = new Map<string, string>();
		for (const rel of all(rootOf(`${folder}/_rels/${part.slice(cut + 1)}.rels`), PKG_REL, 'Relationship')) {
			const target = rel.getAttribute('Target') ?? '';
			const stack = folder.split('/');
			for (const piece of target.split('/')) {
				if (piece === '..') stack.pop();
				else if (piece !== '' && piece !== '.') stack.push(piece);
			}
			out.set(rel.getAttribute('Id') ?? '', stack.join('/'));
		}
		return out;
	};
	const workbook = rootOf('xl/workbook.xml');
	const workbookRels = relsOf('xl/workbook.xml');
	const sheets = all(first(workbook, MAIN, 'sheets'), MAIN, 'sheet').map((it): Audit['sheets'][number] => {
		const id = it.getAttributeNS(OFFICE_REL, 'id') || it.getAttribute('r:id') || '';
		return [Number(it.getAttribute('sheetId')), it.getAttribute('name') ?? '', it.getAttribute('state') ?? 'visible', workbookRels.get(id) ?? null];
	});
	const cell = (part: string | null, a1: string): CellInFile => {
		const found = all(rootOf(part), MAIN, 'c').find((it) => it.getAttribute('r') === a1) ?? null;
		return { formula: attr(first(found, MAIN, 'f'), 't') === 'shared' ? null : (first(found, MAIN, 'f')?.textContent ?? null), value: first(found, MAIN, 'v')?.textContent ?? null, type: attr(found, 't') };
	};
	const drawing = [...parts.keys()].filter((one) => /^xl\/drawings\/drawing\d+\.xml$/.test(one)).sort();
	const chartParts = [...parts.keys()].filter((one) => /^xl\/charts\/chart\d+\.xml$/.test(one)).sort();
	const pivotParts = [...parts.keys()].filter((one) => /pivot/i.test(one)).sort();
	const table = pivotParts.includes('xl/pivotTables/pivotTable1.xml') ? rootOf('xl/pivotTables/pivotTable1.xml') : null;
	const cache = pivotParts.includes('xl/pivotCache/pivotCacheDefinition1.xml') ? rootOf('xl/pivotCache/pivotCacheDefinition1.xml') : null;
	const records = pivotParts.includes('xl/pivotCache/pivotCacheRecords1.xml') ? rootOf('xl/pivotCache/pivotCacheRecords1.xml') : null;
	const summary = rootOf('xl/worksheets/sheet2.xml');
	const font = (one: ReturnType<typeof lookOf>): unknown => [one.font, one.size, one.bold, one.italic, one.color, one.fill, one.align];
	return {
		sheets,
		names: all(first(workbook, MAIN, 'definedNames'), MAIN, 'definedName').map((it): Audit['names'][number] => [it.getAttribute('name'), it.textContent]),
		cells: Object.fromEntries(
			([
				['明细!C2', 'xl/worksheets/sheet1.xml', 'C2'],
				['明细!E2', 'xl/worksheets/sheet1.xml', 'E2'],
				['明细!E5', 'xl/worksheets/sheet1.xml', 'E5'],
				['汇总!B2', 'xl/worksheets/sheet2.xml', 'B2'],
				['汇总!F2', 'xl/worksheets/sheet2.xml', 'F2'],
				['汇总!F3', 'xl/worksheets/sheet2.xml', 'F3'],
				['汇总!D8', 'xl/worksheets/sheet2.xml', 'D8'],
			] as const).map(([told, part, a1]): [string, CellInFile] => [told, cell(part, a1)]),
		),
		picture: {
			drawings: drawing,
			images: [...parts.keys()].filter((one) => /^xl\/media\//.test(one)).sort(),
			pictures: drawing.map((one) => all(rootOf(one), XDR, 'pic').length),
			// Where the first thing pinned stands, as the drawing counts cells: from 0.
			from: drawing.map((one) => [first(first(rootOf(one), XDR, 'from'), XDR, 'col')?.textContent ?? null, first(first(rootOf(one), XDR, 'from'), XDR, 'row')?.textContent ?? null]),
		},
		chart: chartParts.map((one) => [all(rootOf(one), CHART, 'barChart').length, all(rootOf(one), CHART, 'lineChart').length, all(rootOf(one), CHART, 'pieChart').length, all(first(rootOf(one), CHART, 'numCache'), CHART, 'pt').map((it) => it.textContent)]),
		pivot: {
			parts: pivotParts,
			location: attr(first(table, MAIN, 'location'), 'ref'),
			rows: all(first(table, MAIN, 'rowFields'), MAIN, 'field').map((it) => it.getAttribute('x')),
			columns: all(first(table, MAIN, 'colFields'), MAIN, 'field').map((it) => it.getAttribute('x')),
			data: all(table, MAIN, 'dataField').map((it) => [it.getAttribute('name'), it.getAttribute('fld'), it.getAttribute('subtotal')]),
			source: [attr(first(cache, MAIN, 'worksheetSource'), 'ref'), attr(first(cache, MAIN, 'worksheetSource'), 'sheet')],
			records: all(records, MAIN, 'r').length,
			caches: all(workbook, MAIN, 'pivotCache').length,
			onSheet: all(summary, MAIN, 'pivotTablePart').length,
			// What the sheet's own relationships lead to, among its drawing and its tables.
			links: [...relsOf('xl/worksheets/sheet2.xml').values()].filter((one) => /pivotTable|drawing/.test(one)),
		},
		protection: {
			sheets: sheets.map((one) => tagged(first(rootOf(one[3]), MAIN, 'sheetProtection'), 'sheetProtection')),
			workbook: tagged(first(workbook, MAIN, 'workbookProtection'), 'workbookProtection'),
		},
		notes: { A1: font(lookOf(parts, 'xl/worksheets/sheet3.xml', 'A1')), A3: font(lookOf(parts, 'xl/worksheets/sheet3.xml', 'A3')) },
	};
}

test.describe('the whole gone over again: saved twice in turn, read apart, and what is kept or refused (chapter 09, X06)', () => {
	const report = [
		['求和项:金额', '笔', '纸', '总计'],
		['华北', '10', '15', '25'],
		['华东', '40', '20', '60'],
		['总计', '50', '35', '85'],
	];

	test('X06.1 everything of the chapter in one workbook, saved twice in turn — the figures changed and saved, then the font of another sheet changed and saved — and the file read apart from the editor each time: sheets by id, formulas, values, names, the picture and the chart, the pivot table and its links, and the protection, all as they should be, the first save kept whole in the second', async ({ page }) => {
		const book = new BookPage(page);
		await book.open({ bytes: await regression(protectLocked) });
		// A chart of the regions, beside the picture; a pivot table from the data, under the heading.
		await book.select(SUMMARY, range(0, 4, 2, 5));
		await book.button('插入图表…').click();
		await dialog(page).locator('input[name="at"]').fill('H4');
		await dialog(page).getByRole('button', { name: '插入' }).click();
		await statusSays(book, '插入了柱形图“图表 1”（H4:N14），1 个系列', 'info');
		await book.select(DETAIL, range(0, 0, 4, 4));
		await book.button('插入透视表…').click();
		await dialog(page).locator('input[name="at"]').fill('汇总!A5');
		await dialog(page).getByRole('button', { name: '插入' }).click();
		await statusSays(book, '插入了透视表“透视表1”（汇总!A5），取自 明细!A1:E5。在字段面板里把字段拖到行、列和值里', 'info');
		await dragField(page, book, '地区', 'rows', '把“地区”放到行里（汇总!A5）');
		await dragField(page, book, '产品', 'columns', '把“产品”放到列里（汇总!A5）');
		await dragField(page, book, '金额', 'values', '把“金额”放到值里（汇总!A5:D8）');
		expect(await book.shown(SUMMARY, range(4, 0, 7, 3))).toEqual([
			['求和项:金额', '笔', '纸', '总计'],
			['华北', '10', '15', '25'],
			['华东', '20', '20', '40'],
			['总计', '30', '35', '65'],
		]);
		// The figures change, and the pivot table is refreshed: 85.
		await book.select(DETAIL, at(1, 2), true);
		await page.keyboard.type('4');
		await page.keyboard.press('Enter');
		await expect.poll(() => book.shown(DETAIL, at(1, 4))).toEqual([['40']]);
		await book.select(SUMMARY, at(5, 0));
		await statusSays(book, '透视表“透视表1”，行：地区，列：产品，值：求和（金额），取自 明细!A1:E5。数据变了，透视表还没有刷新', 'warning');
		await book.button('刷新透视表').click();
		await statusSays(book, '刷新了 1 个透视表', 'info');
		expect(await book.shown(SUMMARY, range(4, 0, 7, 3))).toEqual(report);
		// The first save.
		const first = audited(await book.export());
		const protection = `<sheetProtection password="${legacyHash(MADE_UP)}" sheet="1" objects="1" scenarios="1"/>`;
		expect(first.sheets).toEqual([
			[1, DETAIL, 'visible', 'xl/worksheets/sheet1.xml'],
			[2, SUMMARY, 'visible', 'xl/worksheets/sheet2.xml'],
			[3, NOTES, 'visible', 'xl/worksheets/sheet3.xml'],
			[4, LOCKED, 'visible', 'xl/worksheets/sheet4.xml'],
			[5, HIDDEN, 'hidden', 'xl/worksheets/sheet5.xml'],
		]);
		expect(first.names).toEqual([
			['总额', "'汇总'!$B$2"],
			['销量', "'明细'!$A$1:$E$5"],
		]);
		expect(first.cells).toEqual({
			'明细!C2': { formula: null, value: '4', type: null },
			'明细!E2': { formula: 'C2*D2', value: '40', type: null },
			'明细!E5': { formula: 'C5*D5', value: '10', type: null },
			'汇总!B2': { formula: 'SUM(明细!E2:E5)', value: '85', type: null },
			'汇总!F2': { formula: 'SUMIF(明细!$A$2:$A$5,E2,明细!$E$2:$E$5)', value: '25', type: null },
			'汇总!F3': { formula: 'SUMIF(明细!$A$2:$A$5,E3,明细!$E$2:$E$5)', value: '60', type: null },
			'汇总!D8': { formula: null, value: '85', type: null },
		});
		expect(first.picture).toEqual({ drawings: ['xl/drawings/drawing1.xml'], images: ['xl/media/image1.png'], pictures: [1], from: [['8', '1']] });
		expect(first.chart).toEqual([[1, 0, 0, ['25', '60']]]);
		expect(first.pivot).toEqual({
			parts: ['xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels', 'xl/pivotCache/pivotCacheDefinition1.xml', 'xl/pivotCache/pivotCacheRecords1.xml', 'xl/pivotTables/_rels/pivotTable1.xml.rels', 'xl/pivotTables/pivotTable1.xml'],
			location: 'A5:D8',
			rows: ['0'],
			columns: ['1'],
			data: [['求和项:金额', '4', 'sum']],
			source: ['A1:E5', DETAIL],
			records: 4,
			caches: 1,
			onSheet: 1,
			links: ['xl/drawings/drawing1.xml', 'xl/pivotTables/pivotTable1.xml'],
		});
		expect(first.protection).toEqual({ sheets: [null, null, null, protection, null], workbook: null });
		expect(first.notes).toEqual({
			A1: ['Calibri', 11, false, false, null, null, []],
			A3: ['Calibri', 11, false, false, null, null, []],
		});
		// The font of another sheet, which has nothing to do with the figures — and the second save.
		await book.select(NOTES, range(0, 0, 2, 0));
		await book.button('字体和颜色…').click();
		const look = dialog(page);
		expect(await look.locator('select[name="font"] option').evaluateAll((ones) => ones.map((one) => one.textContent).slice(0, 4))).toEqual(['（不改）', 'Calibri', 'Arial', 'Cambria']);
		await look.locator('select[name="font"]').selectOption('SimHei（黑体）');
		await look.locator('input[name="size"]').fill('14');
		await look.locator('select[name="bold"]').selectOption('on');
		await look.locator('select[name="textColor"]').selectOption('#ff0000');
		await look.getByRole('button', { name: '应用' }).click();
		await statusSays(book, '改了 A1:A3 的字体、字号、粗体、文字颜色', 'info');
		const second = audited(await book.export());
		// Everything of the first save is in the second, and the font with it.
		expect(second).toEqual({ ...first, notes: { A1: ['SimHei', 14, true, false, '#ff0000', null, []], A3: ['SimHei', 14, true, false, '#ff0000', null, []] } });
		// Saved and opened again, it is all there.
		await book.load(await book.bytes());
		expect(await book.shown(SUMMARY, range(4, 0, 7, 3))).toEqual(report);
		expect(await book.cells(DETAIL, range(1, 2, 1, 4))).toEqual([['4', '10', '=C2*D2']]);
		expect(await book.book('definedNames')).toMatchObject([
			{ name: '总额' },
			{ name: '销量' },
		]);
	});

	test('X06.2 what is kept of a workbook with what the editor does not wholly read: a link to a workbook outside, formulas that fill several cells, and extensions no one here reads are there after a change and a save, each as it was; the outside workbook is not read and its stored result stays', async ({ page }) => {
		const book = new BookPage(page);
		// The link.
		const linked = await changedBy(new Uint8Array(fixtureBytes('销量.xlsx')), withLink);
		await book.open({ bytes: linked });
		expect(await book.shown(DETAIL, range(11, 5, 11, 6))).toEqual([['7', '14']]);
		await book.select(DETAIL, at(1, 2), true);
		await page.keyboard.type('4');
		await page.keyboard.press('Enter');
		await expect.poll(() => book.shown(DETAIL, at(1, 4))).toEqual([['40']]);
		const linkParts = await book.export();
		expect([...linkParts.keys()].filter((one) => /external/.test(one)).sort()).toEqual(['xl/externalLinks/_rels/externalLink1.xml.rels', 'xl/externalLinks/externalLink1.xml']);
		expect(textOf(linkParts, 'xl/externalLinks/externalLink1.xml')).toContain('<cell r="A1"><v>7</v></cell>');
		expect(textOf(linkParts, 'xl/externalLinks/_rels/externalLink1.xml.rels')).toContain('Target="file:///C:\\data\\outside.xlsx" TargetMode="External"');
		expect(textOf(linkParts, 'xl/workbook.xml')).toContain('<externalReferences><externalReference r:id=');
		expect(textOf(linkParts, 'xl/worksheets/sheet1.xml')).toContain('<c r="F12"><f>[1]Sheet1!$A$1</f><v>7</v></c>');
		expect(textOf(linkParts, 'xl/worksheets/sheet1.xml')).toContain('<c r="G12"><f>F12*2</f><v>14</v></c>');
		// Formulas that fill several cells.
		await book.load(await changedBy(new Uint8Array(fixtureBytes('销量.xlsx')), withArrays));
		expect(await book.shown(DETAIL, range(7, 7, 7, 7))).toEqual([['20']]);
		expect(await book.shown(DETAIL, range(11, 6, 12, 6))).toEqual([['华东'], ['华北']]);
		await book.select(DETAIL, at(1, 2), true);
		await page.keyboard.type('4');
		await page.keyboard.press('Enter');
		await expect.poll(() => book.shown(DETAIL, at(1, 4))).toEqual([['40']]);
		await expect.poll(() => book.shown(DETAIL, at(7, 7))).toEqual([['40']]);
		const arraySheet = textOf(await book.export(), 'xl/worksheets/sheet1.xml').replace(/>\s+</g, '><');
		expect(arraySheet).toContain('<f t="array" ref="H8">SUM(IF((A2:A5=&quot;华东&quot;)*(B2:B5=&quot;笔&quot;),C2:C5*D2:D5,0))</f><v>40</v>');
		expect(arraySheet).toMatch(/<c r="G12" t="str"><f t="array" ref="G12:G13">(_xlfn\._xlws\.)?SORT\(A2:A3\)<\/f><v>[^<]+<\/v><\/c>/);
		// Not written into alone: a cell inside the formula of two cells is left as it is, and why is said; the one cell of the formula of one cell is
		// the whole of it, and may be changed.
		await book.select(DETAIL, at(12, 6));
		await expect.poll(async () => (await book.said()).text).toContain('数组公式');
		await book.select(DETAIL, at(7, 7));
		expect(await book.said()).toMatchObject({ tone: 'info' });
		expect((await book.said()).text).not.toContain('数组公式');
		// Extensions.
		await book.load(await changedBy(new Uint8Array(fixtureBytes('销量.xlsx')), withExtension));
		await book.select(DETAIL, at(1, 2), true);
		await page.keyboard.type('4');
		await page.keyboard.press('Enter');
		await expect.poll(() => book.shown(DETAIL, at(1, 4))).toEqual([['40']]);
		const extended = await book.export();
		const extendedSheet = textOf(extended, 'xl/worksheets/sheet1.xml');
		for (const kept of ['<x14:conditionalFormatting', '<xm:sqref>B2:B5</xm:sqref>', 'uri="{11111111-2222-3333-4444-555555555555}"', 'KEEP-SHEET']) expect(extendedSheet).toContain(kept);
		expect(textOf(extended, 'xl/workbook.xml')).toContain('KEEP-BOOK');
	});

	test('X06.3 a sheet protected with a made-up word is not written to by any of the controls, nor is the structure of a workbook that is locked; each is refused with why, and the protection is as it was', async ({ page }) => {
		const book = new BookPage(page);
		await book.open({ bytes: await regression(protectLocked) });
		expect((await book.catalog()).map((one) => [one.name, one.editable])).toEqual([[DETAIL, true], [SUMMARY, true], [NOTES, true], [LOCKED, false], [HIDDEN, true]]);
		const refused = (run: () => Promise<unknown>, why: RegExp): Promise<void> => expect(run()).rejects.toThrow(why);
		const guard = /受保护|不能写入|保护/;
		await book.select(LOCKED, range(0, 0, 2, 1));
		// The controls of the plugin's own that change the file.
		await refused(() => book.book('sort', [{ first: { column: 1, row: 1 }, last: { column: 2, row: 3 } }, [{ column: 0, order: 'ascending' }], false]), guard);
		await refused(() => book.book('filter', [{ first: { column: 1, row: 1 }, last: { column: 2, row: 3 } }, [{ column: 1, condition: { kind: 'values', values: ['x'], blanks: false } }]]), guard);
		await refused(() => book.book('filter', [{ first: { column: 1, row: 1 }, last: { column: 2, row: 3 } }, []]), guard);
		await refused(() => book.book('setValidation', [null, { kind: 'number', whole: true, limit: { operator: 'between', low: '1', high: '3' } }, false]), guard);
		await refused(() => book.book('setValidation', [null, null, false]), guard);
		await refused(() => book.book('addCondition', [{ comparison: 'greaterThan', values: [1], fill: '#ffff00' }]), guard);
		await refused(() => book.book('clearConditions', []), guard);
		await refused(() => book.book('insertRows', ['above']), guard);
		await refused(() => book.book('insertColumns', ['left']), guard);
		await refused(() => book.book('deleteRows', []), guard);
		await refused(() => book.book('deleteColumns', []), guard);
		await refused(() => book.book('setColumnWidth', [20]), guard);
		await refused(() => book.book('setRowHeight', [30]), guard);
		await refused(() => book.book('freeze', ['rows']), guard);
		await refused(() => book.book('insertChart', ['bar', '图表', 'r', 'default', null, 'D1']), guard);
		await refused(() => book.book('insertPivot', [{ sheet: LOCKED, name: '', at: { column: 1, row: 6 }, source: { sheet: DETAIL, area: { first: { column: 1, row: 1 }, last: { column: 5, row: 5 } } }, layout: { filters: [], columns: [], rows: [], values: [] } }]), guard);
		// Through the toolbar, the same — said before any dialog opens.
		await book.select(LOCKED, range(0, 0, 2, 1));
		for (const label of ['排序…', '筛选…', '数据验证…', '条件格式…', '列宽…', '行高…', '字体和颜色…', '插入图表…']) {
			await book.button(label).click();
			await expect(dialog(page)).toHaveCount(0);
			await expect.poll(async () => (await book.said()).tone).toBe('error');
			expect((await book.said()).text).toMatch(guard);
		}
		// Those the engine carries out refuse it by their own rule.
		await book.select(LOCKED, range(0, 0, 2, 1));
		await refused(() => book.book('merge', []), guard);
		await refused(() => book.book('clear', []), guard);
		await refused(() => book.book('setNumberFormat', [{ type: 'custom', pattern: '@' }]), guard);
		await refused(() => book.book('setLook', [{ bold: true }]), guard);
		// Nothing was written: the sheet and its protection are as they were, and the editor still answers.
		const after = audited(await book.export());
		const protection = `<sheetProtection password="${legacyHash(MADE_UP)}" sheet="1" objects="1" scenarios="1"/>`;
		expect(after.protection).toEqual({ sheets: [null, null, null, protection, null], workbook: null });
		expect(await book.cells(LOCKED, range(0, 0, 1, 1))).toEqual([['受保护的工作表', ''], ['', '这一格没有锁']]);
		expect(await book.book('freezeState')).toEqual({ columns: 0, rows: 0 });
		// A chart and a pivot table the sheet had before it was protected: not refreshed, changed or taken away through the controls.
		await book.load(await regression(withObjectsOnLocked, protectLocked));
		await book.select(LOCKED, at(5, 0));
		// Said at once, before any confirmation is asked for.
		for (const label of ['刷新透视表', '删除透视表']) {
			await book.button(label).click();
			await expect(dialog(page)).toHaveCount(0);
			await expect.poll(async () => (await book.said()).tone).toBe('error');
			expect((await book.said()).text).toMatch(guard);
		}
		expect((await book.shown(LOCKED, range(4, 0, 7, 3)))[3]).toEqual(['总计', '30', '35', '65']);
		await book.select(LOCKED, at(0, 0));
		const spot = await book.middle(9, 5);
		await page.mouse.click(spot.x, spot.y);
		await expect.poll(async () => (await book.book<{ chart: string | null }>('selection')).chart).toContain('drawing');
		await book.button('图表…').click();
		await expect(dialog(page)).toHaveCount(0);
		await expect.poll(async () => (await book.said()).tone).toBe('error');
		expect((await book.said()).text).toMatch(guard);
		await book.button('删除图表').click();
		await expect(dialog(page)).toHaveCount(0);
		await expect.poll(async () => (await book.said()).tone).toBe('error');
		expect((await book.said()).text).toMatch(guard);
		const kept = audited(await book.export());
		// The chart keeps its kind and its first series' values — the quantities — and the pivot table where it is.
		expect(kept.chart).toEqual([[1, 0, 0, ['2', '3', '4', '1']]]);
		expect(kept.pivot.location).toBe('A5:D8');
		expect(kept.protection.sheets[3]).toBe(protection);
		// A workbook whose structure is locked: its sheets stay as they are.
		await book.load(await regression(lockStructure));
		await book.select(DETAIL, at(0, 0));
		for (const run of [
			() => book.book('insertSheet', ['测试']),
			() => book.book('copySheet', ['副本']),
			() => book.book('deleteSheet', []),
			() => book.book('renameSheet', ['明细二']),
			() => book.book('moveSheet', [1]),
			() => book.book('hideSheet', []),
			() => book.book('showSheet', [HIDDEN]),
		]) {
			await refused(run, /结构受保护/);
		}
		expect(await book.sheetNames()).toEqual([DETAIL, SUMMARY, NOTES, LOCKED, HIDDEN]);
		// What is of a sheet and not of the structure still goes on.
		await book.select(DETAIL, at(1, 2), true);
		await page.keyboard.type('4');
		await page.keyboard.press('Enter');
		await expect.poll(() => book.shown(DETAIL, at(1, 4))).toEqual([['40']]);
		const locked = audited(await book.export());
		expect(locked.protection.workbook).toBe(`<workbookProtection workbookPassword="${legacyHash(MADE_UP)}" lockStructure="1"/>`);
		expect(locked.cells['明细!E2']).toEqual({ formula: 'C2*D2', value: '40', type: null });
	});
});

test.describe('on a phone', () => {
	test.use({ viewport: { width: 390, height: 844 }, hasTouch: true, isMobile: true });

	test('X03.3 on a phone the sorting, the filtering and the rules are behind “更多…”, and do by a tap what they do by a click', async ({ page }) => {
		const book = new BookPage(page);
		await book.open();
		await expect(book.button('筛选…')).toBeHidden();
		await book.select(DETAIL, at(1, 0));
		await book.button('更多…').tap();
		await book.button('筛选…').tap();
		const values = dialog(page);
		await dialog(page).getByRole('button', { name: '确定' }).tap();
		await values.getByLabel('华东（2 行）').tap();
		await values.getByRole('button', { name: '显示这些行' }).tap();
		await expectRows(page, ['0', '1', '3'], ['2', '4']);
		// The rows behind the button are folded before the workbook is shown again, so the grid has room to paint it.
		await expect(book.button('更多…')).toHaveAttribute('aria-expanded', 'false');
		expect((await book.box('[data-testid="xlsx-grid"]')).height).toBeGreaterThan(100);
		expect(await book.shown('汇总', at(1, 1))).toEqual([['65']]);
		await book.button('更多…').tap();
		await book.button('清除筛选').tap();
		await expectRows(page, ['0', '1', '2', '3', '4']);
		await book.button('更多…').tap();
		await book.select(DETAIL, range(1, 1, 4, 1));
		await book.button('数据验证…').tap();
		await dialog(page).locator('input[name="source"]').fill('笔,纸');
		await dialog(page).getByRole('button', { name: '确定' }).tap();
		await statusSays(book, 'B2:B5 只能填这些值：笔、纸', 'info');
		await book.select(DETAIL, at(1, 1));
		await book.button('更多…').tap();
		await book.button('从列表选择…').tap();
		expect(await dialog(page).locator('[role="menuitem"]').allTextContents()).toEqual(['笔', '纸']);
		await dialog(page).getByRole('menuitem', { name: '纸', exact: true }).tap();
		await statusSays(book, '在 B2 填入了 纸', 'info');
	});

	test('X04.3 on a phone the charts are behind “更多…”; one is made by a tap, put under the data where the narrow grid shows it, drawn, selected by a tap and deleted by a tap', async ({ page }) => {
		const book = new BookPage(page);
		await book.open();
		await expect(book.button('插入图表…')).toBeHidden();
		await book.select(DETAIL, range(0, 0, 4, 4));
		await book.button('更多…').tap();
		await book.button('插入图表…').tap();
		// The grid is narrow: with no place named, the chart goes under the data and not to the right of it, where none of it would be on the screen.
		await expect(dialog(page).locator('input[name="at"]')).toHaveAttribute('placeholder', '如 B7');
		await dialog(page).getByRole('button', { name: '插入' }).tap();
		await statusSays(book, '插入了柱形图“图表 1”（B7:H17），3 个系列', 'info');
		expect((await book.book<Array<{ anchor: { from: { column: number; row: number }; to: { column: number; row: number } } }>>('charts'))[0]?.anchor).toEqual({
			from: { column: 1, row: 6, columnOffset: 0, rowOffset: 0 },
			to: { column: 7, row: 16, columnOffset: 0, rowOffset: 0 },
		});
		// The rows behind the button are folded before the chart is drawn, so the grid has room to paint it, and it is painted on the screen.
		await expect(book.button('更多…')).toHaveAttribute('aria-expanded', 'false');
		expect((await book.box('[data-testid="xlsx-grid"]')).height).toBeGreaterThan(100);
		await expect.poll(async () => barsOf(await topsOf(book, '#a5a5a5', 1, 4, 6, 16)).length).toBeGreaterThanOrEqual(2);
		// Tapped, it is selected, and its controls are used by taps as well.
		const spot = await book.middle(3, 9);
		await page.touchscreen.tap(spot.x, spot.y);
		await expect.poll(async () => (await book.book<{ chart: string | null }>('selection')).chart).toBe('xl/drawings/drawing1.xml#0');
		await expect(book.shadow().locator('[data-testid="xlsx-chart-selection"]')).toHaveCount(1);
		await statusSays(book, '图表 1：柱形图，3 个系列，取自 明细!$C$2:$C$5、明细!$D$2:$D$5、明细!$E$2:$E$5', 'info');
		await book.button('更多…').tap();
		await book.button('删除图表').tap();
		await dialog(page).getByRole('button', { name: '删除' }).tap();
		await statusSays(book, '删除了图表“图表 1”', 'info');
		expect(await book.book('charts')).toEqual([]);
		expect(drawingParts(await book.export())).toEqual([]);
	});

	test('X05.3 on a phone the pivot table is behind “更多…”; its fields go to their places by the “移至…” button, as a tap cannot drag, and the figures are those of the desktop; the panel is above the grid and is closed by its own button and opened again by the control', async ({ page }) => {
		const book = new BookPage(page);
		await book.open();
		await expect(book.button('插入透视表…')).toBeHidden();
		await book.select(DETAIL, range(0, 0, 4, 4));
		await book.button('更多…').tap();
		await book.button('插入透视表…').tap();
		await expect(dialog(page).locator('input[name="area"]')).toHaveValue('明细!A1:E5');
		await dialog(page).locator('input[name="at"]').fill('汇总!A5');
		await dialog(page).getByRole('button', { name: '插入' }).tap();
		await statusSays(book, '插入了透视表“透视表1”（汇总!A5），取自 明细!A1:E5。在字段面板里把字段拖到行、列和值里', 'info');
		// The panel is over the grid, not beside it, and takes less than half of the room.
		const panel = panelOf(page);
		await expect(panel).toBeVisible();
		const host = await page.locator('#office-host').boundingBox();
		const box = await panel.boundingBox();
		const grid = await book.box('[data-testid="xlsx-grid"]');
		expect(host).not.toBeNull();
		expect(box).not.toBeNull();
		expect(box?.y ?? 0).toBeGreaterThanOrEqual((host?.y ?? 0) - 1);
		expect((box?.y ?? 0) + (box?.height ?? 0)).toBeLessThanOrEqual(grid.y + 1);
		expect(box?.height ?? 0).toBeLessThanOrEqual((host?.height ?? 0) * 0.4 + 1);
		expect(grid.height).toBeGreaterThan(100);
		// A field is moved by the button beside it: the menu names each place it can go to.
		const move = async (name: string, to: string): Promise<void> => {
			await chipOf(page, name).getByRole('button', { name: `把“${name}”移到别的位置` }).tap();
			await expect(dialog(page).getByRole('menuitem')).toHaveText(['移到筛选', '移到列', '移到行', '移到值']);
			await dialog(page).getByRole('menuitem', { name: to, exact: true }).tap();
		};
		await move('地区', '移到行');
		await statusSays(book, '把“地区”放到行里（汇总!A5）', 'info');
		await move('产品', '移到列');
		await statusSays(book, '把“产品”放到列里（汇总!A5）', 'info');
		await move('金额', '移到值');
		await statusSays(book, '把“金额”放到值里（汇总!A5:D8）', 'info');
		expect(await book.shown(SUMMARY, range(4, 0, 7, 3))).toEqual([
			['求和项:金额', '笔', '纸', '总计'],
			['华北', '10', '15', '25'],
			['华东', '20', '20', '40'],
			['总计', '30', '35', '65'],
		]);
		// From a place, the menu offers the other places and to take the field out; the figures are the same by the other way round.
		await chipOf(page, '产品').getByRole('button', { name: '把“产品”移到别的位置' }).tap();
		await dialog(page).getByRole('menuitem', { name: '移到行', exact: true }).tap();
		await statusSays(book, '把“产品”放到行里（汇总!A5:C12）', 'info');
		expect(await book.shown(SUMMARY, range(4, 0, 11, 2))).toEqual([
			['求和项:金额', '', '求和项:金额'],
			['华北', '笔', '10'],
			['', '纸', '15'],
			['华北 汇总', '', '25'],
			['华东', '笔', '20'],
			['', '纸', '20'],
			['华东 汇总', '', '40'],
			['总计', '', '65'],
		]);
		await chipOf(page, '产品').getByRole('button', { name: '把“产品”移到别的位置' }).tap();
		await dialog(page).getByRole('menuitem', { name: '移到列', exact: true }).tap();
		await statusSays(book, '把“产品”放到列里（汇总!A5:D8）', 'info');
		// The panel is closed by its button, and opened again by the control behind “更多…”.
		await panel.getByRole('button', { name: '关闭' }).tap();
		await expect(panel).toHaveCount(0);
		expect((await book.box('[data-testid="xlsx-grid"]')).height).toBeGreaterThan((host?.height ?? 0) / 2);
		await book.button('更多…').tap();
		await book.button('字段面板').tap();
		await expect(panelOf(page)).toBeVisible();
		await expect(panelOf(page).locator('[data-place="rows"] .anyview-xlsx-pivot-name')).toHaveText(['地区']);
		await book.button('更多…').tap();
		await book.button('刷新透视表').tap();
		await statusSays(book, '刷新了 1 个透视表', 'info');
		expect(await book.shown(SUMMARY, at(7, 3))).toEqual([['65']]);
	});

	test('X01.2 a cell is tapped and edited in the formula bar; the controls do by a tap what they do by a click, with those used least behind one button', async ({ page }) => {
		const book = new BookPage(page);
		await book.open();
		// The grid keeps most of the room.
		const grid = await book.box('[data-testid="xlsx-grid"]');
		const host = await page.locator('#office-host').boundingBox();
		expect(host).not.toBeNull();
		expect(grid.height).toBeGreaterThan((host?.height ?? 0) / 2);
		const spot = await book.middle(1, 2);
		await page.touchscreen.tap(spot.x, spot.y);
		await expect.poll(() => book.selection()).toEqual([DETAIL, 2, 1, 2, 1]);
		const editor = book.shadow().locator('[data-testid="xlsx-cell-editor"]');
		await expect(editor).toHaveCount(0);
		// Editing is in the formula bar: tapped, typed, confirmed.
		const formula = book.shadow().locator('[data-testid="xlsx-formula-input"]');
		await formula.tap();
		await formula.fill('=B2&B2');
		await formula.press('Enter');
		await expect.poll(() => book.cells(DETAIL, at(2, 1))).toEqual([['=B2&B2']]);
		expect(await book.shown(DETAIL, at(2, 1))).toEqual([['笔笔']]);
		// The rows behind the one button.
		const more = book.tools().locator('.anyview-xlsx-more');
		await expect(more).toBeHidden();
		await expect(book.button('↑ 上方插入行')).toBeHidden();
		await expect(book.button('复制', '剪贴板')).toBeVisible();
		await book.button('更多…').tap();
		await expect(more).toBeVisible();
		await expect(book.button('收起')).toHaveAttribute('aria-expanded', 'true');
		await book.select(DETAIL, at(2, 0));
		await book.button('↑ 上方插入行').click();
		await expect.poll(() => book.cells(DETAIL, range(1, 0, 3, 0))).toEqual([['华东'], [''], ['华北']]);
		// While those rows are shown the grid has no height, and a workbook shown in place of this one is painted by the grid: they are folded before the editor is asked.
		await expect(more).toBeHidden();
		await expect(book.button('更多…')).toHaveAttribute('aria-expanded', 'false');
		expect((await book.box('[data-testid="xlsx-grid"]')).height).toBeGreaterThan((host?.height ?? 0) / 2);
		await book.button('撤销', '历史').click();
		await expect.poll(() => book.cells(DETAIL, range(1, 0, 3, 0))).toEqual([['华东'], ['华北'], ['华东']]);
		// Shown and hidden again by the button.
		await book.button('更多…').tap();
		await expect(more).toBeVisible();
		await book.button('收起').tap();
		await expect(more).toBeHidden();
		// Copy and paste by a tap.
		await book.select(DETAIL, range(1, 0, 1, 1));
		await book.button('复制', '剪贴板').click();
		await book.select(DETAIL, at(1, 6));
		await book.button('粘贴', '剪贴板').click();
		expect((await said(book)).text).toBe('粘贴了 1 行 2 列');
		expect(await book.cells(DETAIL, range(1, 6, 1, 7))).toEqual([['华东', '笔']]);
	});

	test('X06.4 on a phone the same is done by taps and buttons: a pivot table is made and laid out by “移至…”, the figures are changed in the formula bar, the table refreshed, and the font of another sheet changed in one dialog behind “更多…” — and the file saved twice in turn reads, apart from the editor, as it does on a desktop', async ({ page }) => {
		const book = new BookPage(page);
		await book.open({ bytes: await regression(protectLocked) });
		await expect(book.button('字体和颜色…')).toBeHidden();
		await book.select(DETAIL, range(0, 0, 4, 4));
		await book.button('更多…').tap();
		await book.button('插入透视表…').tap();
		await dialog(page).locator('input[name="at"]').fill('汇总!A5');
		await dialog(page).getByRole('button', { name: '插入' }).tap();
		await statusSays(book, '插入了透视表“透视表1”（汇总!A5），取自 明细!A1:E5。在字段面板里把字段拖到行、列和值里', 'info');
		const panel = panelOf(page);
		const grid = await book.box('[data-testid="xlsx-grid"]');
		const box = await panel.boundingBox();
		expect(box).not.toBeNull();
		expect((box?.y ?? 0) + (box?.height ?? 0)).toBeLessThanOrEqual(grid.y + 1);
		const move = async (name: string, to: string): Promise<void> => {
			await chipOf(page, name).getByRole('button', { name: `把“${name}”移到别的位置` }).tap();
			await dialog(page).getByRole('menuitem', { name: to, exact: true }).tap();
		};
		await move('地区', '移到行');
		await move('产品', '移到列');
		await move('金额', '移到值');
		await statusSays(book, '把“金额”放到值里（汇总!A5:D8）', 'info');
		await panel.getByRole('button', { name: '关闭' }).tap();
		await expect(panel).toHaveCount(0);
		// The figures change, in the formula bar as a phone has it.
		await book.select(DETAIL, at(1, 2));
		const formula = book.shadow().locator('[data-testid="xlsx-formula-input"]');
		await formula.tap();
		await formula.fill('4');
		await formula.press('Enter');
		await expect.poll(() => book.shown(DETAIL, at(1, 4))).toEqual([['40']]);
		await book.select(SUMMARY, at(5, 0));
		await statusSays(book, '透视表“透视表1”，行：地区，列：产品，值：求和（金额），取自 明细!A1:E5。数据变了，透视表还没有刷新', 'warning');
		await book.button('更多…').tap();
		await book.button('刷新透视表').tap();
		await statusSays(book, '刷新了 1 个透视表', 'info');
		expect(await book.shown(SUMMARY, range(4, 0, 7, 3))).toEqual([
			['求和项:金额', '笔', '纸', '总计'],
			['华北', '10', '15', '25'],
			['华东', '40', '20', '60'],
			['总计', '50', '35', '85'],
		]);
		// The first save.
		const first = audited(await book.export());
		const protection = `<sheetProtection password="${legacyHash(MADE_UP)}" sheet="1" objects="1" scenarios="1"/>`;
		expect(first.sheets.map((one) => [one[0], one[1], one[2]])).toEqual([
			[1, DETAIL, 'visible'],
			[2, SUMMARY, 'visible'],
			[3, NOTES, 'visible'],
			[4, LOCKED, 'visible'],
			[5, HIDDEN, 'hidden'],
		]);
		expect(first.names).toEqual([
			['总额', "'汇总'!$B$2"],
			['销量', "'明细'!$A$1:$E$5"],
		]);
		expect(first.cells).toEqual({
			'明细!C2': { formula: null, value: '4', type: null },
			'明细!E2': { formula: 'C2*D2', value: '40', type: null },
			'明细!E5': { formula: 'C5*D5', value: '10', type: null },
			'汇总!B2': { formula: 'SUM(明细!E2:E5)', value: '85', type: null },
			'汇总!F2': { formula: 'SUMIF(明细!$A$2:$A$5,E2,明细!$E$2:$E$5)', value: '25', type: null },
			'汇总!F3': { formula: 'SUMIF(明细!$A$2:$A$5,E3,明细!$E$2:$E$5)', value: '60', type: null },
			'汇总!D8': { formula: null, value: '85', type: null },
		});
		expect(first.picture).toEqual({ drawings: ['xl/drawings/drawing1.xml'], images: ['xl/media/image1.png'], pictures: [1], from: [['8', '1']] });
		expect(first.chart).toEqual([]);
		expect(first.pivot).toMatchObject({ location: 'A5:D8', rows: ['0'], columns: ['1'], source: ['A1:E5', DETAIL], records: 4, caches: 1, onSheet: 1 });
		expect(first.protection).toEqual({ sheets: [null, null, null, protection, null], workbook: null });
		// The font of another sheet, by one dialog behind “更多…” — and the second save.
		await book.select(NOTES, range(0, 0, 2, 0));
		await book.button('更多…').tap();
		await book.button('字体和颜色…').tap();
		const look = dialog(page);
		await look.locator('select[name="font"]').selectOption('KaiTi（楷体）');
		await look.locator('input[name="size"]').fill('16');
		await look.locator('select[name="italic"]').selectOption('on');
		await look.getByRole('button', { name: '应用' }).tap();
		await statusSays(book, '改了 A1:A3 的字体、字号、倾斜', 'info');
		const second = audited(await book.export());
		expect(second).toEqual({ ...first, notes: { A1: ['KaiTi', 16, false, true, null, null, []], A3: ['KaiTi', 16, false, true, null, null, []] } });
	});
});
