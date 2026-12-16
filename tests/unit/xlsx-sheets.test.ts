import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { XMLSerializer } from '@xmldom/xmldom';
import { describe, expect, it } from 'vitest';
import { DocxPackage, parseXml, type XmlDocument } from '../../src/office/docx/package';
import {
	arrayAreasOf,
	columnSpans,
	columnWidthOf,
	areaOf,
	definedNamesOf,
	freezeOf,
	mergesOf,
	overlapping,
	rowHeightOf,
	setColumnWidths,
	setFreeze,
	setRowHeights,
	sheetDoc,
	sheetsOf,
	shiftAnchors,
	shiftInWorkbook,
	structureChanged,
	usedAreaOf,
	WORKBOOK,
} from '../../src/office/xlsx/sheets';

const DETAIL = '明细';
const SUMMARY = '汇总';

async function sample(): Promise<DocxPackage> {
	return DocxPackage.open(new Uint8Array(readFileSync(join(import.meta.dirname, '../fixtures/source/销量.xlsx'))));
}

const text = (pkg: DocxPackage, part: string): string => pkg.text(part);
const detail = (pkg: DocxPackage): string => text(pkg, 'xl/worksheets/sheet1.xml');
const summary = (pkg: DocxPackage): string => text(pkg, 'xl/worksheets/sheet2.xml');
const doc = (pkg: DocxPackage, sheet: string) => sheetDoc(pkg, sheetsOf(pkg).find((one) => one.name === sheet)?.part ?? '');
const serialized = (one: XmlDocument): string => new XMLSerializer().serializeToString(one);

/** The cells of a sheet's data as `A1=value` pairs, in order; a formula is shown with its text. */
function cellsOf(xml: string): string[] {
	return [...xml.matchAll(/<c r="([A-Z]+\d+)"([^>]*)>(.*?)<\/c>|<c r="([A-Z]+\d+)"([^>]*)\/>/g)].map((one) => {
		const reference = one[1] ?? one[4] ?? '';
		const formula = one[3]?.match(/<f[^>]*>(.*?)<\/f>/)?.[1];
		return formula !== undefined ? `${reference}=${formula}` : `${reference}=${one[3]?.match(/<v>(.*?)<\/v>/)?.[1] ?? ''}`;
	});
}

describe('the structure of worksheets as the file keeps it (chapter 09, X01)', () => {
	it('reads the sheets, what is frozen, how wide the columns are, what is merged and where the cells are', async () => {
		const pkg = await sample();
		expect(sheetsOf(pkg).map((one) => [one.id, one.name, one.state, one.part])).toEqual([
			[1, DETAIL, 'visible', 'xl/worksheets/sheet1.xml'],
			[2, SUMMARY, 'visible', 'xl/worksheets/sheet2.xml'],
			[3, '隐藏', 'hidden', 'xl/worksheets/sheet3.xml'],
		]);
		const one = doc(pkg, DETAIL);
		expect(freezeOf(one)).toEqual({ columns: 1, rows: 1 });
		expect(columnSpans(one).map((span) => [span.min, span.max, Object.fromEntries(span.attributes)])).toEqual([
			[1, 2, { width: '12', customWidth: '1' }],
			[3, 4, { width: '10', customWidth: '1' }],
			[5, 5, { width: '12', customWidth: '1' }],
		]);
		expect([columnWidthOf(one, 1), columnWidthOf(one, 3), columnWidthOf(one, 5), columnWidthOf(one, 9)]).toEqual([12, 10, 12, null]);
		expect(rowHeightOf(one, 1)).toBeNull();
		expect(mergesOf(one)).toEqual([]);
		expect(mergesOf(doc(pkg, SUMMARY))).toEqual([{ first: { column: 1, row: 1 }, last: { column: 3, row: 1 } }]);
		expect(freezeOf(doc(pkg, SUMMARY))).toEqual({ columns: 0, rows: 0 });
		expect(usedAreaOf(one)).toEqual({ first: { column: 1, row: 1 }, last: { column: 5, row: 5 } });
		expect(definedNamesOf(pkg)).toEqual([]);
		// Nothing was written: every part is as it was.
		expect(detail(pkg)).toContain('<pane xSplit="1" ySplit="1" topLeftCell="B2" activePane="bottomRight" state="frozen"/><selection pane="bottomRight"/>');
	});

	it('freezes the rows or columns at the top and the left, and unfreezes them again', async () => {
		const pkg = await sample();
		const other = doc(pkg, SUMMARY);
		setFreeze(other, { columns: 0, rows: 1 });
		expect(summary(pkg)).toContain('<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection activeCell="A2" sqref="A2" pane="bottomLeft"/></sheetView></sheetViews>');
		setFreeze(other, { columns: 2, rows: 2 });
		expect(summary(pkg)).toMatch(/<pane xSplit="2" ySplit="2" topLeftCell="C3" activePane="bottomRight" state="frozen"\/><selection activeCell="C3" sqref="C3" pane="bottomRight"\/>/);
		// What is selected inside the pane stays selected.
		const root = other.documentElement!;
		const selection = root.getElementsByTagNameNS('http://schemas.openxmlformats.org/spreadsheetml/2006/main', 'selection').item(0)!;
		selection.setAttribute('activeCell', 'D5');
		selection.setAttribute('sqref', 'D5:E6');
		setFreeze(other, { columns: 1, rows: 1 });
		expect(summary(pkg)).toContain('<pane xSplit="1" ySplit="1" topLeftCell="B2" activePane="bottomRight" state="frozen"/><selection activeCell="D5" sqref="D5:E6" pane="bottomRight"/>');
		setFreeze(other, { columns: 0, rows: 0 });
		expect(summary(pkg)).toContain('<sheetView workbookViewId="0"><selection activeCell="D5" sqref="D5:E6"/></sheetView>');
		// A sheet that was frozen comes out without its pane, in the order of the elements.
		const first = doc(pkg, DETAIL);
		setFreeze(first, { columns: 0, rows: 0 });
		expect(detail(pkg)).toContain('<sheetViews><sheetView workbookViewId="0"><selection activeCell="A1" sqref="A1"/></sheetView></sheetViews><sheetFormatPr');
	});

	it('gives columns a width, inside a span, across spans and where nothing was said of them, and takes their own away', async () => {
		const pkg = await sample();
		const one = doc(pkg, DETAIL);
		setColumnWidths(one, 3, 3, 15.567);
		expect(detail(pkg)).toContain('<cols><col min="1" max="2" width="12" customWidth="1"/><col min="3" max="3" width="15.57" customWidth="1"/><col min="4" max="4" width="10" customWidth="1"/><col min="5" max="5" width="12" customWidth="1"/></cols>');
		setColumnWidths(one, 2, 4, 8);
		expect(detail(pkg)).toContain('<cols><col min="1" max="1" width="12" customWidth="1"/><col min="2" max="4" width="8" customWidth="1"/><col min="5" max="5" width="12" customWidth="1"/></cols>');
		// Columns with nothing said of them get a span of their own, joined to the one before when they say the same.
		setColumnWidths(one, 6, 7, 12);
		expect(detail(pkg)).toContain('<col min="5" max="7" width="12" customWidth="1"/></cols>');
		setColumnWidths(one, 10, 12, 20);
		expect(detail(pkg)).toContain('<col min="10" max="12" width="20" customWidth="1"/></cols>');
		// Taking the width away leaves what else the span said.
		setColumnWidths(one, 2, 4, null);
		expect(detail(pkg)).toContain('<cols><col min="1" max="1" width="12" customWidth="1"/><col min="5" max="7" width="12" customWidth="1"/><col min="10" max="12" width="20" customWidth="1"/></cols>');
		expect(columnWidthOf(one, 2)).toBeNull();
		setColumnWidths(one, 5, 7, null);
		expect(detail(pkg)).toContain('<cols><col min="1" max="1" width="12" customWidth="1"/><col min="10" max="12" width="20" customWidth="1"/></cols>');
		// A hidden column keeps that it is hidden when its width is set.
		const hidden = parseXml('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cols><col min="2" max="2" width="9" hidden="1" customWidth="1"/></cols></worksheet>', 'probe');
		setColumnWidths(hidden, 2, 2, 14);
		expect(serialized(hidden)).toContain('<col min="2" max="2" width="14" customWidth="1" hidden="1"/>');
	});

	it('gives rows a height, rows that were not there yet among the others, and takes their own away', async () => {
		const pkg = await sample();
		const one = doc(pkg, DETAIL);
		setRowHeights(one, 2, 3, 24.5);
		expect(detail(pkg)).toContain('<row r="2" spans="1:5" ht="24.5" customHeight="1" x14ac:dyDescent="0.25">');
		expect(detail(pkg)).toContain('<row r="3" spans="1:5" ht="24.5" customHeight="1"');
		expect(rowHeightOf(one, 2)).toBe(24.5);
		// A row between two rows of the sheet, and one after the last.
		setRowHeights(one, 4, 4, 30);
		setRowHeights(one, 10, 10, 18);
		expect(detail(pkg)).toContain('<row r="10" ht="18" customHeight="1"/>');
		expect(detail(pkg).indexOf('<row r="4"')).toBeLessThan(detail(pkg).indexOf('<row r="5"'));
		expect(detail(pkg).indexOf('<row r="10"')).toBeGreaterThan(detail(pkg).indexOf('</row><row r="5"'));
		setRowHeights(one, 10, 10, null);
		expect(detail(pkg)).toContain('<row r="10"/>');
		setRowHeights(one, 2, 3, null);
		expect(detail(pkg)).toContain('<row r="2" spans="1:5" x14ac:dyDescent="0.25">');
		// A whole sheet's worth of rows is more than one change gives sizes to.
		expect(() => setRowHeights(one, 1, 1_048_576, 20)).toThrow('一次最多');
	});

	it('moves everything down as rows are inserted: cells, formulas in every sheet, the frozen pane, and the dimension', async () => {
		const pkg = await sample();
		shiftInWorkbook(pkg, DETAIL, { kind: 'rows', at: 2, count: 2 });
		const xml = detail(pkg);
		expect(cellsOf(xml).slice(0, 8)).toEqual(['A1=0', 'B1=1', 'C1=2', 'D1=3', 'E1=4', 'A4=5', 'B4=6', 'C4=2']);
		expect(xml).toContain('<c r="E4"><f>C4*D4</f><v>20</v></c>');
		expect(xml).toContain('<c r="E7"><f>C7*D7</f><v>10</v></c>');
		expect(xml).toContain('<row r="4" spans="1:5" x14ac:dyDescent="0.25">');
		expect(xml).toContain('<dimension ref="A1:E7"/>');
		expect(summary(pkg)).toContain('<f>SUM(明细!E4:E7)</f>');
		// Above the frozen row and column the frozen part grows.
		expect(xml).toContain('<pane xSplit="1" ySplit="1" topLeftCell="B2" activePane="bottomRight" state="frozen"/><selection activeCell="B2" sqref="B2" pane="bottomRight"/>');
		shiftInWorkbook(pkg, DETAIL, { kind: 'rows', at: 1, count: 1 });
		expect(detail(pkg)).toContain('<pane xSplit="1" ySplit="2" topLeftCell="B3" activePane="bottomRight" state="frozen"/><selection activeCell="B3" sqref="B3" pane="bottomRight"/>');
		expect(detail(pkg)).toContain('<dimension ref="A1:E8"/>');
		expect(summary(pkg)).toContain('<f>SUM(明细!E5:E8)</f>');
		// The workbook is calculated again when it opens, as its cells moved.
		expect(text(pkg, WORKBOOK)).toContain('<calcPr calcId="171027" fullCalcOnLoad="1"/>');
		expect(cellsOf(detail(pkg)).slice(0, 6)).toEqual(['A2=0', 'B2=1', 'C2=2', 'D2=3', 'E2=4', 'A5=5']);
	});

	it('gives rows inserted the format and the height of the row above them', async () => {
		const pkg = await sample();
		const one = doc(pkg, DETAIL);
		const first = one.getElementsByTagNameNS('http://schemas.openxmlformats.org/spreadsheetml/2006/main', 'row').item(0)!;
		first.setAttribute('s', '3');
		first.setAttribute('customFormat', '1');
		setRowHeights(one, 1, 1, 30);
		shiftInWorkbook(pkg, DETAIL, { kind: 'rows', at: 2, count: 2 });
		expect(detail(pkg)).toContain('<row r="1" spans="1:5" s="3" customFormat="1" ht="30" customHeight="1" x14ac:dyDescent="0.25">');
		expect(detail(pkg)).toContain('</row><row r="2" s="3" customFormat="1" ht="30" customHeight="1"/><row r="3" s="3" customFormat="1" ht="30" customHeight="1"/><row r="4"');
		// Above the first row, the new row takes the format of the first row.
		shiftInWorkbook(pkg, DETAIL, { kind: 'rows', at: 1, count: 1 });
		expect(detail(pkg)).toMatch(/<sheetData><row r="1" s="3" customFormat="1" ht="30" customHeight="1"\/><row r="2" spans="1:5"/);
	});

	it('takes rows away: the cells after them move up, ranges over them shrink, a reference to one of them is left with nothing, and what was frozen shrinks', async () => {
		const pkg = await sample();
		shiftInWorkbook(pkg, DETAIL, { kind: 'rows', at: 2, count: -1 });
		expect(cellsOf(detail(pkg))).toEqual(['A1=0', 'B1=1', 'C1=2', 'D1=3', 'E1=4', 'A2=7', 'B2=8', 'C2=3', 'D2=5', 'E2=C2*D2', 'A3=5', 'B3=8', 'C3=4', 'D3=5', 'E3=C3*D3', 'A4=7', 'B4=6', 'C4=1', 'D4=10', 'E4=C4*D4']);
		expect(detail(pkg)).toContain('<dimension ref="A1:E4"/>');
		expect(summary(pkg)).toContain('<f>SUM(明细!E2:E4)</f>');
		shiftInWorkbook(pkg, DETAIL, { kind: 'rows', at: 1, count: -4 });
		expect(summary(pkg)).toContain('<f>SUM(#REF!)</f>');
		// Nothing is left: the sheet is as empty as it can be written.
		expect(detail(pkg)).toContain('<dimension ref="A1"/>');
		expect(detail(pkg)).toContain('<sheetData/>');
		// Rows taken out of the frozen ones: fewer are frozen, until the pane is gone.
		const pkg2 = await sample();
		const two = doc(pkg2, SUMMARY);
		setFreeze(two, { columns: 0, rows: 2 });
		shiftInWorkbook(pkg2, SUMMARY, { kind: 'rows', at: 1, count: -1 });
		expect(summary(pkg2)).toContain('<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection activeCell="A2" sqref="A2" pane="bottomLeft"/>');
		shiftInWorkbook(pkg2, SUMMARY, { kind: 'rows', at: 1, count: -1 });
		expect(summary(pkg2)).toContain('<sheetView workbookViewId="0"><selection activeCell="A1" sqref="A1"/></sheetView>');
	});

	it('moves columns as they are inserted: cells by their letters, the widths with the columns next to them, and the frozen column', async () => {
		const pkg = await sample();
		shiftInWorkbook(pkg, DETAIL, { kind: 'columns', at: 1, count: 1 });
		expect(cellsOf(detail(pkg)).slice(0, 6)).toEqual(['B1=0', 'C1=1', 'D1=2', 'E1=3', 'F1=4', 'B2=5']);
		expect(detail(pkg)).toContain('<c r="F2"><f>D2*E2</f><v>20</v></c>');
		expect(summary(pkg)).toContain('<f>SUM(明细!F2:F5)</f>');
		// The column inserted at the left takes what the first column said, so the three say the same.
		expect(detail(pkg)).toContain('<cols><col min="1" max="3" width="12" customWidth="1"/><col min="4" max="5" width="10" customWidth="1"/><col min="6" max="6" width="12" customWidth="1"/></cols>');
		expect(detail(pkg)).toContain('<pane xSplit="2" ySplit="1" topLeftCell="C2" activePane="bottomRight" state="frozen"/><selection activeCell="C2" sqref="C2" pane="bottomRight"/>');
		expect(detail(pkg)).toContain('<dimension ref="A1:F5"/>');
		// Inside a span, the new column takes what the column at its left says: the same as the span, so they are one span.
		shiftInWorkbook(pkg, DETAIL, { kind: 'columns', at: 4, count: 1 });
		expect(detail(pkg)).toContain('<cols><col min="1" max="4" width="12" customWidth="1"/><col min="5" max="6" width="10" customWidth="1"/><col min="7" max="7" width="12" customWidth="1"/></cols>');
		expect(summary(pkg)).toContain('<f>SUM(明细!G2:G5)</f>');
	});

	it('takes columns away: the widths stay with their columns, a merge that loses cells shrinks or goes, and a reference is left with nothing', async () => {
		const pkg = await sample();
		shiftInWorkbook(pkg, DETAIL, { kind: 'columns', at: 1, count: -1 });
		expect(cellsOf(detail(pkg)).slice(0, 5)).toEqual(['A1=1', 'B1=2', 'C1=3', 'D1=4', 'A2=6']);
		expect(detail(pkg)).toContain('<c r="D2"><f>B2*C2</f><v>20</v></c>');
		expect(detail(pkg)).toContain('<cols><col min="1" max="1" width="12" customWidth="1"/><col min="2" max="3" width="10" customWidth="1"/><col min="4" max="4" width="12" customWidth="1"/></cols>');
		// The frozen column was taken: only the row is frozen.
		expect(detail(pkg)).toContain('<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>');
		expect(summary(pkg)).toContain('<f>SUM(明细!D2:D5)</f>');
		shiftInWorkbook(pkg, DETAIL, { kind: 'columns', at: 4, count: -1 });
		expect(summary(pkg)).toContain('<f>SUM(#REF!)</f>');
		// A merge across the columns taken: what is left of it is merged, until one cell is left.
		const other = await sample();
		shiftInWorkbook(other, SUMMARY, { kind: 'columns', at: 2, count: -1 });
		expect(summary(other)).toContain('<mergeCell ref="A1:B1"/>');
		shiftInWorkbook(other, SUMMARY, { kind: 'columns', at: 2, count: -1 });
		expect(summary(other)).not.toContain('mergeCell');
		// A reference to the cells taken, from another sheet and from the sheet itself, is left with nothing.
		const third = await sample();
		third.setText(
			'xl/worksheets/sheet1.xml',
			detail(third).replace('<c r="E5"><f>C5*D5</f><v>10</v></c>', '<c r="E5"><f>C5*D5</f><v>10</v></c><c r="F2"><f>汇总!B2*2</f><v>130</v></c>'),
		);
		third.setText('xl/worksheets/sheet2.xml', summary(third).replace('<f>SUM(明细!E2:E5)</f><v>65</v></c></row>', '<f>SUM(明细!E2:E5)</f><v>65</v></c><c r="C2"><f>B2*3</f><v>195</v></c></row>'));
		shiftInWorkbook(third, SUMMARY, { kind: 'columns', at: 2, count: -1 });
		expect(detail(third)).toContain('<f>#REF!*2</f>');
		// The cell to the right of the column taken is where it was, less one; the sum that stood in the column taken is gone with it.
		expect(summary(third)).toContain('<c r="B2"><f>#REF!*3</f><v>195</v></c>');
		expect(summary(third)).not.toContain('SUM(明细');
	});

	it('drops the chain of calculation, which names cells that moved, and says the workbook is calculated when it opens', async () => {
		const pkg = await sample();
		pkg.add('xl/calcChain.xml', new TextEncoder().encode('<calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><c r="E2" i="0"/></calcChain>'));
		pkg.addRelationship(WORKBOOK, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain', 'calcChain.xml');
		pkg.declareContentType({ partName: 'xl/calcChain.xml', contentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml' });
		structureChanged(pkg);
		expect(pkg.has('xl/calcChain.xml')).toBe(false);
		expect(pkg.relationshipsOfType(WORKBOOK, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain')).toEqual([]);
		expect(pkg.text('[Content_Types].xml')).not.toContain('calcChain+xml');
		expect(text(pkg, WORKBOOK)).toContain('<calcPr calcId="171027" fullCalcOnLoad="1"/>');
		// Without the attribute the chain is still dropped from the workbook's relationships.
		const bytes = await pkg.bytes();
		const reopened = await DocxPackage.open(bytes);
		expect(reopened.has('xl/calcChain.xml')).toBe(false);
		expect(reopened.text('xl/_rels/workbook.xml.rels')).not.toContain('calcChain');
	});

	it('moves what names stand for with the cells', async () => {
		const pkg = await sample();
		pkg.setText(
			WORKBOOK,
			text(pkg, WORKBOOK).replace(
				'</sheets>',
				'</sheets><definedNames><definedName name="总额">汇总!$B$2</definedName><definedName name="数量" localSheetId="0">$C$2:$C$5</definedName><definedName name="常数">42</definedName></definedNames>',
			),
		);
		expect(definedNamesOf(pkg)).toEqual([
			{ name: '总额', refersTo: '汇总!$B$2', localSheet: null, hidden: false },
			{ name: '数量', refersTo: '$C$2:$C$5', localSheet: 0, hidden: false },
			{ name: '常数', refersTo: '42', localSheet: null, hidden: false },
		]);
		shiftInWorkbook(pkg, DETAIL, { kind: 'rows', at: 1, count: 1 });
		expect(definedNamesOf(pkg).map((one) => one.refersTo)).toEqual(['汇总!$B$2', '$C$3:$C$6', '42']);
		shiftInWorkbook(pkg, SUMMARY, { kind: 'rows', at: 2, count: -1 });
		expect(definedNamesOf(pkg).map((one) => one.refersTo)).toEqual(['#REF!', '$C$3:$C$6', '42']);
	});

	it('writes shared formulas out in full before the cells move, refuses to cut through an array formula, and moves a drawing with its cells', async () => {
		const worksheet = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
		const pkg = DocxPackage.empty();
		pkg.setText(
			WORKBOOK,
			`<workbook xmlns="${worksheet}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet sheetId="1" name="S" r:id="rId1"/></sheets></workbook>`,
		);
		pkg.setText('xl/_rels/workbook.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>');
		pkg.setText(
			'xl/worksheets/sheet1.xml',
			`<worksheet xmlns="${worksheet}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><dimension ref="A1:C3"/><sheetData>` +
				'<row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c><c r="C1"><f t="shared" ref="C1:C2" si="0">A1*2+B1</f><v>4</v></c></row>' +
				'<row r="2"><c r="A2"><v>3</v></c><c r="B2"><v>4</v></c><c r="C2"><f t="shared" si="0"/><v>10</v></c></row>' +
				'<row r="3"><c r="A3"><v>5</v></c><c r="B3"><v>6</v></c><c r="C3"><f t="array" ref="C3:C3">A3*B3</f><v>30</v></c></row>' +
				'</sheetData></worksheet>',
		);
		shiftInWorkbook(pkg, 'S', { kind: 'rows', at: 1, count: 1 });
		expect(text(pkg, 'xl/worksheets/sheet1.xml')).toContain('<c r="C2"><f>A2*2+B2</f><v>4</v></c>');
		expect(text(pkg, 'xl/worksheets/sheet1.xml')).toContain('<c r="C3"><f>A3*2+B3</f><v>10</v></c>');
		expect(text(pkg, 'xl/worksheets/sheet1.xml')).toContain('<c r="C4"><f t="array" ref="C4">A4*B4</f><v>30</v></c>');
		// One row of a two-row array cannot be taken alone; both rows can.
		const partial = await DocxPackage.open(await pkg.bytes());
		const sheet = sheetDoc(partial, 'xl/worksheets/sheet1.xml');
		sheet.getElementsByTagNameNS(worksheet, 'f').item(2)!.setAttribute('ref', 'C4:C5');
		const extra = sheet.createElementNS(worksheet, 'c');
		extra.setAttribute('r', 'C5');
		sheet.getElementsByTagNameNS(worksheet, 'row').item(2)!.appendChild(extra);
		expect(() => shiftInWorkbook(partial, 'S', { kind: 'rows', at: 4, count: -1 })).toThrow('不能只删除数组公式的一部分');
		shiftInWorkbook(partial, 'S', { kind: 'rows', at: 4, count: -2 });
		expect(text(partial, 'xl/worksheets/sheet1.xml')).not.toContain('array');
		// What a drawing pins to cells moves with them.
		const drawing = parseXml(
			'<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"><xdr:twoCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to></xdr:twoCellAnchor></xdr:wsDr>',
			'drawing',
		);
		shiftAnchors(drawing, { kind: 'rows', at: 2, count: 2 });
		shiftAnchors(drawing, { kind: 'columns', at: 3, count: 1 });
		expect(serialized(drawing)).toContain('<xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>3</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>6</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>');
		shiftAnchors(drawing, { kind: 'columns', at: 1, count: -3 });
		expect(serialized(drawing)).toContain('<xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>3</xdr:row>');
		expect(serialized(drawing)).toContain('<xdr:to><xdr:col>1</xdr:col>');
	});

	it('moves filters, conditional formats and validations with the cells they name', async () => {
		const worksheet = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
		const pkg = DocxPackage.empty();
		pkg.setText(WORKBOOK, `<workbook xmlns="${worksheet}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet sheetId="1" name="S" r:id="rId1"/></sheets></workbook>`);
		pkg.setText('xl/_rels/workbook.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>');
		pkg.setText(
			'xl/worksheets/sheet1.xml',
			`<worksheet xmlns="${worksheet}"><dimension ref="A1:D6"/><sheetData><row r="1"><c r="A1"><v>1</v></c></row><row r="4"><c r="D4"><v>2</v></c></row></sheetData>` +
				'<autoFilter ref="A1:D5"/><conditionalFormatting sqref="B2:B6 C3"><formula>GT(B2,3)</formula></conditionalFormatting><dataValidations count="1"><dataValidation type="whole" sqref="A2:A5"><formula1>AND(A2&gt;0,A2&lt;10)</formula1></dataValidation></dataValidations></worksheet>',
		);
		shiftInWorkbook(pkg, 'S', { kind: 'rows', at: 2, count: 2 });
		const xml = text(pkg, 'xl/worksheets/sheet1.xml');
		expect(xml).toContain('<autoFilter ref="A1:D7"/>');
		expect(xml).toContain('<conditionalFormatting sqref="B4:B8 C5"><formula>GT(B4,3)</formula></conditionalFormatting>');
		expect(xml).toContain('<dataValidation type="whole" sqref="A4:A7"><formula1>AND(A4&gt;0,A4&lt;10)</formula1></dataValidation>');
		shiftInWorkbook(pkg, 'S', { kind: 'columns', at: 1, count: -2 });
		const cut = text(pkg, 'xl/worksheets/sheet1.xml');
		expect(cut).toContain('<c r="B6"><v>2</v></c>');
		expect(cut).toContain('<autoFilter ref="A1:B7"/>');
		// The validation named only cells that are gone, so it is gone; the rule keeps the one cell it had outside them.
		expect(cut).toContain('<conditionalFormatting sqref="A5"><formula>GT(#REF!,3)</formula></conditionalFormatting>');
		expect(cut).not.toContain('dataValidations');
	});

	it('says which cells are merged together and which cells one formula fills at once', async () => {
		const pkg = await sample();
		const one = doc(pkg, DETAIL);
		expect(mergesOf(one)).toEqual([]);
		// Two rectangles share a cell when one has a cell inside the other's span, and not when they only touch.
		expect(overlapping(areaOf('B2:C3'), areaOf('C3:D4'))).toBe(true);
		expect(overlapping(areaOf('B2:C3'), areaOf('D4:E5'))).toBe(false);
		// What one formula fills at once: by the rectangle it names, or by its own cell when it names none. A shared formula is not one.
		const pkg2 = DocxPackage.empty();
		pkg2.setText('xl/worksheets/sheet1.xml', '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><f t="array" ref="A1:B2">A1:B2*2</f><v>1</v></c><c r="B1"/><c r="C1"><f t="array" si="0"/><v>3</v></c></row><row r="2"><c r="A2"/><c r="B2"/><c r="C2"><f t="shared" ref="C1:C2" si="0">1+2</f><v>3</v></c></row></sheetData></worksheet>');
		const sheet = sheetDoc(pkg2, 'xl/worksheets/sheet1.xml');
		expect(arrayAreasOf(sheet)).toEqual([
			{ first: { column: 1, row: 1 }, last: { column: 2, row: 2 } },
			{ first: { column: 3, row: 1 }, last: { column: 3, row: 1 } },
		]);
	});
});
