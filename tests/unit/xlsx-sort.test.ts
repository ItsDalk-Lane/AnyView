import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { DocxPackage } from '../../src/office/docx/package';
import { columnTitles, hasHeader, sortedArea, sortRows, valuesOf, type SortValue } from '../../src/office/xlsx/sort';
import { readCells, writeCells } from '../../src/office/xlsx/sheet-cells';
import { sheetDoc, sheetsOf } from '../../src/office/xlsx/sheets';

const DETAIL = '明细';
const SHEET_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const THREADED_REL = 'http://schemas.microsoft.com/office/2017/10/relationships/threadedComment';
/** The rows of the detail sheet without their heading, and six columns of scratch space to their right. */
const DETAIL_ROWS = { first: { column: 1, row: 2 }, last: { column: 12, row: 5 } };

async function sample(): Promise<DocxPackage> {
	return DocxPackage.open(new Uint8Array(readFileSync(join(import.meta.dirname, '../fixtures/source/销量.xlsx'))));
}

const partOf = (pkg: DocxPackage, name: string): string => sheetsOf(pkg).find((one) => one.name === name)?.part ?? '';
const textOf = (pkg: DocxPackage, name: string): string => pkg.text(partOf(pkg, name));
const table = (pkg: DocxPackage): Array<Array<string | number | null>> => readCells(pkg, DETAIL, { column: 1, row: 1 }, { columns: 5, rows: 5 });
const formulas = (pkg: DocxPackage, name: string, column: string): string[] => [...textOf(pkg, name).matchAll(new RegExp(`<c r="${column}(\\d)"[^>]*><f>([^<]*)</f>`, 'g'))].map((one) => `${column}${one[1]}=${one[2]}`);
const place = (): { first: { column: number; row: number }; last: { column: number, row: number } } => ({ first: { column: 1, row: 1 }, last: { column: 5, row: 5 } });

describe('sorting rows of a sheet in the file (chapter 09, X03)', () => {
	it('X03.1 sorts by the amounts from large to small, and every record moves as a whole: its text, its numbers and the formula of its own row', async () => {
		const pkg = await sample();
		sortRows(pkg, DETAIL, place(), [{ column: 5, order: 'descending' }], true);
		expect(table(pkg)).toEqual([
			['地区', '产品', '数量', '单价', '金额'],
			['华东', '笔', 2, 10, 20],
			['华东', '纸', 4, 5, 20],
			['华北', '纸', 3, 5, 15],
			['华北', '笔', 1, 10, 10],
		]);
		// The amounts of equal size keep their order: 华东/笔 was above 华东/纸 and still is.
		expect(formulas(pkg, DETAIL, 'E')).toEqual(['E2=C2*D2', 'E3=C3*D3', 'E4=C4*D4', 'E5=C5*D5']);
		// The other sheet's total is a range over the rows, and is not touched.
		expect(textOf(pkg, '汇总')).toContain('<f>SUM(明细!E2:E5)</f>');
	});

	it('X03.1 sorts by more than one column, each in its own direction, and text goes by the sound of it', async () => {
		const pkg = await sample();
		sortRows(pkg, DETAIL, place(), [{ column: 1, order: 'ascending' }, { column: 5, order: 'descending' }], true);
		// 北 (bei) comes before 东 (dong) by sound.
		expect(table(pkg)).toEqual([
			['地区', '产品', '数量', '单价', '金额'],
			['华北', '纸', 3, 5, 15],
			['华北', '笔', 1, 10, 10],
			['华东', '笔', 2, 10, 20],
			['华东', '纸', 4, 5, 20],
		]);
		sortRows(pkg, DETAIL, place(), [{ column: 2, order: 'ascending' }], true);
		// 笔 (bi) comes before 纸 (zhi).
		expect(table(pkg)?.map((line) => line[1])).toEqual(['产品', '笔', '笔', '纸', '纸']);
	});

	it('X03.1 puts blanks last whichever way the column goes, numbers before text, and keeps the order of what is equal', async () => {
		const pkg = await sample();
		writeCells(pkg, DETAIL, { column: 7, row: 1 }, [
			[null, '第 1 行'],
			['乙', '第 2 行'],
			[null, '第 3 行'],
			[2, '第 4 行'],
			['甲', '第 5 行'],
			[null, '第 6 行'],
			[10, '第 7 行'],
			['', '第 8 行'],
		]);
		const area = { first: { column: 7, row: 1 }, last: { column: 8, row: 8 } };
		const labels = (): Array<string | number | null> => (readCells(pkg, DETAIL, { column: 8, row: 1 }, { columns: 1, rows: 8 }) as Array<Array<string | number | null>>).map((line) => line[0] ?? null);
		const round = (order: 'ascending' | 'descending'): void => sortRows(pkg, DETAIL, area, [{ column: 7, order }], false);
		round('ascending');
		expect(labels()).toEqual(['第 4 行', '第 7 行', '第 5 行', '第 2 行', '第 1 行', '第 3 行', '第 6 行', '第 8 行']);
		// From large to small the whole order turns over, as Excel has it: text first, then numbers.
		round('descending');
		expect(labels()).toEqual(['第 2 行', '第 5 行', '第 7 行', '第 4 行', '第 1 行', '第 3 行', '第 6 行', '第 8 行']);
		expect(valuesOf(pkg, DETAIL, { first: { column: 7, row: 1 }, last: { column: 7, row: 4 } }).map((line) => line[0])).toEqual<SortValue[]>([
			{ kind: 'text', text: '乙' },
			{ kind: 'text', text: '甲' },
			{ kind: 'number', number: 10 },
			{ kind: 'number', number: 2 },
		]);
	});

	it('X03.1 a formula follows the cell of its own row that moved, and leaves alone a range, a fixed row, another sheet and a row outside', async () => {
		const pkg = await sample();
		const doc = sheetDoc(pkg, partOf(pkg, DETAIL));
		const M = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
		// Row 3 (华北/纸) sums the amounts of all four rows, names the product of row 4 and of row 6, names another sheet, and has a fixed row.
		const put = (reference: string, formula: string): void => {
			const rowNumber = reference.replace(/[A-Z]+/, '');
			const row = [...doc.getElementsByTagNameNS(M, 'row')].find((one) => one.getAttribute('r') === rowNumber)!;
			let cell = [...row.getElementsByTagNameNS(M, 'c')].find((one) => one.getAttribute('r') === reference);
			if (!cell) {
				cell = doc.createElementNS(M, 'c');
				cell.setAttribute('r', reference);
				row.appendChild(cell);
			}
			cell.removeAttribute('t');
			cell.textContent = '';
			const element = doc.createElementNS(M, 'f');
			element.textContent = formula;
			cell.appendChild(element);
		};
		put('G3', 'SUM(E2:E5)');
		put('H3', 'B4');
		put('I3', '汇总!B2');
		put('K3', 'B6');
		put('L3', 'B$4');
		pkg.setXml(partOf(pkg, DETAIL), doc);
		sortRows(pkg, DETAIL, DETAIL_ROWS, [{ column: 5, order: 'descending' }], false);
		// Row 3 (15) went down to row 4, row 4 came up to row 3, row 6 is outside, and row 4 as a fixed row stays row 4.
		const text = (reference: string): string => textOf(pkg, DETAIL).match(new RegExp(`<c r="${reference}"[^>]*><f>([^<]*)</f>`))?.[1] ?? '';
		expect([text('G4'), text('H4'), text('I4'), text('K4'), text('L4')]).toEqual(['SUM(E2:E5)', 'B3', '汇总!B2', 'B6', 'B$4']);
	});

	it('X03.1 refuses a sort that would cut through a merged cell or a formula that fills several rows at once, and changes nothing then', async () => {
		const pkg = await sample();
		const before = textOf(pkg, DETAIL);
		pkg.setText(partOf(pkg, DETAIL), before.replace('</sheetData>', '</sheetData><mergeCells count="1"><mergeCell ref="B3:C3"/></mergeCells>'));
		expect(() => sortRows(pkg, DETAIL, place(), [{ column: 5, order: 'ascending' }], true)).toThrow('合并');
		pkg.setText(partOf(pkg, DETAIL), before.replace('<f>C2*D2</f>', '<f t="array" ref="E2:E5">C2*D2</f>'));
		expect(() => sortRows(pkg, DETAIL, place(), [{ column: 5, order: 'ascending' }], true)).toThrow('数组');
		pkg.setText(partOf(pkg, DETAIL), before);
		// An array formula that fills one row moves with it.
		pkg.setText(partOf(pkg, DETAIL), before.replace('<c r="E2"><f>C2*D2</f><v>20</v></c>', '<c r="D2"><f t="array" ref="D2:E2">C2*2</f><v>4</v></c><c r="E2"><v>20</v></c>'));
		expect(() => sortRows(pkg, DETAIL, place(), [{ column: 5, order: 'descending' }], true)).not.toThrow();
		expect(textOf(pkg, DETAIL)).toContain('<f t="array" ref="D2:E2">C2*2</f>');
		expect(() => sortRows(pkg, DETAIL, place(), [{ column: 6, order: 'descending' }], true)).toThrow('不在区域');
	});

	it('X03.1 moves the format, the hyperlink and the comments of a cell with it', async () => {
		const pkg = await sample();
		const part = partOf(pkg, DETAIL);
		let sheet = textOf(pkg, DETAIL);
		// Row 3 (华北/纸) has a styled cell, a hyperlink, a legacy comment and a threaded one.
		sheet = sheet.replace('<c r="B3" t="s"><v>8</v></c>', '<c r="B3" s="3" t="s"><v>8</v></c>');
		sheet = sheet.replace('</sheetData>', '</sheetData><hyperlinks><hyperlink ref="B3" r:id="rId9"/></hyperlinks>');
		sheet = sheet.replace('</worksheet>', '<legacyDrawing r:id="rId3"/></worksheet>');
		pkg.setText(part, sheet);
		pkg.addRelationship(part, `${SHEET_REL}/hyperlink`, 'https://example.invalid/paper', 'External');
		const hyperlinks = pkg.relationshipsOfType(part, `${SHEET_REL}/hyperlink`);
		sheet = sheet.replace('r:id="rId9"', `r:id="${hyperlinks[0]?.id ?? ''}"`);
		pkg.setText(part, sheet);
		pkg.setText('xl/comments1.xml', '<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>甲</author></authors><commentList><comment ref="B3" authorId="0"><text>纸的备注</text></comment><comment ref="E5" authorId="0"><text>最后一行</text></comment></commentList></comments>');
		pkg.setText(
			'xl/drawings/vmlDrawing1.vml',
			'<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout/><v:shapetype id="_x0000_t202"/><v:shape id="_x0000_s1025"><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>1, 0, 2, 0, 3, 10, 4, 10</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>2</x:Row><x:Column>1</x:Column></x:ClientData></v:shape><v:shape id="_x0000_s1026"><x:ClientData ObjectType="Note"><x:Anchor>4, 0, 4, 0, 6, 10, 6, 10</x:Anchor><x:Row>4</x:Row><x:Column>4</x:Column></x:ClientData></v:shape></xml>',
		);
		pkg.addRelationship(part, `${SHEET_REL}/comments`, '../comments1.xml');
		pkg.addRelationship(part, `${SHEET_REL}/vmlDrawing`, '../drawings/vmlDrawing1.vml');
		pkg.setText('xl/threadedComments/threadedComment1.xml', '<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments" xmlns:tm="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcommentsMt"><threadedComment ref="B3" dT="2026-01-01T00:00:00Z" personId="1" id="1"><text>讨论</text></threadedComment></ThreadedComments>');
		pkg.addRelationship(part, THREADED_REL, '../threadedComments/threadedComment1.xml');
		sortRows(pkg, DETAIL, place(), [{ column: 5, order: 'descending' }], true);
		// Row 3 (15) goes down to row 4.
		const after = textOf(pkg, DETAIL);
		expect(after).toContain('<c r="B4" s="3" t="s"><v>8</v></c>');
		expect(after).toContain('<hyperlink ref="B4"');
		expect(pkg.text('xl/comments1.xml')).toContain('<comment ref="B4"');
		expect(pkg.text('xl/comments1.xml')).toContain('<comment ref="E5"');
		expect(pkg.text('xl/drawings/vmlDrawing1.vml')).toContain('<x:Anchor>1, 0, 3, 0, 3, 10, 5, 10</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>3</x:Row>');
		expect(pkg.text('xl/drawings/vmlDrawing1.vml')).toContain('<x:Row>4</x:Row><x:Column>4</x:Column>');
		expect(pkg.text('xl/threadedComments/threadedComment1.xml')).toContain('<threadedComment ref="B4"');
	});

	it('X03.1 finds the block of rows a cell is in, and says whether its first row is a heading', async () => {
		const pkg = await sample();
		const doc = sheetDoc(pkg, partOf(pkg, DETAIL));
		expect(sortedArea(doc, { column: 3, row: 3 })).toEqual({ first: { column: 1, row: 1 }, last: { column: 5, row: 5 } });
		writeCells(pkg, DETAIL, { column: 1, row: 9 }, [['空行之后'], [1]]);
		const later = sheetDoc(pkg, partOf(pkg, DETAIL));
		expect(sortedArea(later, { column: 3, row: 9 })).toEqual({ first: { column: 1, row: 9 }, last: { column: 5, row: 10 } });
		expect(sortedArea(later, { column: 3, row: 7 })).toBeNull();
		expect(hasHeader(pkg, DETAIL, { first: { column: 1, row: 1 }, last: { column: 5, row: 5 } })).toBe(true);
		expect(hasHeader(pkg, DETAIL, { first: { column: 1, row: 2 }, last: { column: 5, row: 5 } })).toBe(false);
		expect(columnTitles(pkg, DETAIL, { first: { column: 1, row: 1 }, last: { column: 5, row: 5 } }, true)).toEqual(['地区', '产品', '数量', '单价', '金额']);
	});

	it('X03.1 keeps what a row says of itself — its height, whether it is hidden — where it was, and makes the file be computed again', async () => {
		const pkg = await sample();
		const before = textOf(pkg, DETAIL);
		pkg.setText(partOf(pkg, DETAIL), before.replace('<row r="3" spans="1:5"', '<row r="3" ht="30" customHeight="1" hidden="1" spans="1:5"'));
		sortRows(pkg, DETAIL, place(), [{ column: 5, order: 'descending' }], true);
		const after = textOf(pkg, DETAIL);
		expect(after).toContain('<row r="3" ht="30" customHeight="1" hidden="1"');
		expect(after).toContain('<sortState ref="A1:E5"><sortCondition ref="E2:E5" descending="1"/></sortState>');
		expect(pkg.text('xl/workbook.xml')).toContain('fullCalcOnLoad="1"');
	});
});
