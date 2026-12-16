import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { DocxPackage } from '../../src/office/docx/package';
import { a1Of, clearCells, emptyWorkbook, openWorkbook, parseReference, readCells, referenceOf, sheetNames, sheetPartOf, writeCells } from '../../src/office/xlsx/sheet-cells';

/** The workbook embedded with the sample's chart, as a package of its own. */
async function embedded(): Promise<DocxPackage> {
	const docx = await DocxPackage.open(new Uint8Array(readFileSync(join(import.meta.dirname, '../fixtures/source/项目.docx'))));
	return openWorkbook(docx.bytesOf('word/embeddings/Microsoft_Excel_Sheet1.xlsx')!);
}

describe('the cells of the workbook a chart embeds (W03)', () => {
	it('names the sheets and reads a rectangle of cells, text through the shared strings and numbers as numbers', async () => {
		const book = await embedded();
		expect(sheetNames(book)).toEqual(['Sheet1']);
		expect(sheetPartOf(book, 'Sheet1')).toBe('xl/worksheets/sheet1.xml');
		expect(sheetPartOf(book, '别的表')).toBeNull();
		expect(readCells(book, 'Sheet1', { column: 1, row: 1 }, { columns: 2, rows: 3 })).toEqual([
			['类别', '数量'],
			['甲', 10],
			['乙', 20],
		]);
		// Beyond what the sheet holds: nothing.
		expect(readCells(book, 'Sheet1', { column: 3, row: 5 }, { columns: 1, rows: 1 })).toEqual([[null]]);
	});

	it('writes a number where it was, text of its own where it was shared, and rows that were not there yet', async () => {
		const book = await embedded();
		writeCells(book, 'Sheet1', { column: 2, row: 3 }, [[35]]);
		expect(readCells(book, 'Sheet1', { column: 1, row: 2 }, { columns: 2, rows: 2 })).toEqual([
			['甲', 10],
			['乙', 35],
		]);
		expect(book.text('xl/worksheets/sheet1.xml')).toContain('<c r="B3"><v>35</v></c>');
		// A category and a value in a row of their own, in their places.
		writeCells(book, 'Sheet1', { column: 1, row: 4 }, [['丙', 30]]);
		expect(book.text('xl/worksheets/sheet1.xml')).toMatch(/<row r="4"><c r="A4" t="inlineStr"><is><t xml:space="preserve">丙<\/t><\/is><\/c><c r="B4"><v>30<\/v><\/c><\/row>/);
		expect(book.text('xl/worksheets/sheet1.xml')).toContain('<dimension ref="A1:B4"/>');
		// Between two rows, in the order of the sheet.
		writeCells(book, 'Sheet1', { column: 1, row: 2 }, [['甲改']]);
		expect(readCells(book, 'Sheet1', { column: 1, row: 1 }, { columns: 2, rows: 4 })).toEqual([
			['类别', '数量'],
			['甲改', 10],
			['乙', 35],
			['丙', 30],
		]);
		expect(book.text('xl/worksheets/sheet1.xml').indexOf('<row r="2"')).toBeLessThan(book.text('xl/worksheets/sheet1.xml').indexOf('<row r="4"'));
		// Cleared: the cell stays with its style and holds nothing.
		clearCells(book, 'Sheet1', { column: 2, row: 3 }, { columns: 1, rows: 2 });
		expect(readCells(book, 'Sheet1', { column: 2, row: 3 }, { columns: 1, rows: 2 })).toEqual([[null], [null]]);
		expect(book.text('xl/worksheets/sheet1.xml')).toContain('<c r="B3"/>');
	});

	it('makes a workbook of one empty sheet that opens as a package and takes cells', async () => {
		const bytes = await emptyWorkbook('数据');
		const book = await openWorkbook(bytes);
		expect(sheetNames(book)).toEqual(['数据']);
		writeCells(book, '数据', { column: 1, row: 1 }, [
			['', '系列一'],
			['一', 1],
			['二', 2],
		]);
		expect(readCells(book, '数据', { column: 1, row: 1 }, { columns: 2, rows: 3 })).toEqual([
			[null, '系列一'],
			['一', 1],
			['二', 2],
		]);
		expect(book.text('xl/workbook.xml')).toContain('name="数据"');
	});

	it('writes a reference as a chart does and reads one back', () => {
		expect(referenceOf('Sheet1', { column: 1, row: 2 }, { column: 1, row: 4 })).toBe('Sheet1!$A$2:$A$4');
		expect(referenceOf('我的 表', { column: 2, row: 1 })).toBe("'我的 表'!$B$1");
		expect(parseReference('Sheet1!$A$2:$A$4')).toEqual({ sheet: 'Sheet1', from: { column: 1, row: 2 }, to: { column: 1, row: 4 } });
		expect(parseReference("'我的 表'!B2")).toEqual({ sheet: '我的 表', from: { column: 2, row: 2 }, to: { column: 2, row: 2 } });
		expect(parseReference('[Book1]Sheet1!$B$2:$B$3')).toBeNull();
		expect(parseReference('不是引用')).toBeNull();
		expect(a1Of(27, 1)).toBe('AA1');
		expect(a1Of(1, 52)).toBe('A52');
	});
});
