import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { DocxPackage } from '../../src/office/docx/package';
import { filedCells, formatsOf } from '../../src/office/xlsx/styles';

const DETAIL = '明细';
const M = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

async function sample(): Promise<DocxPackage> {
	return DocxPackage.open(new Uint8Array(readFileSync(join(import.meta.dirname, '../fixtures/source/销量.xlsx'))));
}

/** A workbook of one sheet with the styles and the cells given. */
function workbook(styles: string, cells: string, strings = ''): DocxPackage {
	const pkg = DocxPackage.empty();
	pkg.setText('xl/workbook.xml', `<workbook xmlns="${M}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet sheetId="1" name="S" r:id="rId1"/></sheets></workbook>`);
	pkg.setText('xl/_rels/workbook.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>');
	pkg.setText('xl/worksheets/sheet1.xml', `<worksheet xmlns="${M}"><sheetData>${cells}</sheetData></worksheet>`);
	pkg.setText('xl/styles.xml', `<styleSheet xmlns="${M}">${styles}</styleSheet>`);
	if (strings !== '') pkg.setText('xl/sharedStrings.xml', `<sst xmlns="${M}" count="2" uniqueCount="2">${strings}</sst>`);
	return pkg;
}

const values = (pkg: DocxPackage, first: { column: number; row: number }, last: { column: number; row: number }, sheet = 'S'): unknown[] => filedCells(pkg, sheet, first, last).flat().map((one) => one.value);
const cell = (r: string, attributes: string, inside: string): string => `<c r="${r}"${attributes === '' ? '' : ` ${attributes}`}>${inside}</c>`;

describe('the cells of a rectangle as the file keeps them, and the formats of their styles (chapter 09, X01)', () => {
	it('reads what each cell of the sample holds — a shared string, a number, a formula — with the number of its style, and empty cells past what is written', async () => {
		const pkg = await sample();
		const text = (value: string) => ({ kind: 'text', value });
		const number = (value: number) => ({ kind: 'number', value });
		expect(values(pkg, { column: 1, row: 1 }, { column: 5, row: 2 }, DETAIL)).toEqual([text('地区'), text('产品'), text('数量'), text('单价'), text('金额'), text('华东'), text('笔'), number(2), number(10), number(20)]);
		expect(filedCells(pkg, DETAIL, { column: 5, row: 2 }, { column: 5, row: 5 }).map((line) => [line[0]?.formula, line[0]?.style, line[0]?.value])).toEqual([
			['C2*D2', 0, number(20)],
			['C3*D3', 0, number(15)],
			['C4*D4', 0, number(20)],
			['C5*D5', 0, number(10)],
		]);
		// A cell the file does not write is empty, with the default style; the title of the summary sheet has the style that centres it.
		expect(values(pkg, { column: 1, row: 6 }, { column: 3, row: 7 }, DETAIL)).toEqual([{ kind: 'empty' }, { kind: 'empty' }, { kind: 'empty' }, { kind: 'empty' }, { kind: 'empty' }, { kind: 'empty' }]);
		expect(filedCells(pkg, '汇总', { column: 1, row: 1 }, { column: 3, row: 2 }).map((line) => line.map((one) => [one.value, one.style, one.formula]))).toEqual([
			[[text('销售汇总'), 1, null], [{ kind: 'empty' }, 1, null], [{ kind: 'empty' }, 1, null]],
			[[{ kind: 'empty' }, 0, null], [number(65), 0, 'SUM(明细!E2:E5)'], [{ kind: 'empty' }, 0, null]],
		]);
	});

	it('reads text kept in the cell, rich text without its guide to how it is read, a boolean, an error, and a formula that cells share written out as each cell means it', () => {
		const pkg = workbook(
			'<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>',
			'<row r="1">' +
				cell('A1', 't="s"', '<v>0</v>') +
				cell('B1', 't="inlineStr"', '<is><t xml:space="preserve">  内联 </t></is>') +
				cell('C1', 't="s"', '<v>1</v>') +
				cell('D1', 't="b"', '<v>1</v>') +
				cell('E1', 't="e"', '<v>#REF!</v>') +
				cell('F1', '', '<f t="shared" ref="F1:F3" si="0">A1*2</f><v>3</v>') +
				cell('G1', '', '<v>abc</v>') +
				cell('H1', 't="str"', '<v>=A1</v>') +
				'</row>' +
				'<row r="2">' + cell('B2', 't="b"', '<v>0</v>') + cell('F2', '', '<f t="shared" si="0"/><v>5</v>') + '</row>' +
				'<row r="3">' + cell('F3', '', '<f t="shared" si="0"/><v>7</v>') + cell('E3', 't="e"', '<v>#SPILL!</v>') + '</row>',
			'<si><r><t>粗</t></r><r><rPr><b/></rPr><t>体</t></r><rPh sb="0" eb="1"><t>ルビ</t></rPh><phoneticPr fontId="0"/></si><si><t></t></si>',
		);
		const text = (value: string) => ({ kind: 'text', value });
		expect(values(pkg, { column: 1, row: 1 }, { column: 8, row: 1 })).toEqual([text('粗体'), text('  内联 '), { kind: 'empty' }, { kind: 'bool', value: true }, { kind: 'error', value: '#REF!' }, { kind: 'number', value: 3 }, { kind: 'empty' }, text('=A1')]);
		const shared = filedCells(pkg, 'S', { column: 6, row: 1 }, { column: 6, row: 3 }).map((line) => line[0]?.formula);
		expect(shared).toEqual(['A1*2', 'A2*2', 'A3*2']);
		expect(values(pkg, { column: 2, row: 2 }, { column: 2, row: 2 })).toEqual([{ kind: 'bool', value: false }]);
		expect(values(pkg, { column: 5, row: 3 }, { column: 5, row: 3 })).toEqual([{ kind: 'error', value: '#SPILL!' }]);
	});

	it('says of a style its number format and the look of it the engine can set again; what a style leaves at its default is cleared, so that a paste does not leave the old look', () => {
		const pkg = workbook(
			'<numFmts count="1"><numFmt numFmtId="164" formatCode="#,##0.00"/></numFmts>' +
				'<fonts count="3"><font><sz val="11"/><name val="Calibri"/><color theme="1"/></font><font><b/><i/><strike/><sz val="14"/><name val="SimSun"/><color rgb="FFFF0000"/></font><font><sz val="12"/><name val="Arial"/></font></fonts>' +
				'<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor indexed="13"/><bgColor indexed="64"/></patternFill></fill></fills>' +
				'<borders count="3"><border><left/><right/><top/><bottom/><diagonal/></border><border><left style="thin"><color rgb="FF0000FF"/></left><right style="thin"><color rgb="FF0000FF"/></right><top style="thin"><color rgb="FF0000FF"/></top><bottom style="thin"><color rgb="FF0000FF"/></bottom><diagonal/></border><border><left style="dashed"/><right style="thin"/></border></borders>' +
				'<cellXfs count="3">' +
				'<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
				'<xf numFmtId="164" fontId="1" fillId="2" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>' +
				'<xf numFmtId="9" fontId="2" fillId="0" borderId="2" xfId="0" applyNumberFormat="1" applyBorder="1"><alignment horizontal="right"/></xf>' +
				'</cellXfs>',
			'',
		);
		expect(formatsOf(pkg, 1)).toEqual({
			numberFormat: '#,##0.00',
			patch: { bold: true, italic: true, strikethrough: true, fontFamily: 'SimSun', fontSize: 14, textColor: '#ff0000', fillColor: '#ffff00', border: { preset: 'outer', style: 'solid', color: '#0000ff' }, horizontalAlignment: 'center', verticalAlignment: 'middle', textWrapping: 'wrap' },
		});
		// A style without a theme to read its colour from, and with two sides bordered, which is not one look the engine can set: those are left for clearing.
		expect(formatsOf(pkg, 2)).toEqual({
			numberFormat: '0%',
			patch: { fontFamily: 'Arial', fontSize: 12, border: { preset: 'none' }, horizontalAlignment: 'right', textWrapping: 'overflow', clear: ['bold', 'italic', 'strikethrough', 'textColor', 'fillColor'] },
		});
		expect(formatsOf(pkg, 0)).toEqual({ numberFormat: null, patch: { fontFamily: 'Calibri', fontSize: 11, border: { preset: 'none' }, textWrapping: 'overflow', clear: ['bold', 'italic', 'strikethrough', 'textColor', 'fillColor'] } });
		// A style the sheet does not have is the default one.
		expect(formatsOf(pkg, 9)).toEqual(formatsOf(pkg, 0));
	});
});
