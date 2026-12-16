import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { DocxPackage } from '../../src/office/docx/package';
import { addRule, removeRules, rulesIn, rulesOf } from '../../src/office/xlsx/conditions';
import { sheetDoc, sheetsOf } from '../../src/office/xlsx/sheets';

const DETAIL = '明细';
const SUMMARY = '汇总';

async function sample(): Promise<DocxPackage> {
	return DocxPackage.open(new Uint8Array(readFileSync(join(import.meta.dirname, '../fixtures/source/销量.xlsx'))));
}

const text = (pkg: DocxPackage, part: string): string => pkg.text(part);
const doc = (pkg: DocxPackage, sheet: string) => sheetDoc(pkg, sheetsOf(pkg).find((one) => one.name === sheet)?.part ?? '');
const area = { first: { column: 5, row: 2 }, last: { column: 5, row: 5 } };

const filled = (rgb: string): string => `<dxf><fill><patternFill><bgColor rgb="${rgb}"/></patternFill></fill></dxf>`;

describe('conditional formats as the file keeps them (chapter 09, X01)', () => {
	it('gives cells a rule that fills them with a colour when their value compares as said, with the format the colour is kept in', async () => {
		const pkg = await sample();
		expect(rulesIn(pkg, DETAIL)).toEqual([]);
		addRule(pkg, doc(pkg, DETAIL), area, { comparison: 'greaterThan', values: [17], fill: '#ffff00' });
		expect(text(pkg, 'xl/worksheets/sheet1.xml')).toContain(
			'</sheetData><conditionalFormatting sqref="E2:E5"><cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>17</formula></cfRule></conditionalFormatting><pageMargins',
		);
		// The colour is a fill as a style sheet keeps a fill, within the element that says it is one: that is what the engine paints, and what Excel expects.
		expect(text(pkg, 'xl/styles.xml')).toContain(`<dxfs count="1">${filled('FFFFFF00')}</dxfs><tableStyles`);
		expect(rulesIn(pkg, DETAIL)).toEqual([{ sqref: 'E2:E5', kind: 'cellIs', operator: 'greaterThan', formulas: ['17'], priority: 1, dxf: '0', fill: '#ffff00' }]);
		// The same colour is one format; another colour is another.
		addRule(pkg, doc(pkg, DETAIL), { first: { column: 3, row: 2 }, last: { column: 3, row: 5 } }, { comparison: 'lessThanOrEqual', values: [3], fill: '#FFFF00' });
		addRule(pkg, doc(pkg, DETAIL), { first: { column: 4, row: 2 }, last: { column: 4, row: 5 } }, { comparison: 'between', values: [5, 8], fill: '#c6efce' });
		expect(text(pkg, 'xl/styles.xml')).toContain(`<dxfs count="2">${filled('FFFFFF00')}${filled('FFC6EFCE')}</dxfs>`);
		expect(text(pkg, 'xl/worksheets/sheet1.xml')).toContain('<cfRule type="cellIs" dxfId="0" priority="2" operator="lessThanOrEqual"><formula>3</formula></cfRule>');
		expect(text(pkg, 'xl/worksheets/sheet1.xml')).toContain('<cfRule type="cellIs" dxfId="1" priority="3" operator="between"><formula>5</formula><formula>8</formula></cfRule>');
		expect(rulesIn(pkg, DETAIL).map((one) => [one.sqref, one.operator, one.dxf, one.fill])).toEqual([
			['E2:E5', 'greaterThan', '0', '#ffff00'],
			['C2:C5', 'lessThanOrEqual', '0', '#ffff00'],
			['D2:D5', 'between', '1', '#c6efce'],
		]);
		// Rules for the same rectangle are kept together, and one of the same kind gives way to the new one.
		addRule(pkg, doc(pkg, DETAIL), area, { comparison: 'greaterThan', values: [18], fill: '#ffcccc' });
		addRule(pkg, doc(pkg, DETAIL), area, { comparison: 'lessThan', values: [5], fill: '#ffcccc' });
		expect(text(pkg, 'xl/worksheets/sheet1.xml')).toContain(
			'<conditionalFormatting sqref="E2:E5"><cfRule type="cellIs" dxfId="2" priority="4" operator="greaterThan"><formula>18</formula></cfRule><cfRule type="cellIs" dxfId="2" priority="5" operator="lessThan"><formula>5</formula></cfRule></conditionalFormatting>',
		);
		expect(rulesIn(pkg, DETAIL).map((one) => [one.sqref, one.operator, one.priority])).toEqual([
			['C2:C5', 'lessThanOrEqual', 2],
			['D2:D5', 'between', 3],
			['E2:E5', 'greaterThan', 4],
			['E2:E5', 'lessThan', 5],
		]);
		// The order of the rules runs through the whole workbook.
		addRule(pkg, doc(pkg, SUMMARY), { first: { column: 2, row: 2 }, last: { column: 2, row: 2 } }, { comparison: 'equal', values: [0], fill: '#ffcccc' });
		expect(text(pkg, 'xl/worksheets/sheet2.xml')).toContain('<conditionalFormatting sqref="B2"><cfRule type="cellIs" dxfId="2" priority="6" operator="equal"><formula>0</formula></cfRule></conditionalFormatting><pageMargins');
		// A file whose style sheet had no differential formats gets them in their place.
		const bare = await sample();
		bare.setText('xl/styles.xml', text(bare, 'xl/styles.xml').replace(/<dxfs[^>]*>.*?<\/dxfs>|<dxfs[^>]*\/>/, ''));
		addRule(bare, doc(bare, DETAIL), area, { comparison: 'greaterThan', values: [1], fill: '#ff0000' });
		expect(text(bare, 'xl/styles.xml')).toContain(`<dxfs count="1">${filled('FFFF0000')}</dxfs><tableStyles`);
		// What cannot be said is refused before anything is written.
		expect(() => addRule(pkg, doc(pkg, DETAIL), area, { comparison: 'between', values: [1], fill: '#ffcccc' })).toThrow('比较方式或数值');
		expect(() => addRule(pkg, doc(pkg, DETAIL), area, { comparison: 'greaterThan', values: [Number.NaN], fill: '#ffcccc' })).toThrow('比较方式或数值');
		expect(() => addRule(pkg, doc(pkg, DETAIL), area, { comparison: 'greaterThan', values: [1], fill: 'red' })).toThrow('颜色');
	});

	it('reads what a file holds of rules, with the colour of each that is said, and takes away the rules that name the cells', async () => {
		const pkg = await sample();
		const own = '<dxf><font><b/><color theme="1"/></font><fill><patternFill patternType="solid"><fgColor rgb="FFFFC7CE"/><bgColor indexed="64"/></patternFill></fill></dxf>';
		const plain = '<dxf><font><color rgb="FF9C0006"/></font></dxf>';
		pkg.setText('xl/styles.xml', text(pkg, 'xl/styles.xml').replace(/<dxfs[^>]*>.*?<\/dxfs>|<dxfs[^>]*\/>/, `<dxfs count="2">${own}${plain}</dxfs>`));
		pkg.setText(
			'xl/worksheets/sheet1.xml',
			text(pkg, 'xl/worksheets/sheet1.xml').replace(
				'<pageMargins',
				'<conditionalFormatting sqref="A1:E5"><cfRule type="expression" priority="1"><formula>A1&gt;100</formula></cfRule></conditionalFormatting><conditionalFormatting sqref="B2:B5 E2"><cfRule type="cellIs" dxfId="0" priority="2" operator="notEqual"><formula>0</formula></cfRule></conditionalFormatting><pageMargins',
			),
		);
		expect(rulesIn(pkg, DETAIL)).toEqual([
			{ sqref: 'A1:E5', kind: 'expression', operator: null, formulas: ['A1>100'], priority: 1, dxf: null, fill: null },
			{ sqref: 'B2:B5 E2', kind: 'cellIs', operator: 'notEqual', formulas: ['0'], priority: 2, dxf: '0', fill: '#ffc7ce' },
		]);
		expect(rulesIn(pkg, SUMMARY)).toEqual([]);
		const one = doc(pkg, DETAIL);
		addRule(pkg, one, { first: { column: 5, row: 2 }, last: { column: 5, row: 5 } }, { comparison: 'greaterThan', values: [17], fill: '#ffff00' });
		addRule(pkg, one, { first: { column: 1, row: 6 }, last: { column: 1, row: 9 } }, { comparison: 'greaterThan', values: [17], fill: '#ffff00' });
		expect(rulesOf(one).map((rule) => rule.sqref)).toEqual(['A1:E5', 'B2:B5 E2', 'E2:E5', 'A6:A9']);
		// B2:B5 and E2 are within the rectangle, and so is E2:E5; A1:E5 covers more than the rectangle, and A6:A9 reaches below it: both stay whole.
		expect(removeRules(one, { first: { column: 2, row: 1 }, last: { column: 6, row: 6 } })).toBe(3);
		expect(text(pkg, 'xl/worksheets/sheet1.xml')).not.toContain('B2:B5');
		expect(text(pkg, 'xl/worksheets/sheet1.xml')).toContain('<conditionalFormatting sqref="A1:E5"><cfRule type="expression" priority="1"><formula>A1&gt;100</formula></cfRule></conditionalFormatting>');
		expect(text(pkg, 'xl/worksheets/sheet1.xml')).toContain('<conditionalFormatting sqref="A6:A9">');
		expect(text(pkg, 'xl/worksheets/sheet1.xml')).not.toContain('E2:E5');
		// A rule over more cells than are selected is not one of the cells selected: it stays whole.
		const other = doc(pkg, SUMMARY);
		addRule(pkg, other, { first: { column: 1, row: 1 }, last: { column: 3, row: 6 } }, { comparison: 'greaterThan', values: [1], fill: '#ffff00' });
		expect(removeRules(other, { first: { column: 1, row: 1 }, last: { column: 1, row: 1 } })).toBe(0);
		expect(rulesOf(other).map((rule) => [rule.sqref, rule.operator])).toEqual([['A1:C6', 'greaterThan']]);
		expect(removeRules(other, { first: { column: 1, row: 1 }, last: { column: 3, row: 6 } })).toBe(1);
		expect(rulesOf(other)).toEqual([]);
		expect(text(pkg, 'xl/worksheets/sheet2.xml')).not.toContain('conditionalFormatting');
	});
});
