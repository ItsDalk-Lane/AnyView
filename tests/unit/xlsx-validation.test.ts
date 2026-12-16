import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { DocxPackage } from '../../src/office/docx/package';
import { dateSerial, dateText, firstRefusal, listValues, refusalFor, ruleFor, setValidation, validationsOf, type Commit, type Rule } from '../../src/office/xlsx/validation';
import { sheetDoc, sheetsOf } from '../../src/office/xlsx/sheets';

const DETAIL = '明细';
const area = (firstColumn: number, firstRow: number, lastColumn: number, lastRow: number) => ({ first: { column: firstColumn, row: firstRow }, last: { column: lastColumn, row: lastRow } });

async function sample(): Promise<DocxPackage> {
	return DocxPackage.open(new Uint8Array(readFileSync(join(import.meta.dirname, '../fixtures/source/销量.xlsx'))));
}
const partOf = (pkg: DocxPackage): string => sheetsOf(pkg).find((one) => one.name === DETAIL)?.part ?? '';
const textOf = (pkg: DocxPackage): string => pkg.text(partOf(pkg));
const docOf = (pkg: DocxPackage) => sheetDoc(pkg, partOf(pkg));
const value = (row: number, column: number, input: string): Commit => ({ row, column, input, kind: 'value' });

describe('what may be written into a cell (chapter 09, X03)', () => {
	it('X03.3 gives cells a list to choose from, as Excel keeps it, reads it back, and keeps out what is not in it', async () => {
		const pkg = await sample();
		const rule: Rule = { kind: 'list', formula: '"笔,纸"' };
		setValidation(pkg, DETAIL, area(2, 2, 2, 5), rule, true);
		expect(textOf(pkg)).toContain('<dataValidations count="1"><dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="B2:B5"><formula1>"笔,纸"</formula1></dataValidation></dataValidations>');
		expect(validationsOf(docOf(pkg))).toEqual([{ area: area(2, 2, 2, 5), rule, allowBlank: true, message: null }]);
		expect(ruleFor(docOf(pkg), 3, 2)?.rule).toEqual(rule);
		expect(ruleFor(docOf(pkg), 3, 3)).toBeNull();
		const kept = ruleFor(docOf(pkg), 2, 2)!;
		expect(refusalFor(pkg, DETAIL, kept, value(2, 2, '笔'))).toBeNull();
		expect(refusalFor(pkg, DETAIL, kept, value(2, 2, ' 墨 '))).toBe('B2 只能是列表里的一个值：笔、纸');
		expect(refusalFor(pkg, DETAIL, kept, value(2, 2, ''))).toBeNull();
		// A formula is not judged, as Excel does not judge it.
		expect(refusalFor(pkg, DETAIL, kept, { row: 2, column: 2, input: '=A2', kind: 'formula' })).toBeNull();
	});

	it('X03.3 a list may name cells, and what they hold is what may be written', async () => {
		const pkg = await sample();
		const rule: Rule = { kind: 'list', formula: '$B$2:$B$3' };
		setValidation(pkg, DETAIL, area(2, 2, 2, 5), rule, false);
		expect(listValues(pkg, DETAIL, { kind: 'list', formula: '$B$2:$B$3' })).toEqual(['笔', '纸']);
		const kept = ruleFor(docOf(pkg), 5, 2)!;
		expect(refusalFor(pkg, DETAIL, kept, value(5, 2, '纸'))).toBeNull();
		expect(refusalFor(pkg, DETAIL, kept, value(5, 2, '墨'))).toBe('B5 只能是列表里的一个值：笔、纸');
		// The rule does not allow an empty cell.
		expect(refusalFor(pkg, DETAIL, kept, { row: 5, column: 2, input: '', kind: 'clear' })).toBe('B5 不能留空');
	});

	it('X03.3 keeps whole numbers and decimals within a range, with the bounds written as numbers or as cells', async () => {
		const pkg = await sample();
		const whole: Rule = { kind: 'number', whole: true, limit: { operator: 'between', low: '2', high: '4' } };
		setValidation(pkg, DETAIL, area(3, 2, 3, 5), whole, false);
		expect(textOf(pkg)).toContain('<dataValidation type="whole" operator="between" allowBlank="0" showInputMessage="1" showErrorMessage="1" sqref="C2:C5"><formula1>2</formula1><formula2>4</formula2></dataValidation>');
		const kept = ruleFor(docOf(pkg), 2, 3)!;
		expect(refusalFor(pkg, DETAIL, kept, value(2, 3, '3'))).toBeNull();
		expect(refusalFor(pkg, DETAIL, kept, value(2, 3, '2.5'))).toBe('C2 要填整数');
		expect(refusalFor(pkg, DETAIL, kept, value(2, 3, '5'))).toBe('C2 的整数要在 2 到 4 之间');
		expect(refusalFor(pkg, DETAIL, kept, value(2, 3, '许多'))).toBe('C2 要填整数');
		expect(refusalFor(pkg, DETAIL, kept, value(2, 3, ''))).toBe('C2 不能留空');
		const decimal: Rule = { kind: 'number', whole: false, limit: { operator: 'greaterThanOrEqual', low: '0.5', high: null } };
		setValidation(pkg, DETAIL, area(4, 2, 4, 5), decimal, true);
		const price = ruleFor(docOf(pkg), 3, 4)!;
		expect(refusalFor(pkg, DETAIL, price, value(3, 4, '0.5'))).toBeNull();
		expect(refusalFor(pkg, DETAIL, price, value(3, 4, '1e3'))).toBeNull();
		expect(refusalFor(pkg, DETAIL, price, value(3, 4, '0.2'))).toBe('D3 的数要不小于 0.5');
		// The bounds name cells: C2 holds 2 and C4 holds 4.
		const byCells: Rule = { kind: 'number', whole: true, limit: { operator: 'between', low: '$C$2', high: '$C$4' } };
		setValidation(pkg, DETAIL, area(3, 2, 3, 5), byCells, true);
		const fromCells = ruleFor(docOf(pkg), 5, 3)!;
		expect(refusalFor(pkg, DETAIL, fromCells, value(5, 3, '3'))).toBeNull();
		expect(refusalFor(pkg, DETAIL, fromCells, value(5, 3, '5'))).toBe('C5 的整数要在 2 到 4 之间');
		// The rules stand in the order the file keeps them, the one set last at the end.
		expect(validationsOf(docOf(pkg)).map((one) => one.rule)).toEqual([decimal, byCells]);
	});

	it('X03.3 keeps dates within a range, counted as the file counts them, in either of its two calendars', async () => {
		const pkg = await sample();
		expect(dateSerial(pkg, '2026-01-05')).toBe(46027);
		expect(dateText(pkg, 46027)).toBe('2026-01-05');
		expect(dateSerial(pkg, '2026/1/5 12:30')).toBe(46027 + 12.5 / 24);
		expect(dateSerial(pkg, '2026-02-30')).toBeNull();
		const rule: Rule = { kind: 'date', limit: { operator: 'between', low: String(dateSerial(pkg, '2026-01-01')), high: String(dateSerial(pkg, '2026-12-31')) } };
		setValidation(pkg, DETAIL, area(5, 2, 5, 5), rule, false);
		expect(textOf(pkg)).toContain('<dataValidation type="date" operator="between"');
		const kept = ruleFor(docOf(pkg), 2, 5)!;
		expect(refusalFor(pkg, DETAIL, kept, value(2, 5, '2026-1-5'))).toBeNull();
		expect(refusalFor(pkg, DETAIL, kept, value(2, 5, '2027-1-1'))).toBe('E2 的日期要在 2026-01-01 到 2026-12-31 之间');
		expect(refusalFor(pkg, DETAIL, kept, value(2, 5, '纸'))).toBe('E2 要填日期，如 2026-01-05');
		// A workbook that counts from 1904 counts the same day 1462 days lower.
		const other = await sample();
		other.setText('xl/workbook.xml', other.text('xl/workbook.xml').replace('<workbookPr ', '<workbookPr date1904="1" '));
		expect(dateSerial(other, '2026-01-05')).toBe(46027 - 1462);
		expect(dateText(other, 46027 - 1462)).toBe('2026-01-05');
	});

	it('X03.3 a rule takes over the cells a new one covers and no others; a rule of a kind not read here is kept outside them and never enforced', async () => {
		const pkg = await sample();
		setValidation(pkg, DETAIL, area(2, 2, 2, 5), { kind: 'list', formula: '"笔,纸"' }, true);
		pkg.setText(partOf(pkg), textOf(pkg).replace('</dataValidations>', '<dataValidation type="custom" sqref="A2:A5"><formula1>TRUE</formula1></dataValidation></dataValidations>'));
		setValidation(pkg, DETAIL, area(2, 3, 3, 4), { kind: 'number', whole: true, limit: { operator: 'between', low: '2', high: '4' } }, false);
		expect(textOf(pkg)).toContain('sqref="B2 B5"');
		expect(textOf(pkg)).toContain('sqref="A2:A5"');
		// The rule of a kind not read here is not among those enforced; the list is left with the two cells the new rule does not cover.
		expect(validationsOf(docOf(pkg)).map((one) => one.area)).toEqual([area(2, 2, 2, 2), area(2, 5, 2, 5), area(2, 3, 3, 4)]);
		setValidation(pkg, DETAIL, area(1, 3, 2, 3), { kind: 'list', formula: '"华东,华北"' }, true);
		expect(textOf(pkg)).toContain('type="custom" sqref="A2 A4:A5"');
		// Taking rules away from B2:B5 leaves the cells of other columns under their rules: the number rule keeps C4, which the list on A3:B3 did
		// not take from it, and C3, which it did.
		setValidation(pkg, DETAIL, area(2, 2, 2, 5), null, false);
		expect(validationsOf(docOf(pkg)).map((one) => [one.area, one.rule.kind])).toEqual([[area(3, 4, 3, 4), 'number'], [area(3, 3, 3, 3), 'number'], [area(1, 3, 1, 3), 'list']]);
		expect(textOf(pkg)).toContain('count="3"');
		// The message a rule of the file carries is said in place of the one made here.
		pkg.setText(partOf(pkg), textOf(pkg).replace('type="whole"', 'type="whole"').replace('<formula1>2</formula1>', '<error title="数量"><text>数量只能是 2 到 4</text></error><formula1>2</formula1>'));
		const withMessage = ruleFor(docOf(pkg), 3, 3)!;
		expect(refusalFor(pkg, DETAIL, withMessage, value(3, 3, '9'))).toBe('数量只能是 2 到 4');
	});

	it('X03.3 of what is about to be written into several cells at once, the first that may not be is named', async () => {
		const pkg = await sample();
		setValidation(pkg, DETAIL, area(3, 2, 3, 5), { kind: 'number', whole: true, limit: { operator: 'between', low: '2', high: '4' } }, false);
		expect(firstRefusal(pkg, DETAIL, [value(2, 3, '3'), value(3, 3, '9'), value(4, 3, '9')])).toEqual({ cell: 'C3', message: 'C3 的整数要在 2 到 4 之间' });
		expect(firstRefusal(pkg, DETAIL, [value(2, 3, '3'), value(3, 3, '4')])).toBeNull();
	});
});
