import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { DocxPackage } from '../../src/office/docx/package';
import { applyFilter, clearFilter, distinctValues, filterArea, hiddenByFilter, readFilter, type FilterColumn } from '../../src/office/xlsx/filter';
import { writeCells } from '../../src/office/xlsx/sheet-cells';
import { sheetDoc, sheetsOf } from '../../src/office/xlsx/sheets';

const DETAIL = '明细';
const WHOLE = { first: { column: 1, row: 1 }, last: { column: 5, row: 5 } };
const VALUES = (column: number, ...values: string[]): FilterColumn => ({ column, condition: { kind: 'values', values, blanks: false } });

async function sample(): Promise<DocxPackage> {
	return DocxPackage.open(new Uint8Array(readFileSync(join(import.meta.dirname, '../fixtures/source/销量.xlsx'))));
}
const partOf = (pkg: DocxPackage): string => sheetsOf(pkg).find((one) => one.name === DETAIL)?.part ?? '';
const textOf = (pkg: DocxPackage): string => pkg.text(partOf(pkg));
const hiddenRows = (pkg: DocxPackage): number[] => [...textOf(pkg).matchAll(/<row r="(\d+)"[^>]*hidden="1"/g)].map((one) => Number(one[1]));
/** Hides a row by hand, as a file made elsewhere has it. */
function hideByHand(pkg: DocxPackage, row: number): void {
	pkg.setText(partOf(pkg), textOf(pkg).replace(new RegExp(`<row r="${row}"`), `<row r="${row}" hidden="1"`));
}

describe('filtering the rows of a sheet in the file (chapter 09, X03)', () => {
	it('X03.2 hides the rows that do not hold one of the chosen values, writes the range and the conditions as Excel keeps a filter, and leaves what is not a data row', async () => {
		const pkg = await sample();
		const state = applyFilter(pkg, DETAIL, WHOLE, [VALUES(1, '华东')], []);
		expect(hiddenRows(pkg)).toEqual([3, 5]);
		expect(state).toEqual({ area: WHOLE, columns: [VALUES(1, '华东')], hidden: [3, 5] });
		expect(textOf(pkg)).toContain('<autoFilter ref="A1:E5"><filterColumn colId="0"><filters><filter val="华东"/></filters></filterColumn></autoFilter>');
		// The hidden rows still hold what they held, and the total is of all four.
		expect(textOf(pkg)).toContain('<row r="3" hidden="1" spans="1:5"');
		expect(pkg.text(sheetsOf(pkg).find((one) => one.name === '汇总')?.part ?? '')).toContain('<f>SUM(明细!E2:E5)</f>');
		expect(readFilter(sheetDoc(pkg, partOf(pkg)))).toEqual({ area: WHOLE, columns: [VALUES(1, '华东')] });
	});

	it('X03.2 a row hidden by hand stays hidden under the filter and after the filter is cleared; only the rows the filter hid come back', async () => {
		const pkg = await sample();
		hideByHand(pkg, 4);
		const state = applyFilter(pkg, DETAIL, WHOLE, [VALUES(1, '华东')], []);
		// Row 4 holds 华东, which the filter lets through, and is hidden all the same: it was hidden by hand.
		expect(hiddenRows(pkg)).toEqual([3, 4, 5]);
		expect(state.hidden).toEqual([3, 5]);
		clearFilter(pkg, DETAIL, state.hidden);
		expect(hiddenRows(pkg)).toEqual([4]);
		expect(textOf(pkg)).not.toContain('<autoFilter');
		// A row hidden by hand that the filter would have hidden too is still the hand's: clearing does not show it.
		const other = await sample();
		hideByHand(other, 3);
		const both = applyFilter(other, DETAIL, WHOLE, [VALUES(1, '华东')], []);
		expect(hiddenRows(other)).toEqual([3, 5]);
		expect(both.hidden).toEqual([5]);
		clearFilter(other, DETAIL, both.hidden);
		expect(hiddenRows(other)).toEqual([3]);
	});

	it('X03.2 a filter saved with the file is told apart from rows hidden by hand when the workbook is opened again', async () => {
		const pkg = await sample();
		const first = applyFilter(pkg, DETAIL, WHOLE, [VALUES(1, '华东')], []);
		hideByHand(pkg, 2);
		// The document knows nothing of the filter it finds. Of the rows that are hidden, those that do not match the saved conditions were
		// hidden by the filter; row 2 holds 华东, which the filter lets through, so it was hidden by hand.
		const reopened = await DocxPackage.open(await pkg.bytes());
		const found = readFilter(sheetDoc(reopened, partOf(reopened)))!;
		expect(found.area).toEqual(WHOLE);
		expect(hiddenByFilter(reopened, DETAIL, found.area, found.columns as FilterColumn[])).toEqual([3, 5]);
		const state = applyFilter(reopened, DETAIL, found.area, found.columns as FilterColumn[], [3, 5]);
		expect(hiddenRows(reopened)).toEqual([2, 3, 5]);
		expect(state.hidden).toEqual([3, 5]);
		expect(first.hidden).toEqual([3, 5]);
	});

	it('X03.2 filters by text a cell contains, by a range of numbers, by being empty and by not being empty', async () => {
		const pkg = await sample();
		writeCells(pkg, DETAIL, { column: 7, row: 2 }, [['笔和纸'], [3], [null], ['没有'], [5]]);
		const area = { first: { column: 1, row: 1 }, last: { column: 7, row: 5 } };
		const contains = (text: string): FilterColumn => ({ column: 7, condition: { kind: 'any', tests: [{ operator: 'contains', text }] } });
		// Each filter is told which rows the one before it hid, as the document is; any other hidden row would be taken for one hidden by hand.
		const again = (columns: FilterColumn[], hidden: number[] = []) => applyFilter(pkg, DETAIL, area, columns, hidden).hidden;
		expect(again([contains('纸')])).toEqual([3, 4, 5]);
		const between = (low: number, high: number): FilterColumn => ({ column: 7, condition: { kind: 'all', tests: [{ operator: 'greaterThanOrEqual', number: low }, { operator: 'lessThanOrEqual', number: high }] } });
		expect(again([between(2, 4)], [3, 4, 5])).toEqual([2, 4, 5]);
		expect(textOf(pkg)).toContain('<customFilters and="1"><customFilter operator="greaterThanOrEqual" val="2"/><customFilter operator="lessThanOrEqual" val="4"/></customFilters>');
		const blanks: FilterColumn = { column: 7, condition: { kind: 'blanks' } };
		expect(again([blanks], [2, 4, 5])).toEqual([2, 3, 5]);
		const notBlank: FilterColumn = { column: 7, condition: { kind: 'notBlank' } };
		expect(again([notBlank], [2, 3, 5])).toEqual([4]);
		// Two columns: a row is shown only when it matches both.
		expect(again([VALUES(1, '华东'), notBlank], [4])).toEqual([3, 4, 5]);
		// The conditions are read back as they were written.
		expect(readFilter(sheetDoc(pkg, partOf(pkg)))?.columns).toEqual([VALUES(1, '华东'), notBlank]);
	});

	it('X03.2 lists the values a column holds for choosing among them, with how many times each is there', async () => {
		const pkg = await sample();
		expect(distinctValues(pkg, DETAIL, WHOLE, 1)).toEqual([{ text: '华东', count: 2 }, { text: '华北', count: 2 }]);
		expect(distinctValues(pkg, DETAIL, WHOLE, 3)).toEqual([{ text: '2', count: 1 }, { text: '3', count: 1 }, { text: '4', count: 1 }, { text: '1', count: 1 }]);
	});

	it('X03.2 the range of a filter grows to rows added under it, and rows that match nothing are hidden from then on', async () => {
		const pkg = await sample();
		applyFilter(pkg, DETAIL, WHOLE, [VALUES(1, '华东')], []);
		writeCells(pkg, DETAIL, { column: 1, row: 6 }, [['华北'], ['华东']]);
		const grown = filterArea(sheetDoc(pkg, partOf(pkg)), WHOLE);
		expect(grown).toEqual({ first: { column: 1, row: 1 }, last: { column: 5, row: 7 } });
		const state = applyFilter(pkg, DETAIL, grown, [VALUES(1, '华东')], [3, 5]);
		expect(state.hidden).toEqual([3, 5, 6]);
		expect(textOf(pkg)).toContain('<autoFilter ref="A1:E7">');
	});

	it('X03.2 refuses a filter whose data rows would begin among the rows kept still at the top, and says of one whose conditions another program made that it cannot read them', async () => {
		const pkg = await sample();
		// Two rows are kept still at the top: a filter from the first row would hide a row that stands still, which cannot be.
		pkg.setText(partOf(pkg), textOf(pkg).replace('<pane xSplit="1" ySplit="1"', '<pane xSplit="1" ySplit="2"'));
		expect(() => applyFilter(pkg, DETAIL, WHOLE, [VALUES(1, '华东')], [])).toThrow('冻结');
		pkg.setText(partOf(pkg), textOf(pkg).replace('</sheetData>', '</sheetData><autoFilter ref="A1:E5"><filterColumn colId="0"><top10 top="1" val="10%"/></filterColumn></autoFilter>'));
		const found = readFilter(sheetDoc(pkg, partOf(pkg)))!;
		expect(found.area).toEqual(WHOLE);
		expect(found.columns).toBeNull();
	});
});
