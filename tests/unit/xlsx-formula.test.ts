import { describe, expect, it } from 'vitest';
import {
	checkedFormula,
	copiedFormula,
	lettersOf,
	movedFormula,
	read,
	readReference,
	referencesIn,
	renamedFormula,
	withoutSheet,
	writeReference,
	type Change,
	type Place,
	type Reference,
} from '../../src/office/xlsx/formula';

/** A place that moves: column and row from 1. */
const at = (column: number, row: number, columnFixed = false, rowFixed = false): Place => ({ column, row, columnFixed, rowFixed });
const cell = (column: number, row: number): Reference => ({ sheet: null, from: at(column, row), to: null });
const range = (firstColumn: number, firstRow: number, lastColumn: number, lastRow: number, sheet: string | null = null): Reference => ({ sheet, from: at(firstColumn, firstRow), to: at(lastColumn, lastRow) });
const rows = (sheet: string, atRow: number, count: number, home = sheet): Change => ({ kind: 'rows', at: atRow, count, sheet, home });
const columns = (sheet: string, atColumn: number, count: number, home = sheet): Change => ({ kind: 'columns', at: atColumn, count, sheet, home });

describe('formulas: references are found and moved as the sheet changes under them (chapter 09)', () => {
	it('reads a formula into its references and the rest, leaving strings, numbers, errors and names alone, and writes it back as it was', () => {
		expect(referencesIn('SUM(A1:B2)+C3*$D$4')).toEqual([range(1, 1, 2, 2), cell(3, 3), { sheet: null, from: at(4, 4, true, true), to: null }]);
		expect(referencesIn('"A1" & "x"&B2')).toEqual([cell(2, 2)]);
		expect(referencesIn('IF(A1>1,"C3",LOG10(A2))')).toEqual([cell(1, 1), cell(1, 2)]);
		expect(referencesIn('明细!E2:E5')).toEqual([range(5, 2, 5, 5, '明细')]);
		expect(referencesIn("'My Sheet'!$A$1:'My Sheet'!B2")).toEqual([{ sheet: 'My Sheet', from: at(1, 1, true, true), to: at(2, 2) }]);
		expect(referencesIn("'It''s'!A1")).toEqual([{ sheet: "It's", from: at(1, 1), to: null }]);
		expect(referencesIn('Jan:Dec!A1:B2')).toEqual([range(1, 1, 2, 2, 'Jan:Dec')]);
		expect(referencesIn('1.5E2+Tax_Rate*B1+#DIV/0!')).toEqual([cell(2, 1)]);
		expect(referencesIn('SUM(A1:A5,明细!B2,B3:B4)')).toEqual([range(1, 1, 1, 5), { sheet: '明细', from: at(2, 2), to: null }, range(2, 3, 2, 4)]);
		// What is read is written back as it was, quotes and all.
		for (const formula of ['SUM(A1:B2)+C3*$D$4', '明细!E2:E5', "'My Sheet'!$A$1:B2", "'It''s'!A1+IF(A1>1,\"a\"\"b\",0)", 'Jan:Dec!A1', '1.5E2+Tax_Rate*B1+#DIV/0!', 'TRUE&&FALSE', 'A1:B2 C3', '{1,2;"A1"}']) {
			expect(read(formula).map((one) => (one.kind === 'text' ? one.text : writeReference(one.reference))).join(''), formula).toBe(formula);
		}
		// A range whose end names the sheet again is written with it once.
		expect(read("'My Sheet'!$A$1:'My Sheet'!B2").map((one) => (one.kind === 'text' ? one.text : writeReference(one.reference))).join('')).toBe("'My Sheet'!$A$1:B2");
		expect(readReference('明细!E2:E5')).toEqual(range(5, 2, 5, 5, '明细'));
		expect(readReference('SUM(A1)')).toBeNull();
		expect(readReference('A1+B1')).toBeNull();
		expect([lettersOf(1), lettersOf(26), lettersOf(27), lettersOf(28), lettersOf(52), lettersOf(16384)]).toEqual(['A', 'Z', 'AA', 'AB', 'AZ', 'XFD']);
	});

	it('moves references as rows are inserted and deleted: inside a range it grows or shrinks, before it the range moves, a cell among the deleted ones is left with nothing', () => {
		// Inserted above the third row: the range takes the row in; above the first, the range moves; after it, nothing changes.
		expect(movedFormula('SUM(A1:A5)', rows('明细', 3, 1))).toBe('SUM(A1:A6)');
		expect(movedFormula('SUM(A1:A5)', rows('明细', 1, 1))).toBe('SUM(A2:A6)');
		expect(movedFormula('SUM(A1:A5)', rows('明细', 6, 1))).toBe('SUM(A1:A5)');
		expect(movedFormula('SUM(A1:A5)', rows('明细', 1, 2))).toBe('SUM(A3:A7)');
		// One row deleted inside the range, its last row, its first row, and all of it: the range is what is left of it.
		expect(movedFormula('SUM(A1:A5)', rows('明细', 3, -1))).toBe('SUM(A1:A4)');
		expect(movedFormula('SUM(A1:A5)', rows('明细', 5, -1))).toBe('SUM(A1:A4)');
		expect(movedFormula('SUM(A1:A5)', rows('明细', 1, -1))).toBe('SUM(A1:A4)');
		expect(movedFormula('SUM(A1:A5)', rows('明细', 2, -2))).toBe('SUM(A1:A3)');
		expect(movedFormula('SUM(A1:A5)', rows('明细', 1, -5))).toBe('SUM(#REF!)');
		expect(movedFormula('SUM(A1:A5)', rows('明细', 3, -10))).toBe('SUM(A1:A2)');
		// Single cells below the place move up or down; one deleted is #REF!; one above stays. A fixed end moves with the row it is in: it is the sheet that changed, not a copy.
		expect(movedFormula('C2*$D$2', rows('明细', 2, 1))).toBe('C3*$D$3');
		expect(movedFormula('C2*$D$2', rows('明细', 2, -1))).toBe('#REF!*#REF!');
		expect(movedFormula('C2*$D$2', rows('明细', 3, 1))).toBe('C2*$D$2');
		expect(movedFormula('C2*$D$2', rows('明细', 3, -1))).toBe('C2*$D$2');
		// A reference written backwards comes out forwards, with what is left of it.
		expect(movedFormula('SUM(A5:A1)', rows('明细', 2, -1))).toBe('SUM(A1:A4)');
		// Strings are not moved.
		expect(movedFormula('"A1"&A1', rows('明细', 1, -1))).toBe('"A1"&#REF!');
	});

	it('moves references as columns are inserted and deleted, by letters', () => {
		expect(movedFormula('SUM(A1:A5)', columns('明细', 1, 1))).toBe('SUM(B1:B5)');
		expect(movedFormula('SUM(A1:A5)', columns('明细', 2, 1))).toBe('SUM(A1:A5)');
		expect(movedFormula('SUM(A1:C5)', columns('明细', 2, 1))).toBe('SUM(A1:D5)');
		expect(movedFormula('SUM(A1:C5)', columns('明细', 3, -1))).toBe('SUM(A1:B5)');
		expect(movedFormula('SUM(A1:C5)', columns('明细', 1, -1))).toBe('SUM(A1:B5)');
		expect(movedFormula('SUM(A1:C5)', columns('明细', 1, -3))).toBe('SUM(#REF!)');
		expect(movedFormula('SUM(A1:C5)', columns('明细', 26, 1))).toBe('SUM(A1:C5)');
		expect(movedFormula('SUM(AA1:AB5)', columns('明细', 27, 1))).toBe('SUM(AB1:AC5)');
		expect(movedFormula('SUM(A1:C5)', columns('明细', 2, 2))).toBe('SUM(A1:E5)');
		// Fixed ends are moved by a structural change all the same: the row itself moved.
		expect(movedFormula('$A$1+$B$1', columns('明细', 1, 1))).toBe('$B$1+$C$1');
	});

	it('leaves references to other sheets alone, and moves a sheet-qualified reference only for the sheet it names', () => {
		const onSummary = rows('明细', 2, 1, '汇总');
		expect(movedFormula('SUM(明细!E2:E5)', onSummary)).toBe('SUM(明细!E3:E6)');
		expect(movedFormula('SUM(明细!E2:E5)+B2', onSummary)).toBe('SUM(明细!E3:E6)+B2');
		expect(movedFormula("'My Sheet'!A1:A3+明细!A1", onSummary)).toBe("'My Sheet'!A1:A3+明细!A1");
		expect(movedFormula("'My Sheet'!A1:A3+明细!A2", onSummary)).toBe("'My Sheet'!A1:A3+明细!A3");
		expect(movedFormula('Jan:Dec!A1', onSummary)).toBe('Jan:Dec!A1');
		// The same change seen from the sheet it is in moves the references without a sheet, and those naming it.
		expect(movedFormula('C2*D2+明细!C2', rows('明细', 2, 1))).toBe('C3*D3+明细!C3');
		expect(movedFormula('汇总!B2+B2', rows('明细', 2, 1))).toBe('汇总!B2+B3');
		// Above the first row a reference moves whole.
		expect(movedFormula('SUM(明细!E2:E5)', rows('明细', 1, 1, '汇总'))).toBe('SUM(明细!E3:E6)');
	});

	it('writes a sheet of another name into its references, quotes a name that needs it, takes a sheet away, and copies a formula as a fill does', () => {
		expect(renamedFormula('SUM(明细!E2:E5)+明细!A1', '明细', '明细2')).toBe('SUM(明细2!E2:E5)+明细2!A1');
		expect(renamedFormula('SUM(明细!E2:E5)', '明细', '明细 2')).toBe("SUM('明细 2'!E2:E5)");
		expect(renamedFormula("SUM('Old'!A1)", 'Old', 'New')).toBe('SUM(New!A1)');
		expect(renamedFormula("SUM('Old'!A1)", 'Old', "O'Neal")).toBe("SUM('O''Neal'!A1)");
		expect(renamedFormula('SUM(Jan:Dec!A1)', 'Jan', 'Feb')).toBe('SUM(Feb:Dec!A1)');
		// A name that reads as a cell, as a sheet's third row in column JAN, is written in quotes.
		expect(renamedFormula('SUM(Jan!A1)', 'Jan', 'Jan2')).toBe("SUM('Jan2'!A1)");
		expect(renamedFormula('SUM(明细!E2:E5)', '汇总', 'X')).toBe('SUM(明细!E2:E5)');
		expect(renamedFormula('B2+A1', '汇总', 'X')).toBe('B2+A1');
		expect(withoutSheet('SUM(明细!E2:E5)', '明细')).toBe('SUM(#REF!)');
		expect(withoutSheet('SUM(明细!E2:E5)+B2', '汇总')).toBe('SUM(明细!E2:E5)+B2');
		expect(withoutSheet("'My Sheet'!A1", 'My Sheet')).toBe('#REF!');
		expect(copiedFormula('C2*$D$2', 1, 0)).toBe('C3*$D$2');
		expect(copiedFormula('C2*$D$2', 0, -1)).toBe('B2*$D$2');
		expect(copiedFormula('SUM($A$1:B2)', 2, 1)).toBe('SUM($A$1:C4)');
		expect(copiedFormula('明细!E2+SUM(明细!E2:E5)', 1, 0)).toBe('明细!E3+SUM(明细!E3:E6)');
		expect(copiedFormula('"A1"&A$1', 3, 0)).toBe('"A1"&A$1');
		// Mixed references: a fixed column moves its row and a fixed row its column, a fixed cell stays; a sheet's name in quotes is not a reference to move.
		expect(copiedFormula('$D2+E$2', 1, 1)).toBe('$D3+F$2');
		expect(copiedFormula("'My Sheet'!A1+'My Sheet'!$B$2+'My Sheet'!B$2+$C3", 1, 1)).toBe("'My Sheet'!B2+'My Sheet'!$B$2+'My Sheet'!C$2+$C4");
		expect(copiedFormula('"C2*$D$2"&\'Sheet 1\'!A5', 2, 0)).toBe('"C2*$D$2"&\'Sheet 1\'!A7');
	});

	it('refuses a formula whose string constant does not close', () => {
		expect(checkedFormula('IF(A1,"x","y")')).toBe('IF(A1,"x","y")');
		expect(() => checkedFormula('IF(A1,"x')).toThrow('引号');
	});
});
