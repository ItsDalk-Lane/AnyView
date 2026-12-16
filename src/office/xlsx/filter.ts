/**
 * Filtering the rows of a sheet in the file. The engine has no command that
 * filters, and no buttons for it: the rows that do not match are hidden here, in
 * the package, with the range and the conditions written beside them as Excel
 * keeps a filter, and the workbook is opened in the engine again, which shows the
 * rows that are not hidden.
 *
 * A file says of a hidden row only that it is hidden. The rows a filter hid are
 * kept by the document while the workbook is open; of a filter saved with the
 * file they are found again — a hidden row that matches the saved conditions was
 * hidden by hand — so that clearing the filter brings back only the rows the
 * filter hid.
 */
import { AppError } from '../../core/contracts';
import { DocxPackage, childIn, childrenIn, rootOf, type XmlElement, type XmlDocument } from '../docx/package';
import { sheetPartOf } from './sheet-cells';
import { areaOf, areaName, freezeOf, orderAttributes, rowsOf, cellsOf, sheetDoc, worksheetElement, type Area } from './sheets';
import { valuesOf, type SortValue } from './sort';

const M = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

/** A test of what a cell shows, as text. */
export type TextTest = { operator: 'equal' | 'notEqual' | 'contains' | 'notContains' | 'beginsWith' | 'endsWith'; text: string };
/** A test of what a cell holds, as a number; a date is a number to the file. */
export type NumberTest = { operator: 'greaterThan' | 'greaterThanOrEqual' | 'lessThan' | 'lessThanOrEqual'; number: number };
export type Test = TextTest | NumberTest;
/** What a cell must hold for its row to be shown: one of values chosen from the column, any or all of a list of tests, nothing, or something. */
export type Condition = { kind: 'values'; values: string[]; blanks: boolean } | { kind: 'any'; tests: Test[] } | { kind: 'all'; tests: Test[] } | { kind: 'blanks' } | { kind: 'notBlank' };
/** The condition of one column of a filter, the column by its number from 1. */
export type FilterColumn = { column: number; condition: Condition };
/** A filter as the document keeps it: its range, its conditions, and the rows it hid. */
export type FilterState = { area: Area; columns: FilterColumn[]; hidden: number[] };
/** A filter as a file keeps it; `columns` is null when its conditions are not among those read here. */
export type FoundFilter = { area: Area; columns: FilterColumn[] | null };

const BLANK: SortValue = { kind: 'blank' };
const TEXT_OPERATORS = ['equal', 'notEqual', 'contains', 'notContains', 'beginsWith', 'endsWith'];
const NUMBER_OPERATORS = ['greaterThan', 'greaterThanOrEqual', 'lessThan', 'lessThanOrEqual'];
const ROW_ORDER = ['r', 'hidden', 'spans', 's', 'customFormat', 'ht', 'customHeight'];

/** What a cell shows, as the grid shows it. */
const shown = (value: SortValue): string => (value.kind === 'number' ? String(value.number) : value.kind === 'boolean' ? (value.value ? 'TRUE' : 'FALSE') : value.kind === 'text' ? value.text : '');

/** Whether a cell holds the value chosen from what the column holds: a number is the same number, whatever way it was written. */
function holds(value: SortValue, wanted: string): boolean {
	const number = Number(wanted);
	return value.kind === 'number' && wanted.trim() !== '' && Number.isFinite(number) ? number === value.number : shown(value) === wanted;
}

const isNumberTest = (test: Test): test is NumberTest => test.operator === 'greaterThan' || test.operator === 'greaterThanOrEqual' || test.operator === 'lessThan' || test.operator === 'lessThanOrEqual';

function passed(value: SortValue, test: Test): boolean {
	if (isNumberTest(test)) {
		if (value.kind !== 'number') return false;
		if (test.operator === 'greaterThan') return value.number > test.number;
		if (test.operator === 'greaterThanOrEqual') return value.number >= test.number;
		return test.operator === 'lessThan' ? value.number < test.number : value.number <= test.number;
	}
	// Text is matched without regard to letter case, as Excel matches it.
	const text = shown(value).toLowerCase();
	const wanted = test.text.toLowerCase();
	if (test.operator === 'contains') return text.includes(wanted);
	if (test.operator === 'notContains') return !text.includes(wanted);
	if (test.operator === 'beginsWith') return text.startsWith(wanted);
	if (test.operator === 'endsWith') return text.endsWith(wanted);
	return test.operator === 'equal' ? text === wanted : text !== wanted;
}

/** Whether a cell meets a condition. */
export function matches(value: SortValue, condition: Condition): boolean {
	if (condition.kind === 'blanks') return value.kind === 'blank';
	if (condition.kind === 'notBlank') return value.kind !== 'blank';
	if (condition.kind === 'values') return (condition.blanks && value.kind === 'blank') || condition.values.some((one) => holds(value, one));
	if (condition.kind === 'any') return condition.tests.some((one) => passed(value, one));
	return condition.tests.every((one) => passed(value, one));
}

/** The rows a sheet has hidden. */
export function hiddenRowsOf(doc: XmlDocument): number[] {
	return rowsOf(doc).filter((one) => one.element.getAttribute('hidden') === '1').map((one) => one.row);
}

/** Hides a row or shows it again; a row without an element is made where it goes. */
function setHidden(doc: XmlDocument, row: number, hidden: boolean): void {
	let element = rowsOf(doc).find((one) => one.row === row)?.element;
	if (!element) {
		if (!hidden) return;
		element = doc.createElementNS(M, 'row');
		element.setAttribute('r', String(row));
		childIn(rootOf(doc), M, 'sheetData')!.insertBefore(element, rowsOf(doc).find((one) => one.row > row)?.element ?? null);
	}
	if (hidden) element.setAttribute('hidden', '1');
	else element.removeAttribute('hidden');
	orderAttributes(element, ROW_ORDER);
}

/** The test of one `customFilter`, or null when it is not one read here. */
function testOf(one: XmlElement): Test | null {
	const operator = one.getAttribute('operator') ?? 'equal';
	const value = one.getAttribute('val') ?? '';
	if (TEXT_OPERATORS.includes(operator)) return { operator, text: value } as TextTest;
	if (!NUMBER_OPERATORS.includes(operator) || value.trim() === '' || !Number.isFinite(Number(value))) return null;
	return { operator, number: Number(value) } as NumberTest;
}

/** Writes the conditions of a column of a filter. */
function writeColumn(doc: XmlDocument, filter: XmlElement, area: Area, { column, condition }: FilterColumn): void {
	const element = doc.createElementNS(M, 'filterColumn');
	element.setAttribute('colId', String(column - area.first.column));
	const custom = (tests: Test[], all: boolean): XmlElement => {
		const holder = doc.createElementNS(M, 'customFilters');
		if (all) holder.setAttribute('and', '1');
		for (const test of tests) {
			const one = doc.createElementNS(M, 'customFilter');
			one.setAttribute('operator', test.operator);
			one.setAttribute('val', 'text' in test ? test.text : String(test.number));
			holder.appendChild(one);
		}
		return holder;
	};
	if (condition.kind === 'values') {
		const holder = doc.createElementNS(M, 'filters');
		if (condition.blanks) holder.setAttribute('blank', '1');
		for (const value of condition.values) {
			const one = doc.createElementNS(M, 'filter');
			one.setAttribute('val', value);
			holder.appendChild(one);
		}
		element.appendChild(holder);
	} else if (condition.kind === 'blanks') {
		const holder = doc.createElementNS(M, 'filters');
		holder.setAttribute('blank', '1');
		element.appendChild(holder);
	} else if (condition.kind === 'notBlank') element.appendChild(custom([{ operator: 'notEqual', text: '' }], false));
	else element.appendChild(custom(condition.tests, condition.kind === 'all'));
	filter.appendChild(element);
}

/** The conditions of one `filterColumn` of a file, or null when they are not among those read here. */
function columnOf(area: Area, element: XmlElement): FilterColumn | null {
	const column = area.first.column + Number(element.getAttribute('colId') ?? '0');
	const filters = childIn(element, M, 'filters');
	const custom = childIn(element, M, 'customFilters');
	if (filters && !custom) {
		const blanks = filters.getAttribute('blank') === '1';
		const values = childrenIn(filters, M, 'filter').map((one) => one.getAttribute('val') ?? '');
		return { column, condition: { kind: 'values', values, blanks } };
	}
	if (custom && !filters) {
		const tests = childrenIn(custom, M, 'customFilter').map(testOf);
		if (tests.some((one) => one === null)) return null;
		const all = custom.getAttribute('and') === '1';
		const list = tests.filter((one): one is Test => one !== null);
		// A filter that hides what is empty is written as one test, that the cell is not nothing.
		const only = list.length === 1 ? list[0] : null;
		if (only && 'text' in only && only.operator === 'notEqual' && only.text === '') return { column, condition: { kind: 'notBlank' } };
		return { column, condition: { kind: all ? 'all' : 'any', tests: list } };
	}
	return null;
}

/** The filter a sheet keeps, or null when it has none. */
export function readFilter(doc: XmlDocument): FoundFilter | null {
	const filter = childIn(rootOf(doc), M, 'autoFilter');
	if (!filter) return null;
	const area = areaOf(filter.getAttribute('ref') ?? 'A1');
	const columns = childrenIn(filter, M, 'filterColumn').map((one) => columnOf(area, one));
	return { area, columns: columns.some((one) => one === null) ? null : columns.filter((one): one is FilterColumn => one !== null) };
}

/** The rows the filter would hide: those hidden that do not meet its conditions. Of a filter saved with the file, these are the ones it hid; the other hidden rows were hidden by hand. */
export function hiddenByFilter(pkg: DocxPackage, sheet: string, area: Area, columns: FilterColumn[]): number[] {
	const part = sheetPartOf(pkg, sheet);
	if (!part) return [];
	const doc = sheetDoc(pkg, part);
	const hidden = new Set(hiddenRowsOf(doc));
	const values = valuesOf(pkg, sheet, area);
	const out: number[] = [];
	for (let row = area.first.row + 1; row <= area.last.row; row++) {
		const line = values[row - area.first.row] ?? [];
		if (hidden.has(row) && !columns.every(({ column, condition }) => matches(line[column - area.first.column] ?? BLANK, condition))) out.push(row);
	}
	return out;
}

/** Hides the rows of a range that do not meet the conditions, and writes the filter. `hidden` names the rows the filter hid before, when the document knows them; any other hidden row was hidden by hand and stays hidden. The first row of the range, the heading, is never hidden. */
export function applyFilter(pkg: DocxPackage, sheet: string, area: Area, columns: FilterColumn[], hidden: Iterable<number>): FilterState {
	const part = sheetPartOf(pkg, sheet);
	if (!part) throw new AppError('unsupported', `工作簿里没有工作表「${sheet}」`);
	if (freezeOf(sheetDoc(pkg, part)).rows > area.first.row) throw new AppError('unsupported', '筛选区域的第一行在冻结行之内：被筛掉的行会是留在上面的行。请让筛选从冻结行的下面一行开始');
	const doc = sheetDoc(pkg, part);
	const known = new Set(hidden);
	const byHand = new Set(hiddenRowsOf(doc).filter((row) => row > area.first.row && row <= area.last.row && !known.has(row)));
	const values = valuesOf(pkg, sheet, area);
	const hid: number[] = [];
	for (let row = area.first.row + 1; row <= area.last.row; row++) {
		const line = values[row - area.first.row] ?? [];
		const shownRow = columns.every(({ column, condition }) => matches(line[column - area.first.column] ?? BLANK, condition));
		// A row hidden by hand is hidden whoever hid it: it is not the filter's to show again.
		if (!shownRow && !byHand.has(row)) hid.push(row);
		setHidden(doc, row, !shownRow || byHand.has(row));
	}
	const existing = childIn(rootOf(doc), M, 'autoFilter');
	if (columns.length === 0) existing?.parentNode?.removeChild(existing);
	else {
		const filter = worksheetElement(doc, 'autoFilter');
		while (filter.firstChild) filter.removeChild(filter.firstChild);
		filter.setAttribute('ref', areaName(area));
		for (const one of columns) writeColumn(doc, filter, area, one);
	}
	pkg.setXml(part, doc);
	return { area, columns, hidden: hid };
}

/** Takes the filter of a sheet away and shows the rows it hid; rows hidden by hand stay hidden. */
export function clearFilter(pkg: DocxPackage, sheet: string, hidden: Iterable<number>): void {
	const part = sheetPartOf(pkg, sheet);
	if (!part) throw new AppError('unsupported', `工作簿里没有工作表「${sheet}」`);
	const doc = sheetDoc(pkg, part);
	for (const row of hidden) setHidden(doc, row, false);
	const filter = childIn(rootOf(doc), M, 'autoFilter');
	if (filter) filter.parentNode?.removeChild(filter);
	pkg.setXml(part, doc);
}

/** The values a column of a filter's data rows holds, each with how many rows hold it, in the order they first come; empty cells are not among them. */
export function distinctValues(pkg: DocxPackage, sheet: string, area: Area, column: number): Array<{ text: string; count: number }> {
	const counts = new Map<string, number>();
	for (const line of valuesOf(pkg, sheet, area).slice(1)) {
		const value = line[column - area.first.column];
		if (!value || value.kind === 'blank') continue;
		const text = shown(value);
		counts.set(text, (counts.get(text) ?? 0) + 1);
	}
	return [...counts].map(([text, count]) => ({ text, count }));
}

/** The range a filter takes now that rows were added under it: from where it began to the last row of the block of rows that follows. */
export function filterArea(doc: XmlDocument, area: Area): Area {
	const filled = new Map(rowsOf(doc).map((one) => [one.row, cellsOf(one.element).some((cell) => (cell.element.textContent ?? '') !== '')]));
	let last = area.last.row;
	while (filled.get(last + 1)) last++;
	return { ...area, last: { column: area.last.column, row: last } };
}
