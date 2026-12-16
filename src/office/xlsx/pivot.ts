/**
 * Pivot tables, as the plugin's own operations make and change them. The
 * editor knows nothing of a pivot table: it shows the cells a report is
 * written into and keeps the parts of the file as they are; it has no field
 * list, no way to make a report or to refresh one. Those are done here, in
 * the package, as Excel writes them: a cache definition says where the data
 * is and what each field holds, cache records hold the data itself by the
 * values the fields share, and the table's definition says which fields are
 * on rows, on columns, in values and as filters, with the items the report
 * shows. The cells the report shows are written into the sheet as well, so
 * that the editor and any other software show the same figures.
 *
 * A report is in the outline form: each field of rows has a column of its
 * own and each field of columns a row of its own; a value that has others
 * under it gets a total after them, and the report ends with its grand
 * total. Where there is no field of columns the fields of values stand side
 * by side; where there is no field of rows they lie one under the other.
 */
import { AppError } from '../../core/contracts';
import { DocxPackage, childIn, childrenIn, declare, joinPart, relsOf, relativePart, rootOf, unusedNumber, type XmlElement, type XmlDocument } from '../docx/package';
import { clearCells, refToA1, writeCells } from './sheet-cells';
import { areaName, mergesOf, movedArea, overlapping, partOfSheet, sheetDoc, sheetsOf, type Area, type Cell, type Movement } from './sheets';
import { valuesOf, type SortValue } from './sort';
import { sheetLocked } from './structure';

/** What a field of values adds up as: the sum, how many there are, or the average. */
export type PivotAggregate = 'sum' | 'count' | 'average';
/** The four places a field of the data can be put in a report. */
export type PivotPlace = 'filters' | 'columns' | 'rows' | 'values';
/** A field of values: the field of the data it adds up, by its place among the fields, and how. */
export type PivotValueField = { field: number; aggregate: PivotAggregate };
/** Where the fields of the data are put, by their place among the fields of the data, from 0. */
export type PivotLayout = { filters: number[]; columns: number[]; rows: number[]; values: PivotValueField[] };
/** A pivot table as the user sets it: the sheet it is on, its name, its top left cell, the rectangle of the data it is made from — its first row names the fields — and its layout. */
export type PivotModel = { sheet: string; name: string; at: Cell; source: { sheet: string; area: Area }; layout: PivotLayout };
/** The data of a report: the names of its fields and its records, each value typed. */
export type PivotData = { fields: string[]; records: SortValue[][] };
/** A cell of a report as it is written into a sheet: a number or a text, or nothing. */
export type PivotCell = number | string | null;
/** One line of the rows, or of the columns, of a report: the shared items of its values from the outermost field in, and whether it shows data, a total or the grand total. */
export type PivotLine = { indexes: number[]; kind: 'data' | 'total' | 'grand' };
/** What a report shows: its rectangle of cells with the header at its top and at its left, and the lines its rows and its columns are made of. */
export type PivotGrid = { rows: number; columns: number; headerRows: number; headerColumns: number; cells: PivotCell[][]; rowLines: PivotLine[]; colLines: PivotLine[] };
/** A pivot table on a sheet, as the file keeps it. */
export type SheetPivot = {
	/** The sheet it is on. */
	sheet: string;
	/** The part its definition is in; no other table of the workbook has it. */
	id: string;
	name: string;
	/** Its top left cell, from 1. */
	at: Cell;
	/** The rectangle its report covers. */
	rect: Area;
	/** The rectangle of the data and the sheet it is on; null where the file does not say. */
	source: { sheet: string; area: Area } | null;
	/** The names of the fields of the data, as the cache keeps them. */
	fields: string[];
	/** Whether each field holds numbers alone, as its cache says: a field of values is added up then, and counted otherwise. */
	numeric: boolean[];
	/** Where the fields are put; null for a definition not read here. */
	layout: PivotLayout | null;
	/** Why what it shows is not what the cells hold now; null when it is. */
	stale: string | null;
};

const M = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
export const CACHE_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml';
export const RECORDS_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml';
export const TABLE_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml';
export const CACHE_RELATIONSHIP = `${R}/pivotCacheDefinition`;
export const RECORDS_RELATIONSHIP = `${R}/pivotCacheRecords`;
export const TABLE_RELATIONSHIP = `${R}/pivotTable`;
const AGGREGATES: Record<PivotAggregate, string> = { sum: '求和项', count: '计数项', average: '平均值项' };
/** What each way of adding up is called, as a control names it. */
export const AGGREGATE_LABELS: Record<PivotAggregate, string> = { sum: '求和', count: '计数', average: '平均' };
const SUBTOTALS: Record<PivotAggregate, string> = { sum: 'sum', count: 'count', average: 'average' };
/** The look Excel gives a report, as its styles name it. */
const STYLE = 'PivotStyleLight16';
/** What a report calls a blank value. */
const BLANK_LABEL = '(空白)';
/** What a report calls its grand total. */
export const TOTAL_LABEL = '总计';
/** Said of a report whose data changed after it was last written. */
export const PIVOT_STALE = '数据变了，透视表还没有刷新';
/** Said of a definition or a cache that cannot be read here. */
export const UNREADABLE = '这个透视表的定义不是这里读得懂的写法，只能删除它';
const LAST_ROW = 1_048_576;
const LAST_COLUMN = 16_384;

const BLANK: SortValue = { kind: 'blank' };
const collator = new Intl.Collator('zh', { numeric: true });

/** A node of the tree a line of fields makes: a value, its place among the values its field shares, the records that have it and the nodes of the next field under it. */
type Node = { value: SortValue; index: number; records: SortValue[][]; children: Node[] };
/** A line of the report with the records it shows and the values it is named by, from the outermost field in. */
type Held = PivotLine & { records: SortValue[][]; path: SortValue[] };
/** The values a field shares and whether a blank is among what it holds. */
type Shared = { values: SortValue[]; blank: boolean };

const isBlank = (value: SortValue): boolean => value.kind === 'blank';

/** Whether two typed values are one and the same: a number is not the text that is written the same. */
function sameValue(a: SortValue, b: SortValue): boolean {
	if (a.kind !== b.kind) return false;
	if (a.kind === 'number') return a.number === (b as { number: number }).number;
	if (a.kind === 'text') return a.text === (b as { text: string }).text;
	if (a.kind === 'boolean') return a.value === (b as { value: boolean }).value;
	return true;
}

/** How a value is put in order among those of its field: numbers, then text in the order it is read aloud in Chinese, then yes and no, then errors, and the blanks last. */
function compareValues(a: SortValue, b: SortValue): number {
	const rank = (one: SortValue): number => (one.kind === 'number' ? 0 : one.kind === 'text' ? 1 : one.kind === 'boolean' ? 2 : one.kind === 'error' ? 3 : 4);
	if (a.kind !== b.kind || a.kind === 'blank' || b.kind === 'blank') return rank(a) - rank(b);
	if (a.kind === 'number') return a.number - (b as { number: number }).number;
	if (a.kind === 'text') return collator.compare(a.text, (b as { text: string }).text);
	if (a.kind === 'boolean') return Number(a.value) - Number((b as { value: boolean }).value);
	return 0;
}

/** The values a field shares — those met in the records, in the order met, blanks left out — and whether a blank is among what the field holds. */
function sharedOf(records: SortValue[][], field: number): Shared {
	const values: SortValue[] = [];
	let blank = false;
	for (const record of records) {
		const value = record[field] ?? BLANK;
		if (isBlank(value)) blank = true;
		else if (!values.some((one) => sameValue(one, value))) values.push(value);
	}
	return { values, blank };
}

/** What a value is shown as in a report; a number stays a number, to be written as one. */
export function labelOf(value: SortValue): string | number {
	if (value.kind === 'blank') return BLANK_LABEL;
	if (value.kind === 'text') return value.text;
	if (value.kind === 'number') return value.number;
	if (value.kind === 'boolean') return value.value ? 'TRUE' : 'FALSE';
	return '#VALUE!';
}

/** The element of a cache a value is written under: `n`, `s`, `b` or `e`. */
const tagOf = (value: SortValue): string => (value.kind === 'number' ? 'n' : value.kind === 'text' ? 's' : value.kind === 'boolean' ? 'b' : 'e');

/** What a value is written as under its element: the number, the text, 1 or 0, or the name of the error. */
const storedOf = (value: SortValue): string => (value.kind === 'number' ? String(value.number) : value.kind === 'text' ? value.text : value.kind === 'boolean' ? (value.value ? '1' : '0') : '#VALUE!');

/** The tree a line of fields makes of the records: the values of the first field that the records hold, each with the tree of the rest under it. */
function treeOf(records: SortValue[][], fields: number[], shared: Shared[]): Node[] {
	const field = fields[0];
	if (field === undefined) return [];
	const held = shared[field]!;
	const values = held.values.map((value, index) => ({ value, index }));
	// Where the field holds blanks, the last item a report can show is the blank one.
	if (held.blank) values.push({ value: BLANK, index: held.values.length });
	return values
		.map((one): Node => {
			const here = records.filter((record) => sameValue(record[field] ?? BLANK, one.value));
			return { ...one, records: here, children: treeOf(here, fields.slice(1), shared) };
		})
		.filter((one) => one.records.length > 0)
		.sort((a, b) => compareValues(a.value, b.value));
}

/** The lines a tree is shown as, from top to bottom or from left to right: what has others under it shows them first and a total of its own after them. */
function linesOf(nodes: Node[], above: number[], path: SortValue[]): Held[] {
	const out: Held[] = [];
	for (const node of nodes) {
		const indexes = [...above, node.index];
		const along = [...path, node.value];
		if (node.children.length === 0) out.push({ indexes, kind: 'data', records: node.records, path: along });
		else out.push(...linesOf(node.children, indexes, along), { indexes, kind: 'total', records: node.records, path: along });
	}
	return out;
}

/** The name a field of values is shown under, `求和项:金额`; a second one of the same kind and field has a number after it. */
function valueName(data: PivotData, layout: PivotLayout, at: number): string {
	const one = layout.values[at]!;
	const base = `${AGGREGATES[one.aggregate]}:${data.fields[one.field] ?? ''}`;
	const before = layout.values.slice(0, at).filter((other) => other.field === one.field && other.aggregate === one.aggregate).length;
	return before === 0 ? base : `${base}${before + 1}`;
}

/** What one field of values makes of records: the sum of their numbers, how many records there are, or the average of their numbers. Nothing where there is no number to add. */
function amountOf(records: Set<SortValue[]>, field: number, aggregate: PivotAggregate): PivotCell {
	if (aggregate === 'count') return records.size;
	let sum = 0;
	let count = 0;
	for (const record of records) {
		const value = record[field];
		if (value?.kind === 'number') {
			sum += value.number;
			count += 1;
		}
	}
	if (count === 0) return null;
	return aggregate === 'average' ? sum / count : sum;
}

/** The rectangle a report covers from its top left cell. */
export function rectOf(at: Cell, grid: Pick<PivotGrid, 'rows' | 'columns'>): Area {
	return { first: at, last: { column: at.column + grid.columns - 1, row: at.row + grid.rows - 1 } };
}

/** Whether a rectangle covers a cell. */
export const holds = (rect: Area, at: Cell): boolean => at.column >= rect.first.column && at.column <= rect.last.column && at.row >= rect.first.row && at.row <= rect.last.row;

/** What a report shows, from its data and its layout. A report with no field of values shows nothing, and takes one cell. */
export function gridOf(data: PivotData, layout: PivotLayout): PivotGrid {
	const V = layout.values.length;
	if (V === 0) return { rows: 1, columns: 1, headerRows: 0, headerColumns: 0, cells: [[null]], rowLines: [], colLines: [] };
	const kept = recordsKept(data.records, layout);
	const shared = data.fields.map((_, field) => sharedOf(kept, field));
	const rowCount = layout.rows.length;
	const colCount = layout.columns.length;
	const grand: Held = { indexes: [], kind: 'grand', records: kept, path: [] };
	const rowHeld: Held[] = rowCount > 0 ? [...linesOf(treeOf(kept, layout.rows, shared), [], []), grand] : [];
	const colHeld: Held[] = colCount > 0 ? [...linesOf(treeOf(kept, layout.columns, shared), [], []), grand] : [];
	// Each line of columns takes a cell for every field of values; where there is no field of rows the fields of values lie one under the other instead.
	const across = rowCount > 0 ? V : 1;
	const headerRows = (colCount > 0 ? colCount : 1) + (colCount > 0 && rowCount > 0 && V > 1 ? 1 : 0);
	const headerColumns = Math.max(rowCount, 1);
	const dataRows = rowCount > 0 ? rowHeld.length : V;
	const dataColumns = colCount > 0 ? colHeld.length * across : V;
	const rows = headerRows + dataRows;
	const columns = headerColumns + dataColumns;
	const cells: PivotCell[][] = Array.from({ length: rows }, () => Array<PivotCell>(columns).fill(null));
	// The corner names the one field of values, or says 值 where there are more; where there is no field of rows each field of values names its own line at the left.
	if (rowCount > 0) cells[0]![0] = V === 1 ? valueName(data, layout, 0) : '值';
	else layout.values.forEach((_one, v) => (cells[headerRows + v]![0] = valueName(data, layout, v)));
	// What each line is named by: its values, a value and 汇总 for a total, 总计 for the grand total. In the outline form a value is named once, on the first
	// line of those it has under it; a total is named at the depth of its value, and so is the first line of the others.
	const total = (held: Held): string => `${String(labelOf(held.path[held.path.length - 1] ?? BLANK))} 汇总`;
	const nameLines = (held: Held[], at: (line: number, depth: number) => [number, number]): void => {
		let seen: number[] = [];
		held.forEach((one, line) => {
			if (one.kind === 'grand') {
				const [row, column] = at(line, 0);
				cells[row]![column] = TOTAL_LABEL;
				seen = [];
				return;
			}
			if (one.kind === 'total') {
				const [row, column] = at(line, one.indexes.length - 1);
				cells[row]![column] = total(one);
				return;
			}
			one.indexes.forEach((index, depth) => {
				if (seen[depth] === index) return;
				const [row, column] = at(line, depth);
				cells[row]![column] = String(labelOf(one.path[depth] ?? BLANK));
				seen = seen.slice(0, depth);
				seen[depth] = index;
			});
		});
	};
	nameLines(colHeld, (line, depth) => [depth, headerColumns + line * across]);
	colHeld.forEach((held, m) => {
		if (headerRows > colCount) layout.values.forEach((_one, v) => (cells[colCount]![headerColumns + m * across + v] = valueName(data, layout, v)));
	});
	// Without fields of columns the fields of values name the columns of data.
	if (colCount === 0) layout.values.forEach((_one, v) => (cells[0]![headerColumns + v] = valueName(data, layout, v)));
	nameLines(rowHeld, (line, depth) => [headerRows + line, depth]);
	// The figures: of the records a line of rows and a line of columns both hold, under the field of values of that cell.
	const all = new Set(kept);
	const rowSets = rowHeld.map((held) => new Set(held.records));
	const colSets = colHeld.map((held) => new Set(held.records));
	for (let k = 0; k < dataRows; k++) {
		const down = rowCount > 0 ? rowSets[k]! : all;
		for (let m = 0; m < dataColumns; m++) {
			const along = colCount > 0 ? colSets[Math.floor(m / across)]! : all;
			const v = rowCount > 0 ? (colCount > 0 ? m % across : m) : k;
			const both = new Set([...down].filter((record) => along.has(record)));
			cells[headerRows + k]![headerColumns + m] = amountOf(both, layout.values[v]!.field, layout.values[v]!.aggregate);
		}
	}
	const lines = (held: Held[]): PivotLine[] => held.map(({ indexes, kind }) => ({ indexes, kind }));
	return { rows, columns, headerRows, headerColumns, cells, rowLines: lines(rowHeld), colLines: lines(colHeld) };
}

/** The records a report shows: a field among the filters shows all its values, as no choice of them is made here yet. */
function recordsKept(records: SortValue[][], _layout: PivotLayout): SortValue[][] {
	return records;
}

/** The text of a value as it is written in XML. */
const escaped = (text: string): string => text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

/** The data of a rectangle of a sheet, by rows: its first row names the fields, and the rows under it are its records — those empty at the end are not records. */
const dataOf = (pkg: DocxPackage, source: { sheet: string; area: Area }): PivotData => {
	const all = valuesOf(pkg, source.sheet, source.area);
	// The place of the last row that holds anything, the first row of names being 0.
	const last = all.reduce((found, line, at) => (at > 0 && line.some((one) => !isBlank(one)) ? at : found), 0);
	const [titles, ...records] = all.slice(0, last + 1);
	return { fields: (titles ?? []).map((one) => String(labelOf(one))), records };
};

/** The part of a sheet, or the reason there is none. */
function sheetPart(pkg: DocxPackage, sheet: string): string {
	const part = partOfSheet(pkg, sheet);
	if (!part) throw new AppError('unsupported', `工作簿里没有工作表「${sheet}」`);
	return part;
}

/** A rectangle as `A1:E5` is written, from 1; a cell where it says less. */
function areaOfText(text: string): Area {
	const [begin, end] = text.split(':');
	const first = refToA1(begin || 'A1');
	return { first, last: end ? refToA1(end) : first };
}

/** Why a rectangle cannot be the data of a report, or null when it can: the sheet must be there and open to change, the rectangle must have a row of names and a row of data under it, and the names must be texts unlike each other. */
export function sourceProblem(pkg: DocxPackage, source: { sheet: string; area: Area }): string | null {
	let part: string;
	try {
		part = sheetPart(pkg, source.sheet);
	} catch (error) {
		return error instanceof Error ? error.message : String(error);
	}
	const doc = sheetDoc(pkg, part);
	if (sheetLocked(doc)) return `工作表「${source.sheet}」受保护，它的数据不能作透视表`;
	const { area } = source;
	if (area.first.row < 1 || area.first.column < 1 || area.last.row > LAST_ROW || area.last.column > LAST_COLUMN || area.last.row < area.first.row || area.last.column < area.first.column) return '数据区域无效';
	if (area.last.row === area.first.row) return `数据区域 ${areaName(area)} 只有表头，下面没有数据`;
	const names: string[] = [];
	for (const one of valuesOf(pkg, source.sheet, { first: area.first, last: { column: area.last.column, row: area.first.row } })[0] ?? []) {
		if (one.kind === 'blank') return '表头有空格：每一列都要有名字';
		if (one.kind !== 'text') return '表头必须是文字';
		if (names.includes(one.text)) return `表头有重名：「${one.text}」`;
		names.push(one.text);
	}
	if (dataOf(pkg, source).records.length === 0) return `数据区域 ${areaName(area)} 只有表头，下面没有数据`;
	return null;
}

/** The data of a report from the file; refused with the reason where the rectangle cannot be its data. */
export function readSource(pkg: DocxPackage, source: { sheet: string; area: Area }): PivotData {
	const problem = sourceProblem(pkg, source);
	if (problem) throw new AppError('unsupported', problem);
	return dataOf(pkg, source);
}

/** The element of a document that is an element; the rest is whitespace between them. */
const elements = (node: XmlElement): XmlElement[] => Array.from(node.childNodes).filter((one): one is XmlElement => one.nodeType === 1);

/** The value an item of a cache holds, by the element it is written under. */
function itemOf(element: XmlElement): SortValue {
	switch (element.localName) {
		case 'n':
			return { kind: 'number', number: Number(element.getAttribute('v') ?? '0') };
		case 's':
			return { kind: 'text', text: element.getAttribute('v') ?? '' };
		case 'b':
			return { kind: 'boolean', value: element.getAttribute('v') === '1' };
		case 'e':
			return { kind: 'error' };
		default:
			return BLANK;
	}
}

/** The cache records of a part as the file keeps them, each value typed, read with the shared items of the cache definition. */
export function cacheRecords(pkg: DocxPackage, recordsPart: string, cachePart: string): SortValue[][] {
	const doc = pkg.xml(recordsPart);
	const cache = pkg.xml(cachePart);
	if (!doc) return [];
	const shared = cache ? childrenIn(childIn(rootOf(cache), M, 'cacheFields'), M, 'cacheField').map((one) => elements(childIn(one, M, 'sharedItems') ?? one).map(itemOf)) : [];
	const valueOf = (element: XmlElement, field: number): SortValue => {
		if (element.localName === 'x') return shared[field]?.[Number(element.getAttribute('v') ?? '0')] ?? BLANK;
		if (element.localName === 'm') return BLANK;
		return itemOf(element);
	};
	return childrenIn(rootOf(doc), M, 'r').map((one) => elements(one).map((element, field) => valueOf(element, field)));
}

/** The part a relationship of a kind leads to from a part; null where none does. */
function relatedOf(pkg: DocxPackage, part: string, type: string): string | null {
	const rel = pkg.relationshipsOfType(part, type)[0];
	return rel ? joinPart(part, rel.target) : null;
}

/** The part of the cache definition a pivot table's definition leads to. */
const cacheOf = (pkg: DocxPackage, part: string): string | null => relatedOf(pkg, part, CACHE_RELATIONSHIP);
/** The part of the cache records a cache definition leads to. */
const recordsOf = (pkg: DocxPackage, cachePart: string): string | null => relatedOf(pkg, cachePart, RECORDS_RELATIONSHIP);

/** One pivot table as the file keeps it, by the sheet it is on and the part of its definition; null where the part is not there. */
function readPivot(pkg: DocxPackage, sheet: string, part: string): SheetPivot | null {
	const doc = pkg.xml(part);
	if (!doc) return null;
	const root = rootOf(doc);
	const rect = areaOfText(childIn(root, M, 'location')?.getAttribute('ref') ?? 'A1');
	const base: SheetPivot = { sheet, id: part, name: root.getAttribute('name') ?? '', at: rect.first, rect, source: null, fields: [], numeric: [], layout: null, stale: null };
	const cachePart = cacheOf(pkg, part);
	const cache = cachePart ? pkg.xml(cachePart) : null;
	if (!cache) return { ...base, stale: '这个透视表的缓存定义不在文件里，只能删除它' };
	const fieldsOfCache = childrenIn(childIn(rootOf(cache), M, 'cacheFields'), M, 'cacheField');
	const names = fieldsOfCache.map((one) => one.getAttribute('name') ?? '');
	// What a cache says of a field's shared items: numbers alone where it has strings not at all and numbers.
	const numeric = fieldsOfCache.map((one) => {
		const items = childIn(one, M, 'sharedItems');
		return items?.getAttribute('containsString') === '0' && items.getAttribute('containsNumber') === '1';
	});
	const on = (axis: string): number[] =>
		childrenIn(childIn(root, M, 'pivotFields'), M, 'pivotField')
			.map((one, index) => (one.getAttribute('axis') === axis ? index : -1))
			.filter((one) => one >= 0);
	const values = childrenIn(childIn(root, M, 'dataFields'), M, 'dataField').map((one) => {
		const subtotal = one.getAttribute('subtotal') ?? 'sum';
		return { field: Number(one.getAttribute('fld') ?? '0'), aggregate: (['sum', 'count', 'average'].includes(subtotal) ? subtotal : 'sum') as PivotAggregate };
	});
	const origin = childIn(childIn(rootOf(cache), M, 'cacheSource'), M, 'worksheetSource');
	// What is read here is the outline form with plain fields; a table with fields of values among its rows, or calculated fields, is left as it is.
	const plain = childIn(root, M, 'pivotFields') !== null && [...on('axisRow'), ...on('axisCol'), ...on('axisPage')].every((field) => field < names.length) && values.every((one) => one.field < names.length);
	return {
		...base,
		fields: names,
		numeric,
		source: origin ? { sheet: origin.getAttribute('sheet') ?? '', area: areaOfText(origin.getAttribute('ref') ?? 'A1') } : null,
		layout: plain ? { filters: on('axisPage'), columns: on('axisCol'), rows: on('axisRow'), values } : null,
		stale: plain ? null : UNREADABLE,
	};
}

/** The pivot tables of a sheet, as the file keeps them, in the order its part names them. */
export function pivotsOn(pkg: DocxPackage, sheet: string): SheetPivot[] {
	const part = partOfSheet(pkg, sheet);
	if (!part) return [];
	return pkg.relationshipsOfType(part, TABLE_RELATIONSHIP).map(({ target }) => readPivot(pkg, sheet, joinPart(part, target))).filter((one): one is SheetPivot => one !== null);
}

/** One pivot table of a sheet by the part of its definition; null where there is none. */
export const pivotById = (pkg: DocxPackage, sheet: string, id: string): SheetPivot | null => pivotsOn(pkg, sheet).find((one) => one.id === id) ?? null;

/** The pivot table of a sheet whose report covers a cell; null where none does. */
export const pivotAt = (pkg: DocxPackage, sheet: string, at: Cell): SheetPivot | null => pivotsOn(pkg, sheet).find((one) => holds(one.rect, at)) ?? null;

/** The pivot tables of a whole workbook, each on its sheet. */
export const allPivots = (pkg: DocxPackage): SheetPivot[] => sheetsOf(pkg).flatMap((one) => pivotsOn(pkg, one.name));

/** Why what a pivot table shows is not what its data holds now; null where it is. The data is compared with what the cache saved, value by value. */
export function staleOf(pkg: DocxPackage, pivot: SheetPivot): string | null {
	if (pivot.stale || !pivot.source) return pivot.stale;
	const problem = sourceProblem(pkg, pivot.source);
	if (problem) return `透视表的数据读不到了：${problem}`;
	const cachePart = cacheOf(pkg, pivot.id);
	const recordsPart = cachePart ? recordsOf(pkg, cachePart) : null;
	if (!cachePart || !recordsPart || pkg.has(recordsPart) === false) return '这个透视表没有保存它的数据，需要刷新';
	const was = cacheRecords(pkg, recordsPart, cachePart);
	const now = dataOf(pkg, pivot.source).records;
	if (was.length !== now.length) return PIVOT_STALE;
	for (let r = 0; r < now.length; r++) {
		const before = was[r] ?? [];
		const after = now[r] ?? [];
		if (before.length !== after.length) return PIVOT_STALE;
		for (let c = 0; c < after.length; c++) {
			// An error is an error, whatever its name is written as.
			if (before[c]?.kind === 'error' && after[c]?.kind === 'error') continue;
			if (!sameValue(before[c] ?? BLANK, after[c] ?? BLANK)) return PIVOT_STALE;
		}
	}
	return null;
}

/** Whether a rectangle of a sheet holds anything. */
function heldElsewhere(pkg: DocxPackage, sheet: string, rect: Area): boolean {
	return valuesOf(pkg, sheet, rect).some((line) => line.some((one) => !isBlank(one)));
}

/** A rectangle cut into the pieces of it that lie outside another: above, below, at the left and at the right of that one. */
function around(rect: Area, inner: Area): Area[] {
	const out: Area[] = [];
	if (rect.first.row < inner.first.row) out.push({ first: rect.first, last: { column: rect.last.column, row: inner.first.row - 1 } });
	if (rect.last.row > inner.last.row) out.push({ first: { column: rect.first.column, row: inner.last.row + 1 }, last: rect.last });
	const band = { first: { column: rect.first.column, row: Math.max(rect.first.row, inner.first.row) }, last: { column: rect.last.column, row: Math.min(rect.last.row, inner.last.row) } };
	if (band.first.row <= band.last.row) {
		if (band.first.column < inner.first.column) out.push({ first: band.first, last: { column: inner.first.column - 1, row: band.last.row } });
		if (band.last.column > inner.last.column) out.push({ first: { column: inner.last.column + 1, row: band.first.row }, last: band.last });
	}
	return out;
}

/**
 * The sheet a pivot table stands on, when it may be changed; else why it may not. Asked before anything is written — before the cache, which
 * is written before the report: a sheet that is protected is not written to through its pivot tables either, and the protection is never
 * taken off to make it so.
 */
function sheetOpenToPivots(pkg: DocxPackage, sheet: string): void {
	if (sheetLocked(sheetDoc(pkg, sheetPart(pkg, sheet)))) throw new AppError('permission', `工作表「${sheet}」受保护，不能改动它上面的透视表；请先撤销工作表保护`);
}

/**
 * Why a report cannot cover a rectangle of a sheet, or null where it can: the rectangle must be on the sheet, which must be open to change; it must lie in no
 * merged cell and in no other report; and it must hold nothing but what the report being written shows now, which is told by its id.
 */
function placeProblem(pkg: DocxPackage, sheet: string, rect: Area, ownId: string | null): string | null {
	if (rect.first.row < 1 || rect.first.column < 1 || rect.last.row > LAST_ROW || rect.last.column > LAST_COLUMN) return '透视表放不下：超出了工作表';
	const doc = sheetDoc(pkg, sheetPart(pkg, sheet));
	if (sheetLocked(doc)) return `工作表「${sheet}」受保护，不能在上面放透视表`;
	if (mergesOf(doc).some((one) => overlapping(one, rect))) return `透视表要放在 ${areaName(rect)}，那里有合并单元格`;
	const tables = pivotsOn(pkg, sheet);
	const own = ownId ? (tables.find((one) => one.id === ownId) ?? null) : null;
	if (tables.some((one) => one.id !== ownId && overlapping(one.rect, rect))) return `透视表要放在 ${areaName(rect)}，与另一个透视表重叠`;
	const pieces = own && overlapping(own.rect, rect) ? around(rect, own.rect) : [rect];
	if (pieces.some((one) => heldElsewhere(pkg, sheet, one))) return `透视表要放在 ${areaName(rect)}，那里已经有内容`;
	return null;
}

/** A name no pivot table of the workbook has: 透视表1, 透视表2, and so on. */
function spareName(pkg: DocxPackage): string {
	const taken = new Set(allPivots(pkg).map((one) => one.name));
	let number = 1;
	while (taken.has(`透视表${number}`)) number += 1;
	return `透视表${number}`;
}

/** A cache field as the file writes it: what its shared items hold is said of them, and the items themselves where they are not numbers alone. */
function cacheField(name: string, held: Shared): string {
	const blank = held.blank ? ' containsBlank="1"' : '';
	const start = `<cacheField name="${escaped(name)}" numFmtId="0"><sharedItems`;
	if (held.values.length === 0) return `${start} containsSemiMixedTypes="0" containsString="0" containsNumber="0"${blank}/></cacheField>`;
	const numbers = held.values.filter((one): one is { kind: 'number'; number: number } => one.kind === 'number');
	const texts = held.values.filter((one) => one.kind === 'text').length;
	const items = held.values.map((one) => `<${tagOf(one)} v="${escaped(storedOf(one))}"/>`).join('');
	// A field of numbers alone shares none of them: each record writes its number.
	if (numbers.length === held.values.length) {
		const range = numbers.length > 0 ? ` minValue="${Math.min(...numbers.map((one) => one.number))}" maxValue="${Math.max(...numbers.map((one) => one.number))}"` : '';
		const whole = numbers.length > 0 && numbers.every((one) => Number.isInteger(one.number)) ? ' containsInteger="1"' : '';
		return `${start} containsSemiMixedTypes="0" containsString="0" containsNumber="1"${blank}${whole}${range}/></cacheField>`;
	}
	// A field of texts alone says only how many it shares; the rest is what a cache holds by default.
	if (texts === held.values.length) return `${start}${blank} count="${held.values.length}">${items}</sharedItems></cacheField>`;
	return `${start} containsString="${texts > 0 ? '1' : '0'}" containsNumber="${numbers.length > 0 ? '1' : '0'}"${blank} count="${held.values.length}">${items}</sharedItems></cacheField>`;
}

/** One value of a record: nothing, its number where the field shares none, or else its place among the shared items. */
function recordCell(value: SortValue, held: Shared): string {
	if (isBlank(value)) return '<m/>';
	if (held.values.length > 0 && held.values.every((one) => one.kind === 'number')) return `<n v="${(value as { number: number }).number}"/>`;
	return `<x v="${held.values.findIndex((one) => sameValue(one, value))}"/>`;
}

/**
 * Writes the cache of a report: its definition, with where the data is, the fields and what they share, and the records. A cache that is written again keeps
 * the part it has and the relationship to its records.
 */
function writeCache(pkg: DocxPackage, cachePart: string, recordsPart: string, data: PivotData, source: { sheet: string; area: Area }): void {
	const shared = data.fields.map((_, field) => sharedOf(data.records, field));
	const fields = data.fields.map((name, field) => cacheField(name, shared[field]!)).join('');
	const records = data.records.map((one) => `<r>${one.map((value, field) => recordCell(value ?? BLANK, shared[field]!)).join('')}</r>`).join('');
	pkg.setText(cachePart, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<pivotCacheDefinition xmlns="${M}" xmlns:r="${R}" r:id="rid" refreshOnLoad="1" refreshedBy="AnyView" createdVersion="6" refreshedVersion="6" minRefreshableVersion="3" recordCount="${data.records.length}"><cacheSource type="worksheet"><worksheetSource ref="${areaName(source.area)}" sheet="${escaped(source.sheet)}"/></cacheSource><cacheFields count="${data.fields.length}">${fields}</cacheFields></pivotCacheDefinition>`);
	pkg.setText(recordsPart, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<pivotCacheRecords xmlns="${M}" xmlns:r="${R}" count="${data.records.length}">${records}</pivotCacheRecords>`);
	const known = pkg.relationshipsOfType(cachePart, RECORDS_RELATIONSHIP);
	const id = known[0]?.id ?? pkg.addRelationship(cachePart, RECORDS_RELATIONSHIP, relativePart(cachePart, recordsPart));
	const definition = pkg.xml(cachePart);
	if (definition) {
		rootOf(definition).setAttributeNS(R, 'r:id', id);
		pkg.setXml(cachePart, definition);
	}
	pkg.declareContentType({ partName: cachePart, contentType: CACHE_TYPE });
	pkg.declareContentType({ partName: recordsPart, contentType: RECORDS_TYPE });
}

const WORKBOOK = 'xl/workbook.xml';
const AXES: Record<'rows' | 'columns' | 'filters', string> = { rows: 'axisRow', columns: 'axisCol', filters: 'axisPage' };

/** The workbook's part as a tree. */
function workbookDoc(pkg: DocxPackage): XmlDocument {
	const doc = pkg.xml(WORKBOOK);
	if (!doc) throw new AppError('format-mismatch', '包缺少工作簿部件');
	return doc;
}

/** The id the workbook registers a cache under: the one it has, or the next that is free, registered then with its relationship. */
function cacheIdOf(pkg: DocxPackage, cachePart: string): number {
	const doc = workbookDoc(pkg);
	const root = rootOf(doc);
	const known = pkg.relationshipsOfType(WORKBOOK, CACHE_RELATIONSHIP).find((one) => joinPart(WORKBOOK, one.target) === cachePart);
	let holder = childIn(root, M, 'pivotCaches');
	const entries = holder ? childrenIn(holder, M, 'pivotCache') : [];
	if (known) {
		const entry = entries.find((one) => one.getAttribute('r:id') === known.id);
		if (entry) return Number(entry.getAttribute('cacheId') ?? '0');
	}
	const id = known?.id ?? pkg.addRelationship(WORKBOOK, CACHE_RELATIONSHIP, relativePart(WORKBOOK, cachePart));
	if (!holder) {
		holder = doc.createElementNS(M, 'pivotCaches');
		// After the calculation properties and before what follows them, as the schema has it.
		const after = ['smartTagPr', 'smartTagTypes', 'webPublishing', 'fileRecoveryPr', 'webPublishObjects', 'extLst'].map((one) => childIn(root, M, one)).find((one) => one !== null) ?? null;
		root.insertBefore(holder, after);
	}
	const entry = doc.createElementNS(M, 'pivotCache');
	entry.setAttribute('cacheId', String(unusedNumber(new Set(entries.map((one) => Number(one.getAttribute('cacheId') ?? '0'))))));
	declare(doc, 'r', R);
	entry.setAttributeNS(R, 'r:id', id);
	holder.appendChild(entry);
	holder.setAttribute('count', String(entries.length + 1));
	pkg.setXml(WORKBOOK, doc);
	return Number(entry.getAttribute('cacheId'));
}

/** Forgets a cache of the workbook once no table's definition leads to it: its registration, its records and the parts themselves. */
function forgetCache(pkg: DocxPackage, cachePart: string): void {
	if (allPivots(pkg).some((one) => cacheOf(pkg, one.id) === cachePart)) return;
	const doc = workbookDoc(pkg);
	const root = rootOf(doc);
	const holder = childIn(root, M, 'pivotCaches');
	for (const rel of pkg.relationshipsOfType(WORKBOOK, CACHE_RELATIONSHIP).filter((one) => joinPart(WORKBOOK, one.target) === cachePart)) {
		for (const entry of holder ? childrenIn(holder, M, 'pivotCache') : []) if (entry.getAttribute('r:id') === rel.id) entry.parentNode?.removeChild(entry);
		pkg.removeRelationship(WORKBOOK, rel.id);
	}
	const left = holder ? childrenIn(holder, M, 'pivotCache').length : 0;
	if (holder && left === 0) holder.parentNode?.removeChild(holder);
	else if (holder) holder.setAttribute('count', String(left));
	pkg.setXml(WORKBOOK, doc);
	const recordsPart = recordsOf(pkg, cachePart);
	if (recordsPart) {
		pkg.remove(recordsPart);
		pkg.undeclareContentType(recordsPart);
	}
	pkg.remove(relsOf(cachePart));
	pkg.remove(cachePart);
	pkg.undeclareContentType(cachePart);
}

/** The indexes of the shared items a field shows in a layout: those its tree has, with the blank one where it has it. */
function shownIndexes(place: 'rows' | 'columns', layout: PivotLayout, field: number, data: PivotData): { used: Set<number>; blank: boolean } {
	const grid = gridOf(data, layout);
	const lines = place === 'rows' ? grid.rowLines : grid.colLines;
	const depth = layout[place].indexOf(field);
	const used = new Set<number>();
	for (const line of lines) if (line.kind !== 'grand' && line.indexes.length > depth) used.add(line.indexes[depth]!);
	return { used, blank: sharedOf(data.records, field).blank };
}

/** The definition of a pivot table as the file writes it. */
function definitionText(pivot: { name: string; at: Cell }, layout: PivotLayout, grid: PivotGrid, data: PivotData, cacheId: number): string {
	const shared = data.fields.map((_, field) => sharedOf(data.records, field));
	const V = layout.values.length;
	const rowCount = layout.rows.length;
	const colCount = layout.columns.length;
	const fields = data.fields
		.map((name, field): string => {
			const place = layout.rows.includes(field) ? 'rows' : layout.columns.includes(field) ? 'columns' : layout.filters.includes(field) ? 'filters' : layout.values.some((one) => one.field === field) ? 'values' : '';
			if (place === 'values') return '<pivotField dataField="1" showAll="0"/>';
			if (place === '') return '<pivotField showAll="0"/>';
			const held = shared[field]!;
			const shown = place === 'filters' ? null : shownIndexes(place, layout, field, data);
			const items = held.values.map((_one, index) => `<item x="${index}"${shown && !shown.used.has(index) ? ' h="1"' : ''}/>`).join('');
			const count = held.values.length + (held.blank ? 1 : 0) + 1;
			return `<pivotField axis="${AXES[place]}" showAll="0"><items count="${count}">${items}${held.blank ? '<item t="blank"/>' : ''}<item t="default"/></items></pivotField>`;
		})
		.join('');
	// A line of items: its shared items in order, and the kind of line it is.
	const line = (one: PivotLine, tail: number[] = []): string => `<i${one.kind === 'data' ? '' : ` t="${one.kind === 'grand' ? 'grand' : 'default'}"`}>${[...one.indexes, ...tail].map((x) => `<x v="${x}"/>`).join('') || '<x/>'}</i>`;
	// Where there are several fields of values and fields of columns, every line of columns stands once for each of them.
	const withValues = colCount > 0 && rowCount > 0 && V > 1;
	const colItems = grid.colLines.map((one) => (withValues ? layout.values.map((_field, v) => line(one, [v])).join('') : line(one))).join('');
	const valueColumns = colCount === 0 && V > 0;
	const rowFields = rowCount > 0 ? `<rowFields count="${rowCount}">${layout.rows.map((x) => `<field x="${x}"/>`).join('')}</rowFields>` : '';
	const rowItems = rowCount > 0 ? `<rowItems count="${grid.rowLines.length}">${grid.rowLines.map((one) => line(one)).join('')}</rowItems>` : '';
	const colFieldList = [...layout.columns, ...(withValues ? [-2] : [])];
	const colFields = colFieldList.length > 0 ? `<colFields count="${colFieldList.length}">${colFieldList.map((x) => `<field x="${x}"/>`).join('')}</colFields>` : '';
	const allColItems = valueColumns ? layout.values.map((_one, v) => `<i><x v="${v}"/></i>`).join('') : colItems;
	const colItemsText = allColItems !== '' ? `<colItems count="${valueColumns ? V : withValues ? grid.colLines.length * V : grid.colLines.length}">${allColItems}</colItems>` : '';
	const pageFields = layout.filters.length > 0 ? `<pageFields count="${layout.filters.length}">${layout.filters.map((x) => `<pageField fld="${x}" hier="-1"/>`).join('')}</pageFields>` : '';
	const dataFields = V > 0 ? `<dataFields count="${V}">${layout.values.map((one, at) => `<dataField name="${escaped(valueName(data, layout, at))}" fld="${one.field}" subtotal="${SUBTOTALS[one.aggregate]}" baseField="0" baseItem="0"/>`).join('')}</dataFields>` : '';
const rect = areaName(rectOf(pivot.at, grid));
	return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<pivotTableDefinition xmlns="${M}" name="${escaped(pivot.name)}" cacheId="${cacheId}" dataCaption="值" updatedVersion="6" minRefreshableVersion="3" createdVersion="6" indent="0" compact="0" compactData="0" outline="1" outlineData="1" gridDropZones="1" multipleFieldFilters="0"><location ref="${rect}" firstHeaderRow="1" firstDataRow="${grid.headerRows || 1}" firstDataCol="${grid.headerColumns || 1}"/><pivotFields count="${data.fields.length}">${fields}</pivotFields>${rowFields}${rowItems}${colFields}${colItemsText}${pageFields}${dataFields}<pivotTableStyleInfo name="${STYLE}" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/></pivotTableDefinition>`;
}

/** Writes into a sheet's part what pivot tables it has: one part for each, by the relationships of the sheet; none where it has none. */
function linkTables(pkg: DocxPackage, sheet: string): void {
	const part = sheetPart(pkg, sheet);
	const doc = sheetDoc(pkg, part);
	const root = rootOf(doc);
	const ids = pkg.relationshipsOfType(part, TABLE_RELATIONSHIP).map((one) => one.id);
	let holder = childIn(root, M, 'pivotTableParts');
	if (ids.length === 0) {
		holder?.parentNode?.removeChild(holder);
		pkg.setXml(part, doc);
		return;
	}
	if (!holder) {
		holder = doc.createElementNS(M, 'pivotTableParts');
		// Before what the schema has after it; at the end where there is none.
		const after = ['webPublishItems', 'tableParts', 'extLst'].map((one) => childIn(root, M, one)).find((one) => one !== null) ?? null;
		root.insertBefore(holder, after);
	}
	for (const one of [...holder.childNodes]) holder.removeChild(one);
	holder.setAttribute('count', String(ids.length));
	declare(doc, 'r', R);
	for (const id of ids) {
		const one = doc.createElementNS(M, 'pivotTablePart');
		one.setAttributeNS(R, 'r:id', id);
		holder.appendChild(one);
	}
	pkg.setXml(part, doc);
}

/** The place of a field in a layout, by its name, among the names a data had before; fields the data no longer has are left out of it. */
function relocated(layout: PivotLayout, before: string[], after: string[]): { layout: PivotLayout; lost: string[] } {
	const index = (was: number): number => after.indexOf(before[was] ?? '');
	const lost: string[] = [];
	const keep = (list: number[]): number[] =>
		list.filter((was) => {
			const found = index(was) >= 0;
			if (!found && !lost.includes(before[was] ?? '')) lost.push(before[was] ?? '');
			return found;
		});
	const rows = keep(layout.rows);
	const columns = keep(layout.columns);
	const filters = keep(layout.filters);
	const values: PivotValueField[] = [];
	for (const one of layout.values) {
		const field = index(one.field);
		if (field < 0 || rows.includes(field) || columns.includes(field) || filters.includes(field)) {
			const name = before[one.field] ?? '';
			if (field < 0 && !lost.includes(name)) lost.push(name);
			continue;
		}
		if (!values.some((other) => other.field === field && other.aggregate === one.aggregate)) values.push({ field, aggregate: one.aggregate });
	}
	return { layout: { rows, columns, filters, values }, lost };
}

/**
 * Writes what a pivot table shows: its definition for the layout, its cache where the data is given anew, and the cells of its report — what it showed
 * before is cleared, and the rectangle it covers now must hold nothing else. Refused with the reason where it cannot.
 */
function writeReport(pkg: DocxPackage, pivot: SheetPivot, layout: PivotLayout, data: PivotData, source: { sheet: string; area: Area } | null, cachePart: string, cacheId: number): SheetPivot {
	// What a layout asks of the fields: each in one place alone, and each one the data has.
	const places = [...layout.rows, ...layout.columns, ...layout.filters, ...layout.values.map((one) => one.field)];
	if (new Set(places).size !== places.length || places.some((one) => one < 0 || one >= data.fields.length)) throw new AppError('unsupported', '透视表的字段放得不对：每个字段只能放在一个位置');
	const grid = gridOf(data, layout);
	const rect = rectOf(pivot.at, grid);
	const blocked = placeProblem(pkg, pivot.sheet, rect, pivot.id);
	if (blocked) throw new AppError('unsupported', blocked);
	if (pkg.has(pivot.id)) {
		const size = { columns: pivot.rect.last.column - pivot.rect.first.column + 1, rows: pivot.rect.last.row - pivot.rect.first.row + 1 };
		clearCells(pkg, pivot.sheet, { column: pivot.rect.first.column, row: pivot.rect.first.row }, size);
	}
	writeCells(pkg, pivot.sheet, { column: rect.first.column, row: rect.first.row }, grid.cells);
	pkg.setText(pivot.id, definitionText(pivot, layout, grid, data, cacheId));
	if (!pkg.relationshipsOfType(pivot.id, CACHE_RELATIONSHIP).some((one) => joinPart(pivot.id, one.target) === cachePart)) pkg.addRelationship(pivot.id, CACHE_RELATIONSHIP, relativePart(pivot.id, cachePart));
	pkg.declareContentType({ partName: pivot.id, contentType: TABLE_TYPE });
	const part = sheetPart(pkg, pivot.sheet);
	if (!pkg.relationshipsOfType(part, TABLE_RELATIONSHIP).some((one) => joinPart(part, one.target) === pivot.id)) pkg.addRelationship(part, TABLE_RELATIONSHIP, relativePart(part, pivot.id));
	linkTables(pkg, pivot.sheet);
	return { ...pivot, rect, layout: { rows: [...layout.rows], columns: [...layout.columns], filters: [...layout.filters], values: layout.values.map((one) => ({ ...one })) }, source, fields: data.fields, numeric: numericOf(data), stale: null };
}

/** Puts a pivot table on a sheet at a cell: a cache of the data of a rectangle, with nothing laid out until the user puts fields in places. The name is one no table has where none is given. */
export function insertPivot(pkg: DocxPackage, model: PivotModel): SheetPivot {
	const empty = { rows: 1, columns: 1 };
	const problem = sourceProblem(pkg, model.source) ?? placeProblem(pkg, model.sheet, rectOf(model.at, empty), null);
	if (problem) throw new AppError('unsupported', problem);
	const data = dataOf(pkg, model.source);
	const cachePart = pkg.unusedName('xl/pivotCache', 'pivotCacheDefinition', 'xml');
	const recordsPart = pkg.unusedName('xl/pivotCache', 'pivotCacheRecords', 'xml');
	const tablePart = pkg.unusedName('xl/pivotTables', 'pivotTable', 'xml');
	const cacheId = cacheIdOf(pkg, cachePart);
	writeCache(pkg, cachePart, recordsPart, data, model.source);
	const pivot: SheetPivot = { sheet: model.sheet, id: tablePart, name: model.name || spareName(pkg), at: model.at, rect: rectOf(model.at, empty), source: model.source, fields: data.fields, numeric: numericOf(data), layout: model.layout, stale: null };
	return writeReport(pkg, pivot, model.layout, data, model.source, cachePart, cacheId);
}

/** Whether each field of a data holds numbers alone. */
const numericOf = (data: PivotData): boolean[] => data.fields.map((_, field) => {
	const values = sharedOf(data.records, field).values;
	return values.length > 0 && values.every((one) => one.kind === 'number');
});

/** Writes a pivot table anew as set: its layout, where it stands and its name, and its data where that is another rectangle — the cache is written again, on its own where other tables share it, and the fields of the layout are found again by name. */
export function writePivot(pkg: DocxPackage, pivot: SheetPivot, model: PivotModel): { pivot: SheetPivot; note: string | null } {
	const problem = sourceProblem(pkg, model.source) ?? (pivot.stale ? pivot.stale : null);
	if (problem) throw new AppError('unsupported', problem);
	sheetOpenToPivots(pkg, pivot.sheet);
	const data = dataOf(pkg, model.source);
	const same = pivot.source !== null && pivot.source.sheet === model.source.sheet && areaName(pivot.source.area) === areaName(model.source.area);
	let cachePart = cacheOf(pkg, pivot.id);
	if (!cachePart) throw new AppError('unsupported', '这个透视表的缓存定义不在文件里，只能删除它');
	if (!same) {
		// A cache other tables go on with is theirs: this table gets one of its own.
		if (allPivots(pkg).some((one) => one.id !== pivot.id && cacheOf(pkg, one.id) === cachePart)) cachePart = pkg.unusedName('xl/pivotCache', 'pivotCacheDefinition', 'xml');
		writeCache(pkg, cachePart, recordsOf(pkg, cachePart) ?? pkg.unusedName('xl/pivotCache', 'pivotCacheRecords', 'xml'), data, model.source);
	}
	const cacheId = cacheIdOf(pkg, cachePart);
	const { layout, lost } = same ? { layout: model.layout, lost: [] as string[] } : relocated(model.layout, pivot.fields, data.fields);
	const written = writeReport(pkg, { ...pivot, name: model.name || pivot.name, at: model.at }, layout, data, model.source, cachePart, cacheId);
	return { pivot: written, note: lost.length > 0 ? `数据里没有这些字段了，已从透视表里去掉：${lost.join('、')}` : null };
}

/** Reads the data of a pivot table again and writes its report anew: the cache, and the report under the layout it had, its fields found again by name. What is said is what fields the data no longer has. */
export function refreshPivot(pkg: DocxPackage, pivot: SheetPivot): { pivot: SheetPivot; note: string | null } {
	if (!pivot.source || !pivot.layout) throw new AppError('unsupported', pivot.stale ?? UNREADABLE);
	sheetOpenToPivots(pkg, pivot.sheet);
	const data = readSource(pkg, pivot.source);
	const { layout, lost } = relocated(pivot.layout, pivot.fields, data.fields);
	let cachePart = cacheOf(pkg, pivot.id);
	if (!cachePart) throw new AppError('unsupported', '这个透视表的缓存定义不在文件里，只能删除它');
	// A cache other tables go on with is refreshed for them too; what it says of the fields is the same data.
	const sharers = allPivots(pkg).filter((one) => one.id !== pivot.id && cacheOf(pkg, one.id) === cachePart);
	writeCache(pkg, cachePart, recordsOf(pkg, cachePart) ?? pkg.unusedName('xl/pivotCache', 'pivotCacheRecords', 'xml'), data, pivot.source);
	const cacheId = cacheIdOf(pkg, cachePart);
	const written = writeReport(pkg, { ...pivot, at: pivot.at }, layout, data, pivot.source, cachePart, cacheId);
	return { pivot: written, note: lost.length > 0 ? `数据里没有这些字段了，已从透视表里去掉：${lost.join('、')}${sharers.length > 0 ? `；与它共用数据的 ${sharers.length} 个透视表要各自刷新` : ''}` : sharers.length > 0 ? `与它共用数据的 ${sharers.length} 个透视表要各自刷新` : null };
}

/** Takes a pivot table off its sheet: its cells, its definition, and its cache where no other table goes on with it. */
export function removePivot(pkg: DocxPackage, pivot: SheetPivot): void {
	sheetOpenToPivots(pkg, pivot.sheet);
	const cachePart = cacheOf(pkg, pivot.id);
	const size = { columns: pivot.rect.last.column - pivot.rect.first.column + 1, rows: pivot.rect.last.row - pivot.rect.first.row + 1 };
	if (partOfSheet(pkg, pivot.sheet)) clearCells(pkg, pivot.sheet, { column: pivot.rect.first.column, row: pivot.rect.first.row }, size);
	const part = partOfSheet(pkg, pivot.sheet);
	if (part) {
		for (const one of pkg.relationshipsOfType(part, TABLE_RELATIONSHIP).filter((relation) => joinPart(part, relation.target) === pivot.id)) pkg.removeRelationship(part, one.id);
		linkTables(pkg, pivot.sheet);
	}
	pkg.remove(relsOf(pivot.id));
	pkg.remove(pivot.id);
	pkg.undeclareContentType(pivot.id);
	if (cachePart) forgetCache(pkg, cachePart);
}

/** The cache definitions of the workbook: those its tables' definitions lead to and those it registers. */
function cacheParts(pkg: DocxPackage): string[] {
	const parts = new Set<string>(allPivots(pkg).map((one) => cacheOf(pkg, one.id)).filter((one): one is string => one !== null));
	for (const one of pkg.relationshipsOfType(WORKBOOK, CACHE_RELATIONSHIP)) parts.add(joinPart(WORKBOOK, one.target));
	return [...parts];
}

/** Rewrites where every cache definition reads its data. */
function rewriteSources(pkg: DocxPackage, change: (source: XmlElement) => void): void {
	for (const part of cacheParts(pkg)) {
		const doc = pkg.xml(part);
		const source = doc ? childIn(childIn(rootOf(doc), M, 'cacheSource'), M, 'worksheetSource') : null;
		if (source) change(source);
	}
}

/** Moves the data of every cache that reads a sheet with the rows or columns put in or taken away on it, as a formula that names the rectangle would move. */
export function movePivotSources(pkg: DocxPackage, sheet: string, movement: Movement): void {
	rewriteSources(pkg, (source) => {
		if (source.getAttribute('sheet') !== sheet) return;
		const moved = movedArea(areaOfText(source.getAttribute('ref') ?? ''), movement);
		if (moved) source.setAttribute('ref', areaName(moved));
	});
}

/** Why rows or columns cannot be put in or taken away on a sheet where pivot tables are: not inside a report — what is above or at the left of one only moves it. */
export function shiftProblem(pkg: DocxPackage, sheet: string, movement: Movement): string | null {
	const first = movement.kind === 'rows' ? 'row' : 'column';
	const last = movement.kind === 'rows' ? 'row' : 'column';
	const what = movement.kind === 'rows' ? '行' : '列';
	for (const pivot of pivotsOn(pkg, sheet)) {
		const from = pivot.rect.first[first];
		const to = pivot.rect.last[last];
		const at = movement.at;
		// Rows put in go above the row `at`; rows taken away are those from `at` on.
		const inside = movement.count > 0 ? at > from && at <= to : at <= to && at + Math.abs(movement.count) > from;
		if (inside) return `透视表「${pivot.name}」占着 ${areaName(pivot.rect)}：不能在它里面插入或删除${what}。要改这里的${what}，先删除透视表`;
	}
	return null;
}

/** Writes again where each report of a sheet stands after rows or columns were put in or taken away above or at the left of it; its cells moved with the sheet. */
export function shiftReports(pkg: DocxPackage, sheet: string, movement: Movement): void {
	for (const pivot of pivotsOn(pkg, sheet)) {
		const moved = movedArea(pivot.rect, movement);
		const doc = pkg.xml(pivot.id);
		if (!moved || !doc) continue;
		childIn(rootOf(doc), M, 'location')?.setAttribute('ref', areaName(moved));
		pkg.setXml(pivot.id, doc);
	}
}

/** Takes away every cache no table's definition leads to any more, with what the workbook registers of it. */
export function pruneCaches(pkg: DocxPackage): void {
	const kept = new Set(allPivots(pkg).map((one) => cacheOf(pkg, one.id)));
	for (const one of pkg.relationshipsOfType(WORKBOOK, CACHE_RELATIONSHIP).map((relation) => joinPart(WORKBOOK, relation.target))) {
		if (!kept.has(one)) forgetCache(pkg, one);
	}
}

/** Gives the pivot tables a copied sheet came with a name and a cache of their own: the copy repeats the names and the numbers of the originals, which no two tables may share. */
export function adoptCopiedPivots(pkg: DocxPackage, sheet: string): void {
	for (const pivot of pivotsOn(pkg, sheet)) {
		const cachePart = cacheOf(pkg, pivot.id);
		const doc = pkg.xml(pivot.id);
		if (!cachePart || !doc) continue;
		const root = rootOf(doc);
		root.setAttribute('name', spareName(pkg));
		root.setAttribute('cacheId', String(cacheIdOf(pkg, cachePart)));
		pkg.setXml(pivot.id, doc);
	}
}
