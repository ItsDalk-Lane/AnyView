/**
 * Sorting the rows of a sheet in the file. The engine has no command that sorts,
 * so the cells are moved here, in the package, after the engine has written it,
 * and the workbook is opened in the engine again.
 *
 * A record moves as a whole: what it holds, its formulas, its format, and the
 * comments and hyperlinks on its cells. A formula of the record goes on referring
 * to the cells it came with. What a row says of itself — how tall it is, whether
 * it is hidden — stays where the row was, as Excel has it.
 */
import { AppError } from '../../core/contracts';
import { DocxPackage, childIn, elementsIn, joinPart, rootOf, type XmlElement, type XmlDocument } from '../docx/package';
import { read, writeReference } from './formula';
import { a1Of, sharedStrings, sheetPartOf } from './sheet-cells';
import { areaOf, areaName, freezeOf, mergesOf, overlapping, refreshDimension, refreshSpans, rowsOf, cellsOf, sheetDoc, structureChanged, usedAreaOf, worksheetElement, writeSharedFormulas, type Area, type Cell } from './sheets';

const M = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const SHEET_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const COMMENTS_REL = `${SHEET_REL}/comments`;
const VML_REL = `${SHEET_REL}/vmlDrawing`;
export const THREADED_COMMENT_REL = 'http://schemas.microsoft.com/office/2017/10/relationships/threadedComment';
const THREADED_NS = 'http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments';

export type Order = 'ascending' | 'descending';
/** A column of the sorted rectangle, by its number from 1, and the way it goes. */
export type SortKey = { column: number; order: Order };
/** What a cell holds as sorting sees it. */
export type SortValue = { kind: 'number'; number: number } | { kind: 'text'; text: string } | { kind: 'boolean'; value: boolean } | { kind: 'error' } | { kind: 'blank' };

const BLANK: SortValue = { kind: 'blank' };

/** Text is put in the order it is read aloud in Chinese, as Excel puts it for a Chinese workbook, with the numbers inside it as numbers. */
const collator = new Intl.Collator('zh', { numeric: true });
const RANK: Record<SortValue['kind'], number> = { number: 0, text: 1, boolean: 2, error: 3, blank: 4 };

const valueIn = (cell: XmlElement, strings: string[]): SortValue => {
	const type = cell.getAttribute('t') ?? 'n';
	const raw = childIn(cell, M, 'v')?.textContent ?? '';
	if (type === 'inlineStr') {
		const text = elementsIn(childIn(cell, M, 'is'), M, 't').map((one) => one.textContent ?? '').join('');
		return text === '' ? BLANK : { kind: 'text', text };
	}
	if (type === 'b') return { kind: 'boolean', value: raw === '1' };
	if (type === 'e') return { kind: 'error' };
	if (raw === '') return BLANK;
	if (type === 's' || type === 'str') {
		const text = type === 's' ? (strings[Number(raw)] ?? '') : raw;
		return text === '' ? BLANK : { kind: 'text', text };
	}
	const number = Number(raw);
	return Number.isFinite(number) ? { kind: 'number', number } : { kind: 'text', text: raw };
};

/** What every cell of a rectangle holds, row by row. */
export function valuesOf(pkg: DocxPackage, sheet: string, area: Area): SortValue[][] {
	const part = sheetPartOf(pkg, sheet);
	const rows = new Map((part ? rowsOf(sheetDoc(pkg, part)) : []).map((one) => [one.row, one.element]));
	const strings = sharedStrings(pkg);
	const out: SortValue[][] = [];
	for (let row = area.first.row; row <= area.last.row; row++) {
		const element = rows.get(row);
		const byColumn = new Map(element ? cellsOf(element).map((one) => [one.column, one.element]) : []);
		const line: SortValue[] = [];
		for (let column = area.first.column; column <= area.last.column; column++) {
			const cell = byColumn.get(column);
			line.push(cell ? valueIn(cell, strings) : BLANK);
		}
		out.push(line);
	}
	return out;
}

/** Whether `a` comes before `b` the way the column goes: negative when it does, positive when it comes after, 0 when they are equal. */
function compare(a: SortValue, b: SortValue, order: Order): number {
	// Blanks are last whichever way the column goes.
	if (a.kind === 'blank' || b.kind === 'blank') return a.kind === b.kind ? 0 : a.kind === 'blank' ? 1 : -1;
	const way = order === 'ascending' ? 1 : -1;
	// Numbers, then text, then logical values, then errors.
	if (a.kind !== b.kind) return (RANK[a.kind] - RANK[b.kind]) * way;
	if (a.kind === 'number' && b.kind === 'number') return (a.number - b.number) * way;
	if (a.kind === 'text' && b.kind === 'text') return collator.compare(a.text, b.text) * way;
	if (a.kind === 'boolean' && b.kind === 'boolean') return (Number(a.value) - Number(b.value)) * way;
	return 0;
}

/** The formula of a row that moved: a cell of one row of the sorted rows that it names by a row not fixed with `$` is named where that row went. A range covers the same rows as before, a fixed row and another sheet are not moved. */
function sortedFormula(formula: string, home: string, went: Map<number, number>): string {
	return read(formula)
		.map((one) => {
			if (one.kind === 'text') return one.text;
			const { sheet, from, to } = one.reference;
			if (to !== null || from.rowFixed || (sheet !== null && sheet !== home)) return writeReference(one.reference);
			const row = went.get(from.row);
			return writeReference(row === undefined ? one.reference : { ...one.reference, from: { ...from, row } });
		})
		.join('');
}

/** The reference of a cell or of cells of one row, after sorting; null when it is not one cell or one row of the sorted rows. */
function movedReference(ref: string, went: Map<number, number>, within: (column: number) => boolean): string | null {
	const area = areaOf(ref);
	if (area.first.row !== area.last.row || !within(area.first.column) || !within(area.last.column)) return null;
	const row = went.get(area.first.row);
	if (row === undefined) return null;
	const first = a1Of(area.first.column, row);
	return area.first.column === area.last.column ? first : `${first}:${a1Of(area.last.column, row)}`;
}

/** The element of a row, made in its place among the others. */
function makeRow(doc: XmlDocument, number: number): XmlElement {
	const created = doc.createElementNS(M, 'row');
	created.setAttribute('r', String(number));
	childIn(rootOf(doc), M, 'sheetData')!.insertBefore(created, rowsOf(doc).find((one) => one.row > number)?.element ?? null);
	return created;
}

/** Puts a cell in its row, before the first cell of a column after its own. */
function putCell(row: XmlElement, cell: XmlElement, column: number): void {
	row.insertBefore(cell, cellsOf(row).find((one) => one.column > column)?.element ?? null);
}

/** Says why the rows cannot be sorted, before anything moves. */
function checkSortable(doc: XmlDocument, rectangle: Area): void {
	if (mergesOf(doc).some((one) => overlapping(one, rectangle))) throw new AppError('unsupported', '区域里有合并单元格，不能排序；请先拆分它们，或让合并单元格不在这个区域里');
	for (const formula of elementsIn(rootOf(doc), M, 'f')) {
		if (formula.getAttribute('t') === 'dataTable') throw new AppError('unsupported', '工作表里有模拟运算表，不能排序');
		if (formula.getAttribute('t') !== 'array') continue;
		const fills = areaOf(formula.getAttribute('ref') ?? (formula.parentNode as XmlElement | null)?.getAttribute('r') ?? 'A1');
		// One that fills cells of a single row moves with the row.
		if (fills.first.row !== fills.last.row && overlapping(fills, rectangle)) throw new AppError('unsupported', '区域里有占了几行的数组公式，不能排序');
	}
}

/**
 * Sorts the rows of a rectangle of a sheet by its columns, the first key first and each next one among what is equal. The row of a heading,
 * when there is one, stays. What is equal keeps its order, and blanks are last.
 */
export function sortRows(pkg: DocxPackage, sheet: string, area: Area, keys: SortKey[], header: boolean): void {
	if (keys.length === 0) throw new AppError('unsupported', '请选择按哪一列排序');
	const part = sheetPartOf(pkg, sheet);
	if (!part) throw new AppError('unsupported', `工作簿里没有工作表「${sheet}」`);
	for (const key of keys) if (key.column < area.first.column || key.column > area.last.column) throw new AppError('unsupported', `排序的列不在区域 ${areaName(area)} 里`);
	const doc = sheetDoc(pkg, part);
	const first = area.first.row + (header ? 1 : 0);
	const last = area.last.row;
	if (last - first < 1) return;
	const rectangle: Area = { first: { column: area.first.column, row: first }, last: { column: area.last.column, row: last } };
	checkSortable(doc, rectangle);
	// Comments of the newest kind say where they are by a point on the sheet rather than by a cell, and are not moved.
	for (const one of pkg.relationshipsOfType(part, COMMENTS_REL)) {
		if (/\blm:pt=/.test(pkg.text(joinPart(part, one.target)))) throw new AppError('unsupported', '这张工作表里有新版批注，暂不支持排序');
	}
	writeSharedFormulas(doc);
	const rows = Array.from({ length: last - first + 1 }, (_, index) => first + index);
	const values = valuesOf(pkg, sheet, rectangle);
	const sorted = rows
		.map((_, index) => index)
		.sort((a, b) => {
			for (const key of keys) {
				const out = compare(values[a]![key.column - area.first.column]!, values[b]![key.column - area.first.column]!, key.order);
				if (out !== 0) return out;
			}
			return a - b;
		});
	// Each row of the sorted rows, and the row it goes to.
	const went = new Map<number, number>();
	sorted.forEach((source, target) => went.set(rows[source]!, rows[target]!));
	const byRow = new Map(rowsOf(doc).map((one) => [one.row, one.element]));
	const within = (column: number): boolean => column >= area.first.column && column <= area.last.column;
	const taken = rows.map((row) => {
		const element = byRow.get(row);
		return element ? cellsOf(element).filter((one) => within(one.column)) : [];
	});
	sorted.forEach((source, target) => {
		const number = rows[target]!;
		const element = byRow.get(number) ?? makeRow(doc, number);
		for (const { element: cell } of cellsOf(element).filter((one) => within(one.column))) element.removeChild(cell);
		for (const { column, element: cell } of taken[source]!) {
			cell.setAttribute('r', a1Of(column, number));
			const formula = childIn(cell, M, 'f');
			if (formula && (formula.textContent ?? '') !== '') formula.textContent = sortedFormula(formula.textContent ?? '', sheet, went);
			putCell(element, cell, column);
		}
		refreshSpans(element);
	});
	// A row left with nothing, and nothing of its own to say, is not written.
	for (const row of rows) {
		const element = byRow.get(row);
		const own = element ? Array.from({ length: element.attributes.length }, (_, index) => element.attributes.item(index)?.name ?? '') : [];
		if (element?.parentNode && own.every((name) => name === 'r' || name === 'spans') && element.childNodes.length === 0) element.parentNode.removeChild(element);
	}
	for (const link of elementsIn(rootOf(doc), M, 'hyperlink')) {
		const after = movedReference(link.getAttribute('ref') ?? '', went, within);
		if (after) link.setAttribute('ref', after);
	}
	moveComments(pkg, part, went, within);
	const state = worksheetElement(doc, 'sortState');
	while (state.firstChild) state.removeChild(state.firstChild);
	state.setAttribute('ref', areaName(area));
	for (const key of keys) {
		const condition = doc.createElementNS(M, 'sortCondition');
		condition.setAttribute('ref', `${a1Of(key.column, first)}:${a1Of(key.column, last)}`);
		if (key.order === 'descending') condition.setAttribute('descending', '1');
		state.appendChild(condition);
	}
	refreshDimension(doc);
	pkg.setXml(part, doc);
	structureChanged(pkg);
}

/** Moves the comments of the sorted rows with their cells: those of the older kind, by a cell and by a note drawn beside it, and those of threads. */
function moveComments(pkg: DocxPackage, part: string, went: Map<number, number>, within: (column: number) => boolean): void {
	for (const one of pkg.relationshipsOfType(part, COMMENTS_REL)) {
		const target = joinPart(part, one.target);
		const doc = pkg.xml(target);
		if (!doc) continue;
		for (const comment of elementsIn(doc, M, 'comment')) {
			const after = movedReference(comment.getAttribute('ref') ?? '', went, within);
			if (after) comment.setAttribute('ref', after);
		}
		pkg.setXml(target, doc);
	}
	for (const one of pkg.relationshipsOfType(part, VML_REL)) {
		const target = joinPart(part, one.target);
		const text = pkg.text(target);
		// A note is drawn in the row it names, counted from 0, between two rows of the sheet.
		const moved = text.replace(/<v:shape\b[\s\S]*?<\/v:shape>/gi, (shape) => {
			const row = shape.match(/<x:Row>(\d+)<\/x:Row>/);
			const number = row ? went.get(Number(row[1]) + 1) : undefined;
			if (number === undefined) return shape;
			const by = number - 1 - Number(row![1]);
			return shape.replace(/<x:Row>(\d+)<\/x:Row>/, `<x:Row>${number - 1}</x:Row>`).replace(/<x:Anchor>([^<]*)<\/x:Anchor>/, (_whole, anchor: string) => {
				const points = anchor.split(',').map((one) => one.trim());
				for (const at of [2, 6]) points[at] = String(Number(points[at] ?? '0') + by);
				return `<x:Anchor>${points.join(', ')}</x:Anchor>`;
			});
		});
		if (moved !== text) pkg.setText(target, moved);
	}
	for (const one of pkg.relationshipsOfType(part, THREADED_COMMENT_REL)) {
		const target = joinPart(part, one.target);
		const doc = pkg.xml(target);
		if (!doc) continue;
		for (const comment of elementsIn(doc, THREADED_NS, 'threadedComment')) {
			const after = movedReference(comment.getAttribute('ref') ?? '', went, within);
			if (after) comment.setAttribute('ref', after);
		}
		pkg.setXml(target, doc);
	}
}

/**
 * The block of rows a cell is in: from the last empty row above it to the first empty one below, as wide as the sheet is used. Null when the
 * cell's own row is empty.
 */
export function sortedArea(doc: XmlDocument, at: Cell): Area | null {
	const used = usedAreaOf(doc);
	if (!used) return null;
	const filled = new Map(rowsOf(doc).map((one) => [one.row, cellsOf(one.element).some((cell) => (cell.element.textContent ?? '') !== '')]));
	if (!filled.get(at.row)) return null;
	let first = at.row;
	let last = at.row;
	while (filled.get(first - 1)) first--;
	while (filled.get(last + 1)) last++;
	return { first: { column: 1, row: first }, last: { column: used.last.column, row: last } };
}

/** Whether the first row of a rectangle is a heading: it is among the rows kept still at the top, or it is all text with a number under some of it. */
export function hasHeader(pkg: DocxPackage, sheet: string, area: Area): boolean {
	const part = sheetPartOf(pkg, sheet);
	if (!part) return false;
	if (freezeOf(sheetDoc(pkg, part)).rows >= area.first.row) return true;
	const values = valuesOf(pkg, sheet, area);
	const top = values[0] ?? [];
	const named = top.filter((one) => one.kind !== 'blank');
	if (named.length === 0 || named.some((one) => one.kind !== 'text')) return false;
	return top.some((one, column) => one.kind === 'text' && values.slice(1).some((line) => line[column]?.kind === 'number'));
}

/** What each column of a rectangle is called in a control: the text of its heading, or nothing. */
export function columnTitles(pkg: DocxPackage, sheet: string, area: Area, header: boolean): string[] {
	if (!header) return [];
	const top = valuesOf(pkg, sheet, { first: area.first, last: { column: area.last.column, row: area.first.row } })[0] ?? [];
	return top.map((one) => (one.kind === 'text' ? one.text : ''));
}
