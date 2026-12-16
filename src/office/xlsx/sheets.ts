/**
 * The structure of the worksheets as the file keeps them: what is frozen, how
 * wide and tall the columns and rows are, what is merged, where the cells are,
 * and how all of it moves when rows or columns are inserted or deleted.
 *
 * The engine edits cells and computes them, but it has no command that inserts
 * a row, freezes a header or changes a width. Those changes are made here, in
 * the package, after the engine has written it, and the workbook is then
 * opened in the engine again. A reference left pointing where it did would be
 * wrong, so every formula in the workbook is moved with the cells.
 */
import { AppError } from '../../core/contracts';
import { DocxPackage, NS, childIn, childrenIn, elementsIn, joinPart, rootOf, type XmlElement, type XmlDocument } from '../docx/package';
import { SHEET_NS, a1Of, refToA1, sheetPartOf } from './sheet-cells';
import { copiedFormula, lettersOf, moved, movedFormula, type Reference } from './formula';

const M = SHEET_NS.main;
/** The vocabulary a drawing's anchors to cells are written in. */
const XDR = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';

export const WORKBOOK = 'xl/workbook.xml';
export const WORKSHEET_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml';
export const WORKSHEET_RELATIONSHIP = SHEET_NS.worksheet;
export const DRAWING_RELATIONSHIP = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing';
export const CALC_CHAIN_RELATIONSHIP = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain';

/** The last row and the last column a sheet has. */
export const LAST_ROW = 1_048_576;
export const LAST_COLUMN = 16_384;
/** More rows or columns than this are not given a size of their own one by one. */
const SIZE_LIMIT = 20_000;

export type SheetState = 'visible' | 'hidden' | 'veryHidden';
/** A worksheet as the workbook lists it: its durable id, its name, whether it is shown, and the part that holds it. */
export type SheetEntry = { id: number; name: string; state: SheetState; relationship: string; part: string };
/** A cell by column and row, from 1. */
export type Cell = { column: number; row: number };
/** A rectangle of cells by its first and last cell. */
export type Area = { first: Cell; last: Cell };
/** Rows or columns inserted (`count` from 1) or deleted (`count` from -1) at a row or column from 1, in one sheet. */
export type Movement = { kind: 'rows' | 'columns'; at: number; count: number };
/** How many columns and rows stand still at the left and the top of a sheet. */
export type Freeze = { columns: number; rows: number };

/** An element's attributes as they are written, in their order. */
type Attributes = Array<[string, string]>;

const WORKSHEET_ORDER = [
	'sheetPr', 'dimension', 'sheetViews', 'sheetFormatPr', 'cols', 'sheetData', 'sheetCalcPr', 'sheetProtection', 'protectedRanges', 'scenarios', 'autoFilter', 'sortState',
	'dataConsolidate', 'customSheetViews', 'mergeCells', 'phoneticPr', 'conditionalFormatting', 'dataValidations', 'hyperlinks', 'printOptions', 'pageMargins', 'pageSetup',
	'headerFooter', 'rowBreaks', 'colBreaks', 'customProperties', 'cellWatches', 'ignoredErrors', 'smartTags', 'drawing', 'legacyDrawing', 'legacyDrawingHF', 'drawingHF',
	'picture', 'oleObjects', 'controls', 'webPublishItems', 'tableParts', 'extLst',
];

const WORKBOOK_ORDER = [
	'fileVersion', 'fileSharing', 'workbookPr', 'workbookProtection', 'bookViews', 'sheets', 'functionGroups', 'externalReferences', 'definedNames', 'calcPr', 'oleSize',
	'customWorkbookViews', 'pivotCaches', 'smartTagPr', 'smartTagTypes', 'webPublishing', 'fileRecoveryPr', 'webPublishObjects', 'extLst',
];

const attributesOf = (one: XmlElement): Attributes => {
	const out: Attributes = [];
	for (let index = 0; index < one.attributes.length; index++) {
		const item = one.attributes.item(index);
		if (item) out.push([item.name, item.value]);
	}
	return out;
};

const without = (attributes: Attributes, ...names: string[]): Attributes => attributes.filter(([name]) => !names.includes(name));

const sameAttributes = (a: Attributes, b: Attributes): boolean => a.length === b.length && a.every(([name, value], index) => b[index]?.[0] === name && b[index]?.[1] === value);

/** Writes an element's attributes in a known order: the ones named, in that order, then the others as they were. An attribute set again would otherwise jump to the end. */
export function orderAttributes(one: XmlElement, names: string[]): void {
	const items: Array<{ name: string; local: string; value: string; namespace: string | null }> = [];
	for (let index = 0; index < one.attributes.length; index++) {
		const item = one.attributes.item(index);
		if (item) items.push({ name: item.name, local: item.localName ?? item.name, value: item.value, namespace: item.namespaceURI });
	}
	const ordered = [...names.flatMap((name) => items.filter((item) => item.name === name)), ...items.filter((item) => !names.includes(item.name))];
	for (const item of items) {
		if (item.namespace) one.removeAttributeNS(item.namespace, item.local);
		else one.removeAttribute(item.name);
	}
	for (const item of ordered) {
		if (item.namespace) one.setAttributeNS(item.namespace, item.name, item.value);
		else one.setAttribute(item.name, item.value);
	}
}

const ROW_ATTRIBUTES = ['r', 'spans', 's', 'customFormat', 'ht', 'customHeight'];
const COLUMN_ATTRIBUTES = ['min', 'max', 'width', 'customWidth', 'bestFit', 'style', 'hidden', 'outlineLevel', 'collapsed'];
const PANE_ATTRIBUTES = ['xSplit', 'ySplit', 'topLeftCell', 'activePane', 'state'];

const stateOf = (value: string | null): SheetState => (value === 'hidden' || value === 'veryHidden' ? value : 'visible');

/** Sets an attribute, or takes it away when its number is 0. */
function amount(one: XmlElement, name: string, value: number): void {
	if (value > 0) one.setAttribute(name, String(value));
	else one.removeAttribute(name);
}

/** A number as the file writes a size: with no more than two decimals. */
const sizeText = (value: number): string => String(Math.round(value * 100) / 100);

/** A rectangle from its reference, `A1`, `B2:C4` or `$B$2:$C$4`; a reversed one comes out forwards. */
export function areaOf(ref: string): Area {
	const [begin, end] = ref.replace(/\$/g, '').split(':');
	if (!begin) throw new AppError('unsupported', '单元格区域无效');
	const first = refToA1(begin);
	const last = end ? refToA1(end) : first;
	return { first, last: { column: Math.max(first.column, last.column), row: Math.max(first.row, last.row) } };
}

/** A rectangle as a reference: `A1` for one cell, `B2:C4` for more. */
export function areaName(area: Area): string {
	const single = area.first.column === area.last.column && area.first.row === area.last.row;
	return a1Of(area.first.column, area.first.row) + (single ? '' : `:${a1Of(area.last.column, area.last.row)}`);
}

/** The worksheets of a workbook in its order. */
export function sheetsOf(pkg: DocxPackage): SheetEntry[] {
	const workbook = pkg.xml(WORKBOOK);
	if (!workbook) throw new AppError('format-mismatch', '包缺少工作簿部件');
	return childrenIn(childIn(rootOf(workbook), M, 'sheets'), M, 'sheet').map((one) => {
		const name = one.getAttribute('name') ?? '';
		const relationship = one.getAttributeNS(NS.r, 'id') ?? one.getAttribute('r:id') ?? '';
		const part = relationship ? pkg.targetOf(WORKBOOK, relationship) : null;
		if (!part) throw new AppError('format-mismatch', `工作表「${name}」指向的部件不存在`);
		return { id: Number(one.getAttribute('sheetId') ?? '0'), name, state: stateOf(one.getAttribute('state')), relationship, part };
	});
}

/** A worksheet's part as a tree; it must be a worksheet. */
export function sheetDoc(pkg: DocxPackage, part: string): XmlDocument {
	const doc = pkg.xml(part);
	const root = doc ? doc.documentElement : null;
	if (!doc || !root || root.namespaceURI !== M || root.localName !== 'worksheet') throw new AppError('format-mismatch', '工作表部件不是工作表');
	return doc;
}

/** The part of a worksheet by its sheet's name; null when the workbook has no sheet of that name. */
export function partOfSheet(pkg: DocxPackage, sheet: string): string | null {
	return sheetPartOf(pkg, sheet);
}

/** The child of a root with a name, made where the order of the worksheet's or the workbook's elements puts it when it is missing. */
function childInOrder(doc: XmlDocument, root: XmlElement, order: string[], local: string): XmlElement {
	const existing = childIn(root, M, local);
	if (existing) return existing;
	const rank = order.indexOf(local);
	const after = (one: XmlElement): boolean => {
		const other = order.indexOf(one.localName ?? '');
		return other < 0 || other > rank;
	};
	const created = doc.createElementNS(M, local);
	for (let index = 0; index < root.childNodes.length; index++) {
		const node = root.childNodes.item(index);
		if (node && node.nodeType === 1 && after(node as XmlElement)) {
			root.insertBefore(created, node);
			return created;
		}
	}
	root.appendChild(created);
	return created;
}

/** An element of the workbook's own part, in its place among the others. */
export function workbookElement(doc: XmlDocument, local: string): XmlElement {
	return childInOrder(doc, rootOf(doc), WORKBOOK_ORDER, local);
}

/** An element of a worksheet's part, in its place among the others. */
export function worksheetElement(doc: XmlDocument, local: string): XmlElement {
	return childInOrder(doc, rootOf(doc), WORKSHEET_ORDER, local);
}

/** The sheet's view, where it is frozen and what is selected; made when the sheet has none. */
function sheetViewOf(doc: XmlDocument): XmlElement {
	const views = childInOrder(doc, rootOf(doc), WORKSHEET_ORDER, 'sheetViews');
	const view = childIn(views, M, 'sheetView');
	if (view) return view;
	const created = doc.createElementNS(M, 'sheetView');
	created.setAttribute('workbookViewId', '0');
	views.appendChild(created);
	return created;
}

/** How many columns and rows stand still at the left and the top of a sheet. */
export function freezeOf(doc: XmlDocument): Freeze {
	const view = childIn(childIn(rootOf(doc), M, 'sheetViews'), M, 'sheetView');
	const pane = view ? childIn(view, M, 'pane') : null;
	if (!pane || pane.getAttribute('state') !== 'frozen') return { columns: 0, rows: 0 };
	return { columns: Number(pane.getAttribute('xSplit') ?? '0'), rows: Number(pane.getAttribute('ySplit') ?? '0') };
}

const paneName = (freeze: Freeze): string => (freeze.columns && freeze.rows ? 'bottomRight' : freeze.columns ? 'topRight' : 'bottomLeft');

/** Writes the frozen pane of a sheet's view; a sheet with nothing frozen has no pane. */
function writePane(doc: XmlDocument, freeze: Freeze): void {
	const view = sheetViewOf(doc);
	const existing = childIn(view, M, 'pane');
	if (!freeze.columns && !freeze.rows) {
		existing?.parentNode?.removeChild(existing);
		return;
	}
	const pane = existing ?? doc.createElementNS(M, 'pane');
	if (!existing) view.insertBefore(pane, view.firstChild);
	amount(pane, 'xSplit', freeze.columns);
	amount(pane, 'ySplit', freeze.rows);
	pane.setAttribute('topLeftCell', a1Of(freeze.columns + 1, freeze.rows + 1));
	pane.setAttribute('activePane', paneName(freeze));
	pane.setAttribute('state', 'frozen');
	orderAttributes(pane, PANE_ATTRIBUTES);
}

/** Leaves one selection in the sheet's view, in the pane that takes typing: where it was, when that is inside the pane, or at the pane's first cell. */
function settleSelection(doc: XmlDocument, freeze: Freeze): void {
	const view = sheetViewOf(doc);
	const before = childrenIn(view, M, 'selection');
	const kept = before.find((one) => one.getAttribute('pane') === paneName(freeze)) ?? before[0] ?? null;
	const first = a1Of(freeze.columns + 1, freeze.rows + 1);
	let active: string | null = null;
	const written = kept?.getAttribute('activeCell') ?? kept?.getAttribute('sqref')?.split(' ')[0] ?? null;
	if (written) {
		try {
			const place = refToA1(written);
			if (place.column > freeze.columns && place.row > freeze.rows) active = written;
		} catch {
			// What is selected is written some other way than by a cell; the pane's first cell is selected then.
		}
	}
	const sqref = (active ? kept?.getAttribute('sqref') : null) ?? active ?? first;
	for (const one of before) one.parentNode?.removeChild(one);
	const selection = doc.createElementNS(M, 'selection');
	selection.setAttribute('activeCell', active ?? first);
	selection.setAttribute('sqref', sqref);
	if (freeze.columns || freeze.rows) selection.setAttribute('pane', paneName(freeze));
	view.appendChild(selection);
}

/** Freezes the columns at the left and the rows at the top of a sheet; none of either unfreezes it. */
export function setFreeze(doc: XmlDocument, freeze: Freeze): void {
	writePane(doc, freeze);
	settleSelection(doc, freeze);
}

/** Marks a sheet as the tab that is selected, or takes the mark away; the sheet's view is made when it has none. */
export function markSelectedTab(doc: XmlDocument, selected: boolean): void {
	const view = sheetViewOf(doc);
	if (selected) view.setAttribute('tabSelected', '1');
	else view.removeAttribute('tabSelected');
}

/** A span of columns that share what the file says of them: width, whether they are hidden, their format. */
export type ColumnSpan = { min: number; max: number; attributes: Attributes };

export function columnSpans(doc: XmlDocument): ColumnSpan[] {
	return childrenIn(childIn(rootOf(doc), M, 'cols'), M, 'col').map((one) => ({
		min: Number(one.getAttribute('min') ?? '1'),
		max: Number(one.getAttribute('max') ?? one.getAttribute('min') ?? '1'),
		attributes: without(attributesOf(one), 'min', 'max'),
	}));
}

/** Spans in the order of the sheet, with neighbours that say the same thing as one. */
function coalesced(spans: ColumnSpan[]): ColumnSpan[] {
	const out: ColumnSpan[] = [];
	for (const one of [...spans].sort((a, b) => a.min - b.min)) {
		const last = out[out.length - 1];
		if (last && last.max + 1 === one.min && sameAttributes(last.attributes, one.attributes)) last.max = one.max;
		else out.push({ ...one });
	}
	return out;
}

function writeColumnSpans(doc: XmlDocument, spans: ColumnSpan[]): void {
	const root = rootOf(doc);
	const cols = childIn(root, M, 'cols');
	if (spans.length === 0) {
		cols?.parentNode?.removeChild(cols);
		return;
	}
	const holder = cols ?? childInOrder(doc, root, WORKSHEET_ORDER, 'cols');
	while (holder.firstChild) holder.removeChild(holder.firstChild);
	for (const one of spans) {
		const col = doc.createElementNS(M, 'col');
		col.setAttribute('min', String(one.min));
		col.setAttribute('max', String(one.max));
		for (const [name, value] of one.attributes) col.setAttribute(name, value);
		orderAttributes(col, COLUMN_ATTRIBUTES);
		holder.appendChild(col);
	}
}

/** The width of a column in characters, as the file keeps it; null when it has none of its own. */
export function columnWidthOf(doc: XmlDocument, column: number): number | null {
	const span = columnSpans(doc).find((one) => one.min <= column && column <= one.max);
	const width = span?.attributes.find(([name]) => name === 'width')?.[1];
	return width === undefined ? null : Number(width);
}

const widthAttributes = (width: number | null): Attributes => (width === null ? [] : [['width', sizeText(width)], ['customWidth', '1']]);

/** Gives columns from `first` to `last` a width in characters, or takes their own away (`null`) so they are as wide as the sheet's default. */
export function setColumnWidths(doc: XmlDocument, first: number, last: number, width: number | null): void {
	if (last - first >= SIZE_LIMIT) throw new AppError('resource-limit', `一次最多调整 ${SIZE_LIMIT} 列的宽度`);
	// What each span says is kept for the columns outside the range; inside it the width is the new one and the rest is as it was.
	const pieces: ColumnSpan[] = [];
	for (const one of columnSpans(doc)) {
		if (one.max < first || one.min > last) {
			pieces.push(one);
			continue;
		}
		if (one.min < first) pieces.push({ ...one, max: first - 1 });
		pieces.push({ min: Math.max(one.min, first), max: Math.min(one.max, last), attributes: one.attributes });
		if (one.max > last) pieces.push({ ...one, min: last + 1 });
	}
	const out: ColumnSpan[] = [];
	let covered = first - 1;
	for (const one of pieces.sort((a, b) => a.min - b.min)) {
		const inside = one.min >= first && one.max <= last;
		if (!inside) {
			out.push(one);
			continue;
		}
		// Columns that had nothing said of them get the width now, up to this span.
		if (one.min > covered + 1) out.push({ min: covered + 1, max: one.min - 1, attributes: widthAttributes(width) });
		const attributes = width === null ? without(one.attributes, 'width', 'customWidth', 'bestFit') : [...without(one.attributes, 'width', 'customWidth', 'bestFit'), ...widthAttributes(width)];
		if (attributes.length > 0) out.push({ min: one.min, max: one.max, attributes });
		covered = one.max;
	}
	if (covered < last) out.push({ min: covered + 1, max: last, attributes: widthAttributes(width) });
	writeColumnSpans(doc, coalesced(out.filter((one) => one.attributes.length > 0 || one.min < first || one.max > last)));
}

type Numbered = { row: number; element: XmlElement };

/** The rows of the sheet's data, each with its number. */
export function rowsOf(doc: XmlDocument): Numbered[] {
	return childrenIn(childIn(rootOf(doc), M, 'sheetData'), M, 'row').map((element) => ({ row: Number(element.getAttribute('r') ?? '0'), element }));
}

/** The element of a row, made in its place among the others when it has none yet. */
function rowElement(doc: XmlDocument, row: number): XmlElement {
	const data = childInOrder(doc, rootOf(doc), WORKSHEET_ORDER, 'sheetData');
	const existing = rowsOf(doc).find((one) => one.row === row)?.element;
	if (existing) return existing;
	const created = doc.createElementNS(M, 'row');
	created.setAttribute('r', String(row));
	data.insertBefore(created, rowsOf(doc).find((one) => one.row > row)?.element ?? null);
	return created;
}

/** The height of a row in points, as the file keeps it; null when it has none of its own. */
export function rowHeightOf(doc: XmlDocument, row: number): number | null {
	const height = rowsOf(doc).find((one) => one.row === row)?.element.getAttribute('ht') ?? null;
	return height === null ? null : Number(height);
}

/** Gives rows from `first` to `last` a height in points, or takes their own away (`null`) so they are as tall as the sheet's default. */
export function setRowHeights(doc: XmlDocument, first: number, last: number, height: number | null): void {
	if (last - first >= SIZE_LIMIT) throw new AppError('resource-limit', `一次最多调整 ${SIZE_LIMIT} 行的高度`);
	for (let row = first; row <= last; row++) {
		const element = rowElement(doc, row);
		if (height === null) {
			element.removeAttribute('ht');
			element.removeAttribute('customHeight');
		} else {
			element.setAttribute('ht', sizeText(height));
			element.setAttribute('customHeight', '1');
		}
		orderAttributes(element, ROW_ATTRIBUTES);
	}
}

/** The merged rectangles of a sheet. */
export function mergesOf(doc: XmlDocument): Area[] {
	return childrenIn(childIn(rootOf(doc), M, 'mergeCells'), M, 'mergeCell').map((one) => areaOf(one.getAttribute('ref') ?? 'A1'));
}

/** Whether two rectangles share a cell. */
export const overlapping = (a: Area, b: Area): boolean => a.first.column <= b.last.column && b.first.column <= a.last.column && a.first.row <= b.last.row && b.first.row <= a.last.row;

/** The rectangles of cells that one formula fills at once, by the rectangle it names. */
export function arrayAreasOf(doc: XmlDocument): Area[] {
	return elementsIn(childIn(rootOf(doc), M, 'sheetData'), M, 'f')
		.filter((one) => one.getAttribute('t') === 'array')
		.map((one) => areaOf(one.getAttribute('ref') ?? (one.parentNode as XmlElement | null)?.getAttribute('r') ?? 'A1'));
}

/** The smallest rectangle from A1 that holds every cell of the sheet; null for a sheet without cells. */
export function usedAreaOf(doc: XmlDocument): Area | null {
	const last: Cell = { column: 1, row: 1 };
	let any = false;
	for (const cell of elementsIn(childIn(rootOf(doc), M, 'sheetData'), M, 'c')) {
		const place = refToA1(cell.getAttribute('r') ?? 'A1');
		any = true;
		last.column = Math.max(last.column, place.column);
		last.row = Math.max(last.row, place.row);
	}
	return any ? { first: { column: 1, row: 1 }, last } : null;
}

/** Keeps the sheet's dimension with what it holds; a sheet whose dimension was not written does not get one. */
export function refreshDimension(doc: XmlDocument): void {
	const dimension = childIn(rootOf(doc), M, 'dimension');
	const used = usedAreaOf(doc);
	if (dimension) dimension.setAttribute('ref', used ? areaName(used) : 'A1');
}

/** The cells of a row, by their column. */
export const cellsOf = (row: XmlElement): Array<{ column: number; element: XmlElement }> =>
	childrenIn(row, M, 'c').map((element) => ({ column: refToA1(element.getAttribute('r') ?? 'A1').column, element }));

/** Writes the span of columns each row's cells take, as the file keeps for readers; a row without cells has none. */
export function refreshSpans(row: XmlElement): void {
	const columns = cellsOf(row).map((one) => one.column);
	if (columns.length === 0) {
		row.removeAttribute('spans');
		return;
	}
	row.setAttribute('spans', `${columns.reduce((low, one) => Math.min(low, one))}:${columns.reduce((high, one) => Math.max(high, one))}`);
}

/** Numbers a row and its cells again. */
function renumberRow(row: XmlElement, number: number): void {
	row.setAttribute('r', String(number));
	for (const cell of cellsOf(row)) cell.element.setAttribute('r', a1Of(cell.column, number));
}

/** What a row says of its own format, which rows inserted under it take: the format, and the height when it is the row's own. */
const rowFormatOf = (row: XmlElement): Attributes => attributesOf(row).filter(([name]) => name === 's' || name === 'customFormat' || name === 'ht' || name === 'customHeight');

function shiftRows(doc: XmlDocument, movement: Movement): void {
	const data = childIn(rootOf(doc), M, 'sheetData');
	if (!data) return;
	// The numbers here are those the rows had before anything moved.
	const rows = rowsOf(doc);
	const { at } = movement;
	const source = rows.find((one) => one.row === at - 1) ?? rows.find((one) => one.row === at);
	for (const one of rows) if (one.row >= at) renumberRow(one.element, one.row + movement.count);
	if (movement.count > 0) {
		// Rows inserted take the format of the row above them, or of the first row when they are inserted above it.
		const format = source ? rowFormatOf(source.element) : [];
		if (format.length > 0) {
			// Each new row goes in front of the row that was at `at`, after the ones made before it.
			const next = rows.find((one) => one.row === at)?.element ?? null;
			for (let row = at; row < at + movement.count; row++) {
				const created = doc.createElementNS(M, 'row');
				created.setAttribute('r', String(row));
				for (const [name, value] of format) created.setAttribute(name, value);
				data.insertBefore(created, next);
			}
		}
	} else {
		const size = -movement.count;
		for (const one of rows) {
			if (one.row >= at && one.row < at + size) data.removeChild(one.element);
			else if (one.row >= at + size) renumberRow(one.element, one.row - size);
		}
	}
	for (const one of rowsOf(doc)) refreshSpans(one.element);
}

/** Moves the spans of columns as columns are inserted or deleted; inserted columns take what the column at their left says, or the first column. */
function shiftColumnSpans(doc: XmlDocument, movement: Movement): void {
	const { at } = movement;
	const spans = columnSpans(doc);
	if (movement.count > 0) {
		const beside = spans.find((one) => one.min <= at - 1 && at - 1 <= one.max) ?? (at === 1 ? spans.find((one) => one.min === 1) : undefined);
		const out: ColumnSpan[] = [];
		for (const one of spans) {
			if (at <= one.min) out.push({ ...one, min: one.min + movement.count, max: one.max + movement.count });
			else if (at <= one.max) out.push({ ...one, max: at - 1 }, { ...one, min: at + movement.count, max: one.max + movement.count });
			else out.push(one);
		}
		if (beside) out.push({ min: at, max: at + movement.count - 1, attributes: beside.attributes });
		writeColumnSpans(doc, coalesced(out));
		return;
	}
	const size = -movement.count;
	const out = spans.flatMap((one): ColumnSpan[] => {
		if (one.max < at) return [one];
		if (one.min >= at + size) return [{ ...one, min: one.min - size, max: one.max - size }];
		const rest: ColumnSpan[] = [];
		if (one.min < at) rest.push({ ...one, max: at - 1 });
		if (one.max >= at + size) rest.push({ ...one, min: at, max: one.max - size });
		return rest;
	});
	writeColumnSpans(doc, coalesced(out));
}

function shiftColumns(doc: XmlDocument, movement: Movement): void {
	shiftColumnSpans(doc, movement);
	const { at } = movement;
	const size = movement.count > 0 ? 0 : -movement.count;
	for (const { element: row } of rowsOf(doc)) {
		for (const { column, element: cell } of cellsOf(row)) {
			const digits = cell.getAttribute('r')?.replace(/^[A-Z]+/i, '') ?? '1';
			if (movement.count > 0) {
				if (column >= at) cell.setAttribute('r', lettersOf(column + movement.count) + digits);
			} else if (column >= at && column < at + size) row.removeChild(cell);
			else if (column >= at + size) cell.setAttribute('r', lettersOf(column - size) + digits);
		}
		refreshSpans(row);
	}
}

/** Where a cell is after rows or columns are inserted or deleted before it; a cell that was deleted is left at the first one after them. */
function movedCell(cell: Cell, movement: Movement): Cell {
	const reference: Reference = { sheet: '', from: { ...cell, columnFixed: false, rowFixed: false }, to: null };
	const after = moved(reference, { ...movement, sheet: '', home: '' });
	if (after) return { column: after.from.column, row: after.from.row };
	const first = Math.min(movement.at, movement.kind === 'rows' ? LAST_ROW : LAST_COLUMN);
	return movement.kind === 'rows' ? { column: cell.column, row: first } : { column: first, row: cell.row };
}

/** The rectangle after rows or columns are inserted or deleted in its sheet; null when nothing of it is left. */
export function movedArea(area: Area, movement: Movement): Area | null {
	const reference: Reference = {
		sheet: '',
		from: { ...area.first, columnFixed: false, rowFixed: false },
		to: { ...area.last, columnFixed: false, rowFixed: false },
	};
	const after = moved(reference, { ...movement, sheet: '', home: '' });
	return after?.to ? { first: after.from, last: after.to } : null;
}

/** A list of rectangles as a sheet writes it (`A1:B2 C3`), moved; null when nothing of it is left. */
function movedSquares(sqref: string, movement: Movement): string | null {
	const out: string[] = [];
	for (const ref of sqref.split(/\s+/).filter((one) => one !== '')) {
		const after = movedArea(areaOf(ref), movement);
		if (after) out.push(areaName(after));
	}
	return out.length > 0 ? out.join(' ') : null;
}

/** Every place a sheet names cells by a rectangle — merged cells, filters, conditional formats, validations, links, protected ranges — moves with them. */
function moveSquares(doc: XmlDocument, movement: Movement): void {
	const root = rootOf(doc);
	const named: Array<[string, string]> = [
		['autoFilter', 'ref'], ['sortState', 'ref'], ['hyperlink', 'ref'], ['protectedRange', 'sqref'], ['conditionalFormatting', 'sqref'], ['dataValidation', 'sqref'],
	];
	for (const [name, attribute] of named) {
		for (const one of elementsIn(root, M, name)) {
			const value = one.getAttribute(attribute);
			if (value === null || value === '') continue;
			const after = movedSquares(value, movement);
			if (after === null) one.parentNode?.removeChild(one);
			else one.setAttribute(attribute, after);
		}
	}
	for (const one of elementsIn(root, M, 'mergeCell')) {
		const after = movedSquares(one.getAttribute('ref') ?? '', movement);
		// A merge with one cell left is no merge.
		if (after === null || !after.includes(':')) one.parentNode?.removeChild(one);
		else one.setAttribute('ref', after);
	}
	// The cells an array formula fills; a change that would cut through them was refused before anything moved.
	for (const one of elementsIn(root, M, 'f')) {
		if (one.getAttribute('t') !== 'array') continue;
		const after = movedSquares(one.getAttribute('ref') ?? '', movement);
		if (after !== null) one.setAttribute('ref', after);
	}
	for (const [holder, item] of [['mergeCells', 'mergeCell'], ['dataValidations', 'dataValidation']] as const) {
		const list = childIn(root, M, holder);
		if (!list) continue;
		const left = childrenIn(list, M, item).length;
		if (left === 0) list.parentNode?.removeChild(list);
		else list.setAttribute('count', String(left));
	}
}

/** Moves the frozen pane and what is selected with the rows or columns. */
function shiftView(doc: XmlDocument, movement: Movement): void {
	const view = childIn(childIn(rootOf(doc), M, 'sheetViews'), M, 'sheetView');
	if (!view) return;
	for (const selection of childrenIn(view, M, 'selection')) {
		const active = selection.getAttribute('activeCell');
		if (active) {
			const moved = movedCell(refToA1(active), movement);
			selection.setAttribute('activeCell', a1Of(moved.column, moved.row));
		}
		const sqref = selection.getAttribute('sqref');
		if (sqref) {
			const after = movedSquares(sqref, movement) ?? selection.getAttribute('activeCell');
			if (after) selection.setAttribute('sqref', after);
			else selection.removeAttribute('sqref');
		}
	}
	const freeze = freezeOf(doc);
	if (!freeze.columns && !freeze.rows) return;
	const value = movement.kind === 'rows' ? freeze.rows : freeze.columns;
	let after = value;
	if (movement.count > 0) {
		if (movement.at <= value) after = value + movement.count;
	} else after = value - Math.max(0, Math.min(value, movement.at - movement.count - 1) - movement.at + 1);
	setFreeze(doc, movement.kind === 'rows' ? { columns: freeze.columns, rows: after } : { columns: after, rows: freeze.rows });
}

/** Moves the page breaks of a sheet with its rows or columns. */
function shiftBreaks(doc: XmlDocument, movement: Movement): void {
	const holder = childIn(rootOf(doc), M, movement.kind === 'rows' ? 'rowBreaks' : 'colBreaks');
	if (!holder) return;
	const { at } = movement;
	const size = movement.count > 0 ? 0 : -movement.count;
	for (const one of childrenIn(holder, M, 'brk')) {
		// A break is written by the row or column after it, counted from 0.
		const place = Number(one.getAttribute('id') ?? '0') + 1;
		if (movement.count > 0) {
			if (place >= at) one.setAttribute('id', String(place + movement.count - 1));
		} else if (place >= at && place < at + size) one.parentNode?.removeChild(one);
		else if (place >= at + size) one.setAttribute('id', String(place - size - 1));
	}
	const left = childrenIn(holder, M, 'brk').length;
	if (left === 0) holder.parentNode?.removeChild(holder);
	else holder.setAttribute('count', String(left));
}

/** Refuses a change that would cut through a formula that fills several cells at once, as Excel does. */
function checkWholeFormulas(doc: XmlDocument, movement: Movement): void {
	const formulas = elementsIn(rootOf(doc), M, 'f');
	if (formulas.some((one) => one.getAttribute('t') === 'dataTable')) throw new AppError('unsupported', '工作表里有模拟运算表，暂不支持插入或删除它的行列');
	if (movement.count > 0) return;
	const axis = movement.kind === 'rows' ? 'row' : 'column';
	for (const one of formulas) {
		const ref = one.getAttribute('t') === 'array' ? one.getAttribute('ref') : null;
		if (!ref) continue;
		const area = areaOf(ref);
		const first = Math.min(area.first[axis], area.last[axis]);
		const last = Math.max(area.first[axis], area.last[axis]);
		const size = -movement.count;
		const cut = Math.max(0, Math.min(last, movement.at + size - 1) - Math.max(first, movement.at) + 1);
		if (cut > 0 && cut < last - first + 1) throw new AppError('unsupported', '不能只删除数组公式的一部分；请删除整个数组，或保留它');
	}
}

/** Writes every shared formula of a sheet out in full, as the cell it is in means it. A shared formula keeps its text once, at its first cell; the others take theirs from it by position. */
export function writeSharedFormulas(doc: XmlDocument): void {
	const formulas = elementsIn(rootOf(doc), M, 'f').filter((one) => one.getAttribute('t') === 'shared');
	if (formulas.length === 0) return;
	const placeOf = (one: XmlElement): Cell => refToA1((one.parentNode as XmlElement | null)?.getAttribute('r') ?? 'A1');
	const masters = new Map<string, { formula: string; place: Cell }>();
	for (const one of formulas) {
		const text = one.textContent ?? '';
		if (text !== '') masters.set(one.getAttribute('si') ?? '', { formula: text, place: placeOf(one) });
	}
	for (const one of formulas) {
		const master = masters.get(one.getAttribute('si') ?? '');
		if ((one.textContent ?? '') === '' && master) {
			const place = placeOf(one);
			one.textContent = copiedFormula(master.formula, place.row - master.place.row, place.column - master.place.column);
		}
		one.removeAttribute('t');
		one.removeAttribute('ref');
		one.removeAttribute('si');
	}
}

/** Moves everything of a sheet — cells, merges, the frozen pane, what is selected, filters, breaks — as rows or columns are inserted or deleted in it. The text of formulas moves with the workbook, not here. */
export function shiftSheet(doc: XmlDocument, movement: Movement): void {
	checkWholeFormulas(doc, movement);
	writeSharedFormulas(doc);
	if (movement.kind === 'rows') shiftRows(doc, movement);
	else shiftColumns(doc, movement);
	moveSquares(doc, movement);
	shiftBreaks(doc, movement);
	shiftView(doc, movement);
	refreshDimension(doc);
}

/** Changes the text of every formula a sheet holds: in cells, in conditional formats and in validations. */
export function rewriteFormulas(doc: XmlDocument, change: (formula: string) => string): void {
	for (const one of elementsIn(rootOf(doc), M, 'f')) {
		if (one.getAttribute('t') === 'dataTable') continue;
		const text = one.textContent ?? '';
		if (text !== '') one.textContent = change(text);
	}
	for (const name of ['formula', 'formula1', 'formula2', 'formula3']) {
		for (const one of elementsIn(rootOf(doc), M, name)) {
			const text = one.textContent ?? '';
			if (text !== '') one.textContent = change(text);
		}
	}
}

/** A name the workbook gives to cells or a value, with what it stands for; a name of one sheet is read as that sheet means it. */
export type DefinedName = { name: string; refersTo: string; localSheet: number | null; hidden: boolean };

export function definedNamesOf(pkg: DocxPackage): DefinedName[] {
	const workbook = pkg.xml(WORKBOOK);
	if (!workbook) return [];
	return elementsIn(childIn(rootOf(workbook), M, 'definedNames'), M, 'definedName').map((one) => ({
		name: one.getAttribute('name') ?? '',
		refersTo: one.textContent ?? '',
		localSheet: one.getAttribute('localSheetId') === null ? null : Number(one.getAttribute('localSheetId')),
		hidden: one.getAttribute('hidden') === '1',
	}));
}

/** Changes what every name stands for. A name of one sheet is told which sheet it is of; a name of the whole workbook is told none. */
export function rewriteDefinedNames(pkg: DocxPackage, change: (refersTo: string, localSheet: string | null) => string): void {
	const workbook = pkg.xml(WORKBOOK);
	if (!workbook) return;
	const names = sheetsOf(pkg).map((one) => one.name);
	for (const one of elementsIn(childIn(rootOf(workbook), M, 'definedNames'), M, 'definedName')) {
		const text = one.textContent ?? '';
		if (text === '') continue;
		const local = one.getAttribute('localSheetId');
		one.textContent = change(text, local === null ? null : (names[Number(local)] ?? null));
	}
}

/** The parts a part leads to by relationships of a type. */
export function relatedParts(pkg: DocxPackage, part: string, type: string): string[] {
	return pkg.relationshipsOfType(part, type).map((one) => joinPart(part, one.target));
}

/** Moves what a drawing pins to cells — where each picture or chart starts and ends — with the rows or columns. */
export function shiftAnchors(doc: XmlDocument, movement: Movement): void {
	const { at } = movement;
	const size = movement.count > 0 ? 0 : -movement.count;
	const axis = movement.kind === 'rows' ? 'row' : 'col';
	for (const end of ['from', 'to']) {
		for (const holder of elementsIn(doc, XDR, end)) {
			const node = childIn(holder, XDR, axis);
			if (!node) continue;
			// A drawing counts rows and columns from 0.
			const index = Number(node.textContent ?? '0');
			const place = index + 1;
			let after = index;
			if (movement.count > 0) {
				if (place >= at) after = index + movement.count;
			} else if (place >= at + size) after = index - size;
			else if (place >= at) after = at - 1;
			node.textContent = String(after);
		}
	}
}

/** What follows any change of structure: the chain of calculation Excel keeps names cells that moved, so it is dropped and made again when the file opens, and the file says so. */
export function structureChanged(pkg: DocxPackage): void {
	for (const one of pkg.relationshipsOfType(WORKBOOK, CALC_CHAIN_RELATIONSHIP)) {
		const target = pkg.targetOf(WORKBOOK, one.id);
		pkg.removeRelationship(WORKBOOK, one.id);
		if (target) {
			pkg.remove(target);
			pkg.undeclareContentType(target);
		}
	}
	const workbook = pkg.xml(WORKBOOK);
	if (!workbook) return;
	childInOrder(workbook, rootOf(workbook), WORKBOOK_ORDER, 'calcPr').setAttribute('fullCalcOnLoad', '1');
}

/** Inserts or deletes rows or columns in a sheet: the sheet's cells move, and with them every formula in the workbook that points at them, the names, and what is drawn on the sheet. */
export function shiftInWorkbook(pkg: DocxPackage, sheet: string, movement: Movement): void {
	const part = partOfSheet(pkg, sheet);
	if (!part) throw new AppError('unsupported', `工作簿里没有工作表「${sheet}」`);
	const doc = sheetDoc(pkg, part);
	// A table names its cells in a part of its own, which is not moved here.
	if (Number(childIn(rootOf(doc), M, 'tableParts')?.getAttribute('count') ?? '0') > 0) throw new AppError('unsupported', '这张工作表里有表格对象，暂不支持插入或删除行列');
	shiftSheet(doc, movement);
	for (const one of sheetsOf(pkg)) {
		rewriteFormulas(sheetDoc(pkg, one.part), (text) => movedFormula(text, { ...movement, sheet, home: one.name }));
	}
	rewriteDefinedNames(pkg, (text, localSheet) => movedFormula(text, { ...movement, sheet, home: localSheet ?? '' }));
	for (const drawing of relatedParts(pkg, part, DRAWING_RELATIONSHIP)) {
		const doc = pkg.xml(drawing);
		if (!doc) throw new AppError('format-mismatch', `绘图部件 ${drawing} 无法读取`);
		shiftAnchors(doc, movement);
	}
	structureChanged(pkg);
}
