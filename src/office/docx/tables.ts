/**
 * Tables as the plugin's own operations change them. The engine inserts a
 * table and sets its borders and shading; rows and columns added or deleted,
 * cells merged and split, heights, widths and the vertical alignment of a
 * cell are done to the package. Every one of them leaves a grid that is
 * checked: in each row, the cells cover the table's columns exactly once.
 */
import { AppError } from '../../core/contracts';
import { NS, attr, childIn, childrenIn, elementsIn, setAttr, type XmlElement, type XmlDocument } from './package';
import { paragraphById } from './paragraphs';

/** Where a cell is in the grid: its row, the first column it covers and the column after its last one. */
export type CellPlace = { row: number; start: number; end: number };

/** Whether a cell starts a merge downwards, continues one from above, or is in none. */
export type Merge = 'restart' | 'continue' | null;

/** One cell of a row: the element, its place, and its part in a vertical merge. */
export type GridCell = { cell: XmlElement; place: CellPlace; merged: Merge };

export type TableGrid = {
	table: XmlElement;
	/** How many columns the grid declares. */
	columns: number;
	/** The rows, each with its cells from left to right. */
	rows: GridCell[][];
};

/** A cell an operation works on: the cell the caret is in, with its row and its part in a vertical merge. The content of a merge is held by its start, which `mergeStart` finds. */
export type CellAt = { grid: TableGrid; cell: XmlElement; place: CellPlace; merged: Merge; row: number };

/** The children of an element that are Word elements with a name. */
const wordChildren = (element: XmlElement | null, local: string): XmlElement[] => childrenIn(element, NS.w, local);

/** Every table of a part, in document order, including those inside a cell. */
export function tablesIn(doc: XmlDocument | null): XmlElement[] {
	return elementsIn(doc, NS.w, 'tbl');
}

/** The grid of a table: its columns, and each row's cells with the columns they cover. */
export function gridOf(table: XmlElement): TableGrid {
	const columns = wordChildren(childIn(table, NS.w, 'tblGrid'), 'gridCol').length;
	const rows: GridCell[][] = [];
	wordChildren(table, 'tr').forEach((row, index) => {
		let cursor = Number(attr(childIn(childIn(row, NS.w, 'trPr'), NS.w, 'gridBefore'), 'val') ?? 0);
		const cells: GridCell[] = [];
		for (const cell of wordChildren(row, 'tc')) {
			const cellProperties = childIn(cell, NS.w, 'tcPr');
			const span = Number(attr(childIn(cellProperties, NS.w, 'gridSpan'), 'val') ?? 1);
			const merge = childIn(cellProperties, NS.w, 'vMerge');
			cells.push({ cell, place: { row: index, start: cursor, end: cursor + span }, merged: merge ? (attr(merge, 'val') === 'restart' ? 'restart' : 'continue') : null });
			cursor += span;
		}
		rows.push(cells);
	});
	return { table, columns, rows };
}

/** What is wrong with a table's grid: each row must cover the columns exactly once, a continued cell must continue one above it, and a cell holds a paragraph. */
export function gridProblems(grid: TableGrid): string[] {
	const problems: string[] = [];
	grid.rows.forEach((cells, index) => {
		const covered = cells[cells.length - 1]?.place.end ?? 0;
		const after = Number(attr(childIn(childIn(wordChildren(grid.table, 'tr')[index] ?? null, NS.w, 'trPr'), NS.w, 'gridAfter'), 'val') ?? 0);
		if (covered + after !== grid.columns) problems.push(`第 ${index + 1} 行的格子覆盖 ${covered} 列，网格有 ${grid.columns} 列`);
		for (let at = 1; at < cells.length; at++) {
			if (cells[at]!.place.start !== cells[at - 1]!.place.end) problems.push(`第 ${index + 1} 行的格子重叠或有空隙`);
		}
		for (const one of cells) {
			if (one.merged !== 'continue') continue;
			const above = grid.rows[index - 1]?.find((other) => other.place.start === one.place.start && other.place.end === one.place.end);
			if (!above?.merged) problems.push(`第 ${index + 1} 行的续接格子上方没有合并的格子`);
		}
		if (cells.some((one) => wordChildren(one.cell, 'p').length === 0)) problems.push(`第 ${index + 1} 行有一个格子没有段落`);
	});
	return problems;
}

/** The parts that hold tables, by name. */
const TABLE_PART = /^word\/(document|header\d*|footer\d*)\.xml$/;

/** What is wrong with the grid of every table of every part that holds text; empty when all of them stand. */
export function tableProblems(pkg: { xml(name: string): XmlDocument | null; parts: Map<string, unknown> }): string[] {
	const problems: string[] = [];
	for (const name of pkg.parts.keys()) {
		if (!TABLE_PART.test(name)) continue;
		tablesIn(pkg.xml(name)).forEach((table, index) => {
			for (const problem of gridProblems(gridOf(table))) problems.push(`${name} 第 ${index + 1} 个表格：${problem}`);
		});
	}
	return problems;
}

/** The cell of a row exactly as the row holds it: a continuation of a merge too. */
function cellInRow(grid: TableGrid, row: number, column: number): CellAt | null {
	const found = grid.rows[row]?.find((one) => one.place.start <= column && column < one.place.end);
	return found ? { grid, cell: found.cell, place: found.place, merged: found.merged, row } : null;
}

/** The cell of a row that covers a column, as that row holds it: a continuation of a vertical merge too, never a cell of the row above. */
export function cellCovering(grid: TableGrid, row: number, column: number): CellAt | null {
	return cellInRow(grid, row, column);
}

/** The cell an element is in, with its row and its part in a vertical merge; null outside every table. */
export function cellOfElement(node: XmlElement | null | undefined): CellAt | null {
	let cell: XmlElement | null = node ?? null;
	while (cell && !(cell.localName === 'tc' && cell.namespaceURI === NS.w)) cell = cell.parentNode as XmlElement | null;
	const row = cell?.parentNode as XmlElement | null;
	const table = row?.parentNode as XmlElement | null;
	if (!cell || !row || !table || table.localName !== 'tbl') return null;
	const grid = gridOf(table);
	const index = wordChildren(table, 'tr').indexOf(row);
	const found = index < 0 ? undefined : grid.rows[index]?.find((one) => one.cell === cell);
	return found ? cellCovering(grid, index, found.place.start) : null;
}

/** The cell the editor's paragraph is in, found by the id the paragraph saves with; null outside every table. */
export function cellOfParagraph(pkg: Parameters<typeof paragraphById>[0], savedId: string | null): CellAt | null {
	return cellOfElement(savedId ? paragraphById(pkg, savedId)?.element : null);
}

/**
 * Checks the grid of the table an operation changed, row by row: every row
 * must cover the columns of the grid exactly once, and every continued cell
 * must continue one above it. A grid that does not stand it refuses the
 * operation, so that nothing of it is loaded.
 */
function verifyGrid(table: XmlElement): void {
	const problems = gridProblems(gridOf(table));
	if (problems.length > 0) throw new AppError('verify-failed', '改过的表格网格不一致：' + problems.join('；'));
}

/** How many columns the cell covers. */
export const spanOfCell = (at: CellAt): number => spanOf(at.cell);

/** The height of the row the caret is in as written, in twips and by its rule; null when the row has none. */
export function rowHeightOf(at: CellAt): { twips: number; rule: 'auto' | 'atLeast' | 'exact' } | null {
	const height = childIn(childIn(rowsOf(at.grid)[at.row] ?? null, NS.w, 'trPr'), NS.w, 'trHeight');
	const value = attr(height, 'val');
	if (!height || value === null || !/^\d+$/.test(value)) return null;
	const rule = attr(height, 'hRule') ?? 'auto';
	return { twips: Number(value), rule: rule === 'atLeast' || rule === 'exact' ? rule : 'auto' };
}

/** The width of the column the caret's cell starts in, as the grid writes it, in twips; null when it is not written. */
export function columnWidthOf(at: CellAt): number | null {
	return columnWidths(at.grid)[at.place.start] ?? null;
}

/** Where the text of the caret's cell stands: the top, the middle or the bottom; null when it is not set. */
export function verticalAlignOf(at: CellAt): 'top' | 'center' | 'bottom' | null {
	const value = attr(childIn(childIn(mergeStart(at).cell, NS.w, 'tcPr'), NS.w, 'vAlign'), 'val');
	return value === 'top' || value === 'center' || value === 'bottom' ? value : null;
}

/** The order the schema lists the properties of a cell and of a row in. */
const TC_ORDER = ['cnfStyle', 'tcW', 'gridSpan', 'hMerge', 'vMerge', 'tcBorders', 'shd', 'noWrap', 'tcMar', 'textDirection', 'tcFitText', 'vAlign', 'hideMark'];
const TR_ORDER = ['cnfStyle', 'divId', 'gridBefore', 'gridAfter', 'wBefore', 'wAfter', 'cantSplit', 'trHeight', 'tblHeader', 'tblCellSpacing', 'jc', 'hidden'];

/** The document a node of a package belongs to. */
const docOf = (element: XmlElement): XmlDocument => element.ownerDocument as unknown as XmlDocument;

/** The properties element of a cell or a row, made as its first child when missing. */
function propertiesOf(owner: XmlElement, local: 'tcPr' | 'trPr'): XmlElement {
	const existing = childIn(owner, NS.w, local);
	if (existing) return existing;
	const created = docOf(owner).createElementNS(NS.w, `w:${local}`);
	owner.insertBefore(created, owner.firstChild);
	return created;
}

/** The child elements of a node, in order. */
function elementChildren(parent: XmlElement): XmlElement[] {
	const out: XmlElement[] = [];
	for (let index = 0; index < parent.childNodes.length; index++) {
		const child = parent.childNodes.item(index);
		if (child && child.nodeType === 1) out.push(child as XmlElement);
	}
	return out;
}

/** The child of a properties element, put where the schema lists it and made when missing. */
function orderedChild(properties: XmlElement, order: string[], local: string): XmlElement {
	const existing = childIn(properties, NS.w, local);
	if (existing) return existing;
	const created = docOf(properties).createElementNS(NS.w, `w:${local}`);
	const rank = order.indexOf(local);
	const next = elementChildren(properties).find((one) => order.indexOf(one.localName ?? '') > rank);
	properties.insertBefore(created, next ?? null);
	return created;
}

/** A Word attribute of a child of a properties element, set or taken away. */
function setProperty(owner: XmlElement, local: 'tcPr' | 'trPr', order: string[], child: string, name: string, value: string | null): void {
	const element = orderedChild(propertiesOf(owner, local), order, child);
	setAttr(docOf(owner), element, name, value);
}

function setSpan(cell: XmlElement, span: number): void {
	const properties = propertiesOf(cell, 'tcPr');
	const element = orderedChild(properties, TC_ORDER, 'gridSpan');
	if (span > 1) setAttr(docOf(cell), element, 'val', String(span));
	else element.parentNode?.removeChild(element);
}

const spanOf = (cell: XmlElement): number => Number(attr(childIn(childIn(cell, NS.w, 'tcPr'), NS.w, 'gridSpan'), 'val') ?? 1);

function setMerge(cell: XmlElement, merged: Merge): void {
	const properties = propertiesOf(cell, 'tcPr');
	const existing = childIn(properties, NS.w, 'vMerge');
	if (merged === null) existing?.parentNode?.removeChild(existing);
	else setAttr(docOf(cell), orderedChild(properties, TC_ORDER, 'vMerge'), 'val', merged === 'restart' ? 'restart' : null);
}

/** A paragraph with nothing in it, as a cell must end with one. */
const emptyParagraph = (doc: XmlDocument): XmlElement => doc.createElementNS(NS.w, 'w:p');

/** The width of a cell or of a grid column as written, in twips; null when it is not written, or written in another unit. */
function twipsOf(element: XmlElement | null): number | null {
	if (!element || (element.localName === 'tcW' && attr(element, 'type') !== 'dxa')) return null;
	const value = attr(element, 'w');
	return value !== null && /^\d+$/.test(value) ? Number(value) : null;
}

/** The width of each column of the grid as written, in twips. */
const columnWidths = (grid: TableGrid): Array<number | null> => wordChildren(childIn(grid.table, NS.w, 'tblGrid'), 'gridCol').map((one) => twipsOf(one));

/** Whether a paragraph holds nothing but its properties. */
const isEmpty = (paragraph: XmlElement): boolean => elementChildren(paragraph).every((one) => one.localName === 'pPr');

/** Moves what a cell holds to the end of another cell; the emptied cell keeps one empty paragraph. */
function moveContent(from: XmlElement, to: XmlElement): void {
	const mine = wordChildren(to, 'p');
	const last = mine[mine.length - 1];
	// The receiving cell's empty last paragraph makes way for what comes in after it.
	if (last && isEmpty(last)) last.parentNode?.removeChild(last);
	for (const paragraph of wordChildren(from, 'p')) to.appendChild(paragraph);
	from.appendChild(emptyParagraph(docOf(to)));
}

function refuse(reason: string): never {
	throw new AppError('unsupported', reason);
}

/** The cell of the same row that ends where this one starts, or starts where this one ends. */
function beside(at: CellAt, direction: 'left' | 'right'): CellAt | null {
	const edge = direction === 'left' ? at.place.start : at.place.end;
	const found = at.grid.rows[at.row]?.find((one) => (direction === 'left' ? one.place.end : one.place.start) === edge);
	return found ? { grid: at.grid, cell: found.cell, place: found.place, merged: found.merged, row: at.row } : null;
}

/** The cell of the row above or below that covers the same columns, as that row holds it. */
function verticalNeighbour(at: CellAt, direction: 'above' | 'below'): CellAt | null {
	const row = at.row + (direction === 'below' ? 1 : -1);
	const found = cellInRow(at.grid, row, at.place.start);
	return found && found.place.start === at.place.start && found.place.end === at.place.end ? found : null;
}

/** The start of the vertical merge a cell belongs to: itself when it is in none. */
export function mergeStart(at: CellAt): CellAt {
	return at.merged === 'continue' && at.row > 0 ? mergeStart(cellInRow(at.grid, at.row - 1, at.place.start) ?? at) : at;
}

/** The cells continued from a start cell, from the row below it to the end of the merge. */
export function mergeContinuations(at: CellAt): CellAt[] {
	const out: CellAt[] = [];
	for (let row = at.row + 1; ; row++) {
		const found = cellInRow(at.grid, row, at.place.start);
		if (!found || found.merged !== 'continue' || found.place.end !== at.place.end) return out;
		out.push(found);
	}
}

/**
 * Merges the cell with the one next to it. Sideways, the two become one cell
 * that spans both and holds what each held; upwards or downwards, the upper
 * cell starts a merge the lower one continues, and what the lower one held
 * moves up. A cell that is part of a vertical merge does not merge sideways:
 * it is split first. Gives the cell that now holds what both held.
 */
export function mergeCells(at: CellAt, direction: 'left' | 'right' | 'above' | 'below'): CellAt {
	if (direction === 'left' || direction === 'right') {
		if (at.merged) refuse('纵向合并的格子不能横向合并，请先取消纵向合并');
		const other = beside(at, direction);
		if (!other) refuse(direction === 'left' ? '左边没有可以合并的格子' : '右边没有可以合并的格子');
		if (other.merged) refuse('要合并的格子属于纵向合并，请先取消纵向合并');
		const keeper = direction === 'left' ? other : at;
		const gone = direction === 'left' ? at : other;
		setSpan(keeper.cell, spanOf(keeper.cell) + spanOf(gone.cell));
		// The width is both widths when each is written in twips.
		const widths = [keeper, gone].map((one) => twipsOf(childIn(childIn(one.cell, NS.w, 'tcPr'), NS.w, 'tcW')));
		if (widths[0] != null && widths[1] != null) setProperty(keeper.cell, 'tcPr', TC_ORDER, 'tcW', 'w', String(widths[0] + widths[1]));
		moveContent(gone.cell, keeper.cell);
		gone.cell.parentNode?.removeChild(gone.cell);
		verifyGrid(at.grid.table);
		return cellOfElement(keeper.cell) ?? at;
	}
	const start = mergeStart(at);
	// Downwards, the merge grows by the row after its last one; upwards, by the row before its start.
	const foot = mergeContinuations(start).at(-1) ?? start;
	const other = direction === 'above' ? verticalNeighbour(start, 'above') : verticalNeighbour(foot, 'below');
	if (!other) refuse(direction === 'above' ? '上边没有可以合并的格子' : '下边没有可以合并的格子');
	const upper = direction === 'above' ? mergeStart(other) : start;
	const lower = direction === 'above' ? start : other;
	moveContent(lower.cell, upper.cell);
	setMerge(upper.cell, 'restart');
	setMerge(lower.cell, 'continue');
	verifyGrid(at.grid.table);
	return cellOfElement(upper.cell) ?? upper;
}

/**
 * Splits a cell. Sideways it becomes the number of cells asked for, its
 * content staying in the first and the others empty; a cell merged downwards
 * becomes one cell per row again, its content staying in the top one.
 */
export function splitCells(at: CellAt, ask: { columns?: number; rows?: boolean }): void {
	const start = mergeStart(at);
	if (ask.rows) {
		if (!start.merged) refuse('这个格子没有纵向合并');
		for (const one of mergeContinuations(start)) setMerge(one.cell, null);
		setMerge(start.cell, null);
	}
	if (ask.columns === undefined || ask.columns < 2) {
		if (ask.rows) verifyGrid(at.grid.table);
		return;
	}
	if (start.merged) refuse('纵向合并的格子不能横向拆分，请先取消纵向合并');
	const span = spanOf(start.cell);
	if (ask.columns > span) refuse(`这个格子只跨 ${span} 列，不能分成 ${ask.columns} 列`);
	const doc = docOf(start.cell);
	const each = Math.floor(span / ask.columns);
	const extra = span % ask.columns;
	let anchor = start.cell;
	for (let index = 0; index < ask.columns; index++) {
		const share = each + (index < extra ? 1 : 0);
		if (index === 0) {
			setSpan(start.cell, share);
			continue;
		}
		const cell = doc.createElementNS(NS.w, 'w:tc');
		// The properties of the first cell, without its width and its part in a merge: those are the first cell's own.
		const properties = childIn(start.cell, NS.w, 'tcPr')?.cloneNode(true) as XmlElement | null;
		if (properties) {
			for (const local of ['tcW', 'vMerge']) childIn(properties, NS.w, local)?.parentNode?.removeChild(childIn(properties, NS.w, local)!);
			cell.appendChild(properties);
		}
		cell.appendChild(emptyParagraph(doc));
		setSpan(cell, share);
		anchor.parentNode?.insertBefore(cell, anchor.nextSibling);
		anchor = cell;
	}
	verifyGrid(at.grid.table);
}

/** A cell with nothing in it but a paragraph, covering one column, with the width given when it is in twips. */
function newCell(doc: XmlDocument, width: number | null, merged: Merge): XmlElement {
	const cell = doc.createElementNS(NS.w, 'w:tc');
	if (width !== null) {
		const properties = propertiesOf(cell, 'tcPr');
		const size = orderedChild(properties, TC_ORDER, 'tcW');
		setAttr(doc, size, 'w', String(width));
		setAttr(doc, size, 'type', 'dxa');
	}
	if (merged) setMerge(cell, merged);
	cell.appendChild(emptyParagraph(doc));
	return cell;
}

/** The rows of a table as elements. */
const rowsOf = (grid: TableGrid): XmlElement[] => wordChildren(grid.table, 'tr');

/** The width of a cell as written in twips, or of a column of the grid when it is written otherwise. */
const widthOf = (cell: XmlElement, fallback: number | null): number | null => twipsOf(childIn(childIn(cell, NS.w, 'tcPr'), NS.w, 'tcW')) ?? fallback;

/** The table's own width as written, in twips and as an element to change, or null when it is not in twips. */
function tableWidth(table: XmlElement): { element: XmlElement; value: number } | null {
	const element = childIn(childIn(table, NS.w, 'tblPr'), NS.w, 'tblW');
	return element && attr(element, 'type') === 'dxa' && /^\d+$/.test(attr(element, 'w') ?? '') ? { element, value: Number(attr(element, 'w')) } : null;
}

/**
 * Puts a row next to the row the caret is in, with the cells that row has,
 * empty. A cell put inside a vertical merge continues it, as Word's does; a
 * cell put beside a merge is a plain one.
 */
export function insertRow(at: CellAt, side: 'above' | 'below'): void {
	const row = rowsOf(at.grid)[at.row];
	if (!row) refuse('找不到光标所在的行');
	const doc = docOf(row);
	const widths = columnWidths(at.grid);
	const added = doc.createElementNS(NS.w, 'w:tr');
	for (const one of at.grid.rows[at.row] ?? []) {
		const inner = cellInRow(at.grid, at.row + (side === 'below' ? 1 : -1), one.place.start);
		const inside = one.merged !== null && inner !== null && inner.merged !== null && inner.place.start === one.place.start;
		added.appendChild(newCell(doc, widthOf(one.cell, widths[one.place.start] ?? null), inside ? 'continue' : null));
		setSpan(added.lastChild as XmlElement, one.place.end - one.place.start);
	}
	row.parentNode?.insertBefore(added, side === 'above' ? row : row.nextSibling);
	verifyGrid(at.grid.table);
}

/** Takes the row away. A merge that started in it starts in its next row instead, and one that ended in it ends in the row before. */
export function deleteRow(at: CellAt): void {
	const row = rowsOf(at.grid)[at.row];
	if (!row) refuse('找不到光标所在的行');
	if (rowsOf(at.grid).length === 1) refuse('最后一行不能删除，请删除整个表格');
	for (const one of at.grid.rows[at.row] ?? []) {
		if (one.merged === 'restart') {
			const next = cellInRow(at.grid, at.row + 1, one.place.start);
			if (next?.merged === 'continue') setMerge(next.cell, 'restart');
		}
	}
	// A merge that ended in the row: its start is above, and the row after the one that goes does not continue it.
	for (const one of at.grid.rows[at.row - 1] ?? []) {
		if (one.merged === 'restart' && at.grid.rows[at.row + 1]?.find((item) => item.place.start === one.place.start)?.merged !== 'continue') setMerge(one.cell, null);
	}
	row.parentNode?.removeChild(row);
	verifyGrid(at.grid.table);
}

/** The number of the column a column operation works on: where the caret's cell starts, or ends. */
const columnAt = (at: CellAt, side: 'left' | 'right'): number => (side === 'left' ? at.place.start : at.place.end);

/**
 * Puts a column next to the caret's cell. A cell the new column cuts through
 * spans it too; otherwise each row gets an empty cell there, with the width
 * of the column beside it.
 */
export function insertColumn(at: CellAt, side: 'left' | 'right'): void {
	const column = columnAt(at, side);
	const doc = docOf(at.grid.table);
	const widths = columnWidths(at.grid);
	const width = widths[Math.min(column, widths.length - 1)] ?? null;
	const gridCols = wordChildren(childIn(at.grid.table, NS.w, 'tblGrid'), 'gridCol');
	const added = gridCols[0]?.cloneNode(false) as XmlElement | null;
	if (added) {
		if (width !== null) setAttr(doc, added, 'w', String(width));
		// Before the column it is put in front of; at the end of the grid when there is none.
		childIn(at.grid.table, NS.w, 'tblGrid')?.insertBefore(added, gridCols[column] ?? null);
	}
	const total = tableWidth(at.grid.table);
	if (total && width !== null) setAttr(doc, total.element, 'w', String(total.value + width));
	rowsOf(at.grid).forEach((row, index) => {
		const cut = at.grid.rows[index]?.find((one) => one.place.start < column && column < one.place.end);
		if (cut) {
			setSpan(cut.cell, spanOf(cut.cell) + 1);
			return;
		}
		const before = at.grid.rows[index]?.find((one) => one.place.end === column);
		const after = at.grid.rows[index]?.find((one) => one.place.start === column);
		const cell = newCell(doc, width, null);
		if (before) before.cell.parentNode?.insertBefore(cell, before.cell.nextSibling);
		else if (after) after.cell.parentNode?.insertBefore(cell, after.cell);
		else row.appendChild(cell);
	});
	verifyGrid(at.grid.table);
}

/** Takes the column the caret's cell starts in away: a cell that spans it loses one column, a cell that is only it goes. The last column takes the table with it. */
export function deleteColumn(at: CellAt): void {
	const column = at.place.start;
	if (at.grid.columns <= 1) {
		at.grid.table.parentNode?.removeChild(at.grid.table);
		return;
	}
	const doc = docOf(at.grid.table);
	const widths = columnWidths(at.grid);
	const gridCols = wordChildren(childIn(at.grid.table, NS.w, 'tblGrid'), 'gridCol');
		gridCols[column]?.parentNode?.removeChild(gridCols[column]);
	const total = tableWidth(at.grid.table);
	if (total && widths[column] !== null && widths[column] !== undefined) setAttr(doc, total.element, 'w', String(Math.max(0, total.value - widths[column])));
	for (const cells of at.grid.rows) {
		const one = cells.find((item) => item.place.start <= column && column < item.place.end);
		if (!one) continue;
		if (spanOf(one.cell) > 1) setSpan(one.cell, spanOf(one.cell) - 1);
		else one.cell.parentNode?.removeChild(one.cell);
	}
	verifyGrid(at.grid.table);
}

/** The height of the row the caret is in, in twips and by a rule, or none. */
export function setRowHeight(at: CellAt, twips: number | null, rule: 'auto' | 'atLeast' | 'exact' = 'atLeast'): void {
	const row = rowsOf(at.grid)[at.row];
	if (!row) refuse('找不到光标所在的行');
	if (twips === null) {
		childIn(propertiesOf(row, 'trPr'), NS.w, 'trHeight')?.parentNode?.removeChild(childIn(propertiesOf(row, 'trPr'), NS.w, 'trHeight')!);
		return;
	}
	setProperty(row, 'trPr', TR_ORDER, 'trHeight', 'val', String(twips));
	setProperty(row, 'trPr', TR_ORDER, 'trHeight', 'hRule', rule);
}

/** The width of the column the caret's cell starts in, in twips; a cell that spans columns grows or shrinks with it. */
export function setColumnWidth(at: CellAt, twips: number): void {
	const column = at.place.start;
	const doc = docOf(at.grid.table);
	const widths = columnWidths(at.grid);
	const before = widths[column] ?? 0;
	const gridCol = wordChildren(childIn(at.grid.table, NS.w, 'tblGrid'), 'gridCol')[column];
	if (gridCol) setAttr(doc, gridCol, 'w', String(twips));
	const total = tableWidth(at.grid.table);
	if (total && widths[column] !== null) setAttr(doc, total.element, 'w', String(Math.max(0, total.value + twips - before)));
	for (const cells of at.grid.rows) {
		const one = cells.find((item) => item.place.start <= column && column < item.place.end);
		if (!one) continue;
		const width = twipsOf(childIn(childIn(one.cell, NS.w, 'tcPr'), NS.w, 'tcW'));
		if (width === null) continue;
		setProperty(one.cell, 'tcPr', TC_ORDER, 'tcW', 'w', String(Math.max(0, width + twips - before)));
	}
}

/** Where the text of a cell stands: the top, the middle or the bottom of the cell. A merged cell is aligned as a whole. */
export function setVerticalAlign(at: CellAt, value: 'top' | 'center' | 'bottom' | null): void {
	const start = mergeStart(at);
	setProperty(start.cell, 'tcPr', TC_ORDER, 'vAlign', 'val', value);
	for (const one of mergeContinuations(start)) setProperty(one.cell, 'tcPr', TC_ORDER, 'vAlign', 'val', value);
}
