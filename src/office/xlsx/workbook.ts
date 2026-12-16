/**
 * A workbook as a tab shows it: the engine that edits its cells, and what the
 * engine cannot do, done in the file itself.
 *
 * Inserting a row, freezing a header, changing a width, adding a sheet or
 * naming one again are made in the package after the engine has written it,
 * and the changed file is opened in the engine in place of the old one, so
 * that what the user sees is what the file holds. Each such change keeps the
 * file as it was before it, so it can be undone across the reopening, where
 * the engine's own history ends.
 *
 * Edits made here go to the engine as one batch, and only after the engine
 * has said it would take the whole batch: a paste over cells that cannot be
 * written changes nothing, where writing cell by cell would leave half.
 */
import type { XlsxAsyncEditorApi, XlsxPluginCellCommit, XlsxPluginCommitDecision } from '@betteroffice/xlsx-react';
import type { NumberFormatMutation, RangeStylePatch, XlsxCellAddress, XlsxCellValue, XlsxEditStep, XlsxRangeTarget, XlsxUnevaluatedCell } from '@betteroffice/xlsx';
import { AppError } from '../../core/contracts';
import { DocxPackage, type XmlDocument } from '../docx/package';
import { a1Of } from './sheet-cells';
import { copiedFormula, moved, quotedWhenNeeded, readReference, type Reference } from './formula';
import type { Recalculation } from './recalc';
import { EngineCells, WorkbookView } from './plugin';
import { anchorBetween, chartById, chartsOn, colored, insertChart as insertChartIn, placeChart, refreshCache, removeChart, seriesFrom, writeChart, type ChartAnchor, type ChartKind, type ChartSource, type LegendPlace, type SheetChart } from './charts';
import {
	AGGREGATE_LABELS,
	adoptCopiedPivots,
	allPivots,
	insertPivot as insertPivotIn,
	movePivotSources,
	pivotAt,
	pivotById,
	pivotsOn,
	pruneCaches,
	refreshPivot as refreshPivotIn,
	removePivot as removePivotIn,
	shiftProblem,
	shiftReports,
	sourceProblem,
	staleOf,
	writePivot as writePivotIn,
	type PivotModel,
	type SheetPivot,
} from './pivot';
import { applyFilter, clearFilter as removeFilter, distinctValues, filterArea, hiddenByFilter, hiddenRowsOf, readFilter, type FilterColumn, type FilterState } from './filter';
import { columnTitles, hasHeader, sortedArea, sortRows, type SortKey } from './sort';
import { describeRule, firstRefusal, listValues, refusalFor, ruleFor, setValidation as writeValidation, validationsOf, type Commit, type KeptValidation, type Rule as InputRule } from './validation';
import {
	LAST_COLUMN,
	LAST_ROW,
	areaName,
	areaOf,
	arrayAreasOf,
	columnWidthOf,
	definedNamesOf,
	freezeOf,
	mergesOf,
	movedArea,
	overlapping,
	rowHeightOf,
	setColumnWidths,
	setFreeze,
	setRowHeights,
	sheetDoc,
	sheetsOf,
	shiftInWorkbook,
	usedAreaOf,
	type Area,
	type DefinedName,
	type Movement,
} from './sheets';
import { COMPARISONS, addRule, removeRules, rulesIn, type KeptRule, type Rule } from './conditions';
import {
	activateSheet,
	activeSheetIndex,
	copySheet,
	definedNameProblem,
	deleteSheet,
	insertSheet,
	moveSheet,
	removeDefinedName,
	renameSheet,
	setDefinedName,
	setSheetState,
	sheetLocked,
	sheetNameProblem,
	structureLocked,
} from './structure';
import { filedCells, formatsOf } from './styles';

export type SheetInfo = { index: number; id: string; name: string; visibility: 'visible' | 'hidden' | 'veryHidden' | 'unknown'; editable: boolean };
/** A cell by its row and column, from 0 as the engine counts them. */
export type Point = { row: number; column: number };
/** A rectangle of cells by its first and last cell. */
export type Rectangle = { first: Point; last: Point };
export type Selection = { sheet: SheetInfo; cells: Rectangle | null; active: Point | null; chart: string | null };
export type CellRead = { a1: string; row: number; column: number; value: XlsxCellValue; formula: string | null; displayText: string };
/** Where to be after the file was opened again: the sheet by name, or by its place when it has none. */
export type Plan = { sheet: string | null; index: number; cells: Rectangle | null; active: Point | null };
/** How a cell looks: its font and size, whether it is bold or italic, the colour of its text and of its fill, its two alignments and whether it wraps; what is null is at its default. */
export type Look = { font: string | null; size: number | null; bold: boolean; italic: boolean; textColor: string | null; fillColor: string | null; horizontal: string | null; vertical: string | null; wrap: boolean };
export type FreezeMode = 'rows' | 'columns' | 'at' | 'none';
/** What a sort would be made of, as a control shows it before it is made: the rows, whether the first is a heading, and what each column is called. */
export type SortPlan = { area: Area; header: boolean; titles: string[] };
/** The filter of a sheet as a control shows it; `unreadable` when its conditions are of a kind this cannot read, made by another program. */
export type FilterView = FilterState & { unreadable: boolean };

/** A formula the engine did not compute, as it says of it: where the cell is, and the functions it names that cannot run. */
export type Uncomputed = { address: string; functions: string[] };
/**
 * What the engine says of the formulas it could not compute, as its last answer told of the workbook. Addresses are as a person
 * writes them, `明细!H5`; a formula's own error — `#DIV/0!`, `#NAME?` — is a value the cell shows, and not among these.
 */
export type Calculation = {
	/** Cells that refer to each other around a circle; the engine stops at them and gives them 0. */
	cycle: string[];
	/** Cells beyond what one recalculation may compute, which keep what they showed: their results may be stale. */
	limited: string[];
	/** Formulas not computed at all — external data, script functions, names the engine does not know — which keep what the file stored. */
	uncomputed: Uncomputed[];
	/** Whether the last recalculation ran out of its budget. */
	exhausted: boolean;
	/** Whether the results of a change made in the file could not be computed again: they may be stale until the workbook is recalculated whole. */
	unrefreshed: boolean;
};

/** What a recalculation of the whole workbook came to. */
export type RecalcReport = Calculation & {
	/** Parts the core wrote differently from what the workbook holds. */
	warnings: Recalculation['warnings'];
};

/** The cells an answer of the engine names: by the engine's id of their sheet. */
type NamedCells = { cycleCells: readonly XlsxCellAddress[]; limitedCells: readonly XlsxCellAddress[]; unevaluatedCells?: readonly XlsxUnevaluatedCell[] };

/** A cell the engine names, as a person writes it: `H5` on its sheet. */
const placeOf = (cell: XlsxCellAddress, names: ReadonlyMap<string, string>): string => `${quotedWhenNeeded(names.get(cell.sheetId) ?? '')}!${cell.a1}`;

/** Two addresses as of one cell, whichever case and quotes they are written with. */
const samePlace = (one: string, other: string): boolean => one.replace(/'/g, '').toLowerCase() === other.replace(/'/g, '').toLowerCase();

type Step = { label: string; before: Uint8Array; after: Uint8Array };
type CopiedCell = { value: XlsxCellValue; formula: string | null; numberFormat: string | null; patch: RangeStylePatch };
/** Cells kept to be given to others: where they were, their size, and what each holds and looks like. */
type Copied = { sheet: string; at: Point; rows: number; columns: number; cells: CopiedCell[][] };
type CommandResult = { ok: true; status: string } | { ok: false; failure: { code: string; message: string } };

/** How many files back a workbook keeps for undoing; each is the whole file as it was. */
const HISTORY_LIMIT = 40;

/** What a refusal of the engine says to the user. */
const REFUSALS: Record<string, (message: string) => string> = {
	'stale-version': () => '表格在这期间有了变化，没有写入；请看一眼再试一次',
	'missing-target': () => '要写入的单元格不在工作表里',
	'content-mismatch': () => '单元格里的内容与预期的不一样，没有写入',
	'overlapping-steps': () => '同一次修改里有两处改到了同一个单元格',
	'locked-target': (message) => `有单元格不能写入（合并区域的从属格、数组公式，或受保护的工作表）：${message}`,
	'read-only': () => '只读显示不能修改；请在标签页中打开后编辑',
	unsupported: (message) => `编辑器不支持这种修改：${message}`,
	'invalid-step': (message) => `修改的内容无效：${message}`,
	'limit-exceeded': () => '这次修改的范围太大',
};

const ENGINE_ERRORS: Record<string, string> = {
	'unsupported-command': '编辑器还不支持这个操作',
	'read-only': '只读显示不能修改；请在标签页中打开后编辑',
	'no-document': '还没有打开工作簿',
	'editor-unavailable': '编辑器尚未就绪',
	'document-loading': '工作簿还在装载',
	'sheet-protected': '这张工作表受保护',
	'cell-selection-required': '请先选中单元格',
	'unsupported-selection': '现在选中的内容不能用于这个操作',
	'multiple-cells-required': '请先选中多个单元格',
	'multiple-rows-required': '请先选中多行',
	'multiple-columns-required': '请先选中多列',
	'no-merged-cells': '选中的单元格没有合并',
	'nothing-to-undo': '没有可以撤销的操作',
	'nothing-to-redo': '没有可以重做的操作',
	'invalid-arguments': '这个操作的参数无效',
	'permission-denied': '现在不能运行这个操作',
	'last-sheet': '这是最后一张工作表',
};

/** The engine's cell: a row and a column, from 0. */
type EngineCell = { row: number; col: number };

/** The rectangle a selection of the engine covers, whichever of its cells was first. */
export function rectangleOf(cells: EngineCells): Rectangle | null {
	if (!cells) return null;
	const rows = [cells.anchor.row, cells.focus.row];
	const columns = [cells.anchor.col, cells.focus.col];
	if (cells.range) {
		rows.push(cells.range.top, cells.range.bottom);
		columns.push(cells.range.left, cells.range.right);
	}
	return { first: { row: Math.min(...rows), column: Math.min(...columns) }, last: { row: Math.max(...rows), column: Math.max(...columns) } };
}

/** The engine's writing of a rectangle: its corners by row and column. */
const engineRange = (rect: Rectangle): { kind: 'rowCol'; start: EngineCell; end: EngineCell } => ({ kind: 'rowCol', start: { row: rect.first.row, col: rect.first.column }, end: { row: rect.last.row, col: rect.last.column } });

/** A rectangle after rows or columns were inserted or deleted in its sheet; null when nothing of it is left. */
function movedRectangle(rect: Rectangle, movement: Movement): Rectangle | null {
	const reference: Reference = {
		sheet: '',
		from: { row: rect.first.row + 1, column: rect.first.column + 1, rowFixed: false, columnFixed: false },
		to: { row: rect.last.row + 1, column: rect.last.column + 1, rowFixed: false, columnFixed: false },
	};
	const after = moved(reference, { ...movement, sheet: '', home: '' });
	return after?.to ? { first: { row: after.from.row - 1, column: after.from.column - 1 }, last: { row: after.to.row - 1, column: after.to.column - 1 } } : null;
}

/** Where one cell is after such a change; one that was deleted is the first after those taken. */
function movedPoint(point: Point, movement: Movement): Point {
	const rect = movedRectangle({ first: point, last: point }, movement);
	if (rect) return rect.first;
	const after = movement.at - 1;
	return movement.kind === 'rows' ? { row: after, column: point.column } : { row: point.row, column: after };
}

/** Whether two selections of the engine are of the same sheet and the same rectangle, whichever of its cells was first. */
function sameSelection(one: WorkbookView['selection'], other: NonNullable<WorkbookView['selection']>): boolean {
	if (!one || one.sheetId !== other.sheetId || !one.cells || !other.cells) return false;
	const a = rectangleOf(one.cells);
	const b = rectangleOf(other.cells);
	return !!a && !!b && a.first.row === b.first.row && a.first.column === b.first.column && a.last.row === b.last.row && a.last.column === b.last.column;
}

/** Where to be after a change that did not move anything. */
const Plan = {
	keep: (selection: Selection | null): Plan => ({ sheet: selection?.sheet.name ?? null, index: selection?.sheet.index ?? 0, cells: selection?.cells ?? null, active: selection?.active ?? null }),
};

/** What is said while a change made through the document is at work, and of a cell that may not be written then. */
const BUSY_REASON = '工作簿正在完成上一步改动，稍候再输入';

/** What each kind of chart is called. */
const CHART_KINDS: Record<ChartKind, string> = { bar: '柱形图', line: '折线图', pie: '饼图' };

export class WorkbookDocument {
	/** What the editor tells of where the user is, and how to move them. */
	readonly view = new WorkbookView();	private api: XlsxAsyncEditorApi | null = null;
	private loader: ((bytes: Uint8Array) => Promise<void>) | null = null;
	/** Told just before the editor is asked to show another workbook in place of this one: what takes the grid's room makes way, as the grid paints the workbook, and says it is shown, only where it has room. */
	private readonly reloading = new Set<() => void>();
	/** The file as it was last opened in the engine, opened as a package: what it says of structure is read from it. */
	private opened: DocxPackage | null = null;
	/** The rectangles of the file last opened that a gesture of the user's must not write after their first cell — merged cells, and those one formula fills at once — by sheet, read from the file when a sheet is first asked of. */
	private blocked: { source: DocxPackage | null; sheets: Map<string, Array<{ area: Area; kind: 'merged' | 'array' }>> } = { source: null, sheets: new Map() };
	private loaded: Uint8Array = new Uint8Array(0);
	/** Whether the engine made a change since the file was opened, as its own history says. */
	private edited = false;
	private sheets: SheetInfo[] = [];
	private past: Step[] = [];
	private future: Step[] = [];
	private clipboard: Copied | null = null;
	private readonly listeners = new Set<() => void>();
	private working = false;
	/** Whether what the editor holds is going — a change in the file was read from it and is about to replace it — from when what would be written to it would be lost. */
	private replacing = false;
	private refreshing = false;
	private resolveReady: () => void = () => undefined;
	private readonly readyPromise: Promise<void>;
	/** What the engine last said of the formulas it could not compute. */
	private calculation: Calculation = { cycle: [], limited: [], uncomputed: [], exhausted: false, unrefreshed: false };
	/** Where a whole workbook is recalculated apart from the editor; null where it cannot be. */
	private recalculator: ((bytes: Uint8Array) => Promise<Recalculation>) | null = null;
	/** How the mount says the user is typing in the editor, which a read of it would end. */
	private typing: (() => boolean) | null = null;
	/** The filters of the sheets while the workbook is open: which rows each hid, as the file does not say. */
	private readonly filters = new Map<string, FilterState>();
	/** Why the last of the user's gestures that would write a cell was refused by a rule of the file; the editor says nothing of why it refused. */
	private refusalNote: string | null = null;
	/** Why what each pivot table shows is out of date, by the part of its definition, as the last read of the file said. */
	private readonly pivotStales = new Map<string, string>();
	/** Whether the file holds pivot tables, so that their data is looked at again after a change; nothing is read of the engine where it holds none. */
	private hasPivots = false;
	private lastSeen = '';
	private statusTimer: number | null = null;

	constructor(readonly readOnly: boolean, private readonly changed: () => void) {
		this.readyPromise = new Promise((resolve) => {
			this.resolveReady = resolve;
		});
		this.view.watch = () => {
			// The editor's events change where the user is, and nothing that is read from it: a read of the engine ends the typing under way, as
			// every call of its API runs after pending input, which it commits and closes. The controls are told, and show what the plugin keeps.
			this.notify();
			// A refusal is about the cell it was made in: once the user is on other cells, it is not said any more.
			const seen = this.selectionKey();
			if (seen !== this.lastSeen) {
				this.lastSeen = seen;
				this.refusalNote = null;
			}
			// What the user typed in the grid is the engine's own; of a circle it made, or a formula it could not compute, only a read says — made
			// once they are not typing.
			this.askOfCalculation();
		};
		this.view.editable = (cell) => this.cellEditable(cell.sheetId, cell.row, cell.col);
		this.view.commit = (commit) => this.decideCommit(commit);
	}

	/** Where a whole workbook is recalculated apart from the editor; null where the device cannot. */
	setRecalculator(run: ((bytes: Uint8Array) => Promise<Recalculation>) | null): void {
		this.recalculator = run;
	}

	/** How the mount tells that the user is typing in the editor. */
	setTypingProbe(probe: (() => boolean) | null): void {
		this.typing = probe;
	}

	whenReady(): Promise<void> {
		return this.readyPromise;
	}

	get ready(): boolean {
		return this.api !== null;
	}

	get busy(): boolean {
		return this.working;
	}

	/** The file the editor is opened with first. */
	async openedWith(bytes: Uint8Array): Promise<void> {
		this.loaded = new Uint8Array(bytes);
		this.opened = await DocxPackage.open(this.loaded);
		this.notePivots(this.opened);
	}

	/** Where the editor opens other bytes, as the document needs after a change made in the file. */
	setLoader(loader: ((bytes: Uint8Array) => Promise<void>) | null): void {
		this.loader = loader;
	}

	/**
	 * The editor has the workbook on screen; again after each reopening. `shown` is the file the editor was last asked to show: where it shows it
	 * after all, late, the document is of that file, as the editor is.
	 */
	attach(api: XlsxAsyncEditorApi, shown?: Uint8Array | null): void {
		this.api = api;
		if (shown) void this.adopt(shown);
		void this.refresh().then(() => this.resolveReady(), () => this.resolveReady());
	}

	/** Is of the file the editor shows after a reopening, as nothing is edited in it yet; what it says of structure is read again. */
	private async adopt(shown: Uint8Array): Promise<void> {
		this.loaded = shown;
		this.edited = false;
		const one = await DocxPackage.open(shown).catch(() => null);
		if (this.loaded !== shown) return;
		this.opened = one;
		if (one) this.notePivots(one);
		this.notify();
	}

	subscribe(listener: () => void): () => void {
		this.listeners.add(listener);
		return () => this.listeners.delete(listener);
	}

	/** Told just before the editor is asked to show another workbook in place of this one. */
	onReload(listener: () => void): () => void {
		this.reloading.add(listener);
		return () => {
			this.reloading.delete(listener);
		};
	}

	private notify(): void {
		for (const one of this.listeners) one();
	}

	/** The engine's API, once it has the workbook; an error that says so until then. */
	engine(): XlsxAsyncEditorApi {
		if (!this.api) throw new AppError('engine-unavailable', '表格引擎尚未就绪');
		return this.api;
	}

	/** Reads the sheets again and tells the controls. */
	private async refresh(): Promise<void> {
		if (this.refreshing || !this.api) return;
		this.refreshing = true;
		try {
			this.sheets = await this.catalog();
		} catch {
			// Between a file going and the next one showing there is nothing to read yet.
		} finally {
			this.refreshing = false;
		}
		this.notify();
	}

	/** Why a gesture of the user's — typing, clearing, pasting, cutting — may not write a cell: 'protected' on a sheet the engine says is protected, 'merged' in a merged cell after its first cell, 'array' in the cells one formula fills at once unless all of them are selected; null when it may. */
	private blockedWhy(sheetId: string, row: number, column: number): 'protected' | 'merged' | 'array' | 'busy' | null {
		// A change made in the file has read what the editor holds and is about to replace it: what would be written now would be lost with what is going.
		if (this.replacing) return 'busy';
		const sheet = this.sheets.find((one) => one.id === sheetId);
		// What is not known of the sheet is left to the engine.
		if (!sheet) return null;
		if (sheet.editable === false) return 'protected';
		if (!this.opened) return null;
		if (this.blocked.source !== this.opened) this.blocked = { source: this.opened, sheets: new Map() };
		if (!this.blocked.sheets.has(sheet.name)) {
			const part = sheetsOf(this.opened).find((one) => one.name === sheet.name)?.part ?? null;
			const doc = part ? sheetDoc(this.opened, part) : null;
			this.blocked.sheets.set(sheet.name, doc ? [...mergesOf(doc).map((area) => ({ area, kind: 'merged' as const })), ...arrayAreasOf(doc).map((area) => ({ area, kind: 'array' as const }))] : []);
		}
		const place: Point = { column: column + 1, row: row + 1 };
		const within = (area: Area): boolean => area.first.column <= place.column && place.column <= area.last.column && area.first.row <= place.row && place.row <= area.last.row;
		const first = (area: Area): boolean => area.first.column === place.column && area.first.row === place.row;
		const found = (this.blocked.sheets.get(sheet.name) ?? []).find(({ area, kind }) => within(area) && (kind === 'array' || !first(area)));
		// A merged cell is written at its first cell, wherever in it the user is. One formula that fills several cells is changed only when all of them are
		// selected, as Excel has it: changed in one cell, it would leave the others with what they last showed, as if those were values of their own.
		if (found?.kind === 'array') return this.covers(found.area) ? null : 'array';
		return found?.kind ?? null;
	}

	/** Whether what is selected now covers a rectangle of the sheet whole. */
	private covers(area: Area): boolean {
		const cells = this.view.selection?.cells ? rectangleOf(this.view.selection.cells) : null;
		// The selection is counted from 0 and the rectangle from 1.
		return !!cells && cells.first.column + 1 <= area.first.column && cells.first.row + 1 <= area.first.row && cells.last.column + 1 >= area.last.column && cells.last.row + 1 >= area.last.row;
	}

	private cellEditable(sheetId: string, row: number, column: number): boolean {
		return this.blockedWhy(sheetId, row, column) === null;
	}

	/** Why the cell the user is on may not be written, said for them; null when it may be or nothing is selected. While a change made through the document is at work, what the editor holds is going, or about to go, and that is why. */
	blockedReason(): string | null {
		const current = this.selection();
		if (!current?.cells) return null;
		if (this.working) return BUSY_REASON;
		const at = current.active ?? current.cells.first;
		switch (this.blockedWhy(current.sheet.id, at.row, at.column)) {
			case 'protected':
				return '这张工作表受保护，不能修改它的单元格';
			case 'merged':
				return '这是合并单元格的一部分；只能编辑合并区域左上角的单元格';
			case 'array':
				return '这是一个数组公式，它的几个单元格只能一起改：要改它，请先选中它的整个区域';
			case 'busy':
				return BUSY_REASON;
			default:
				return null;
		}
	}

	/** The user changed a cell in the editor. */
	noteEdit(): void {
		this.edited = true;
		this.future = [];
		this.notify();
	}

	/** The worksheets in the workbook's order, with the ids the engine gives them for this session. What the answer says of formulas it could not compute is kept. */
	async catalog(): Promise<SheetInfo[]> {
		const result = await this.engine().readCells({ ranges: [] });
		if (!result.ok) throw this.refusal(result.failure);
		const sheets = result.sheets.map((one, index) => ({ index, id: one.sheetId, name: one.name, visibility: one.visibility ?? 'visible', editable: one.editable }));
		this.noteCalculation(result.calculation, new Map(sheets.map((one) => [one.id, one.name])));
		return sheets;
	}

	/** Keeps what an answer of the engine says of the formulas it could not compute; whether a recalculation was cut short is not the engine's to say here, and stays. */
	private noteCalculation(state: NamedCells | undefined, names: ReadonlyMap<string, string>): void {
		this.calculation = {
			cycle: (state?.cycleCells ?? []).map((cell) => placeOf(cell, names)),
			limited: (state?.limitedCells ?? []).map((cell) => placeOf(cell, names)),
			uncomputed: (state?.unevaluatedCells ?? []).map((cell) => ({ address: placeOf(cell, names), functions: [...cell.functions] })),
			exhausted: this.calculation.exhausted,
			unrefreshed: this.calculation.unrefreshed,
		};
	}

	/** Asks the engine once the user is not typing what it could not compute, and whether the data of the pivot tables changed; a read made while a cell is open would end the typing. */
	private async readCalculation(): Promise<void> {
		if (!this.api || this.working || (this.typing?.() ?? false)) return;
		try {
			await this.catalog();
		} catch {
			// Between a workbook going and the next one showing there is nothing to read yet.
		}
		if (this.hasPivots) await this.readPivots();
		this.notify();
	}

	/**
	 * Reads the file as the editor would write it and says of each pivot table whether the cells it was made from changed since its report was written —
	 * the cache saved with it against the cells, value by value. Only where the file holds tables: it costs a reading of the whole file.
	 */
	private async readPivots(): Promise<void> {
		try {
			const pkg = await DocxPackage.open(new Uint8Array(await this.engine().save()));
			const stales = new Map<string, string>();
			for (const one of allPivots(pkg)) {
				const stale = staleOf(pkg, one);
				if (stale) stales.set(one.id, stale);
			}
			const said = (map: Map<string, string>): string => [...map].map(([id, why]) => `${id}\u0000${why}`).sort().join('\n');
			if (said(stales) === said(this.pivotStales)) return;
			for (const [id, why] of stales) this.pivotStales.set(id, why);
			for (const id of [...this.pivotStales.keys()]) if (!stales.has(id)) this.pivotStales.delete(id);
			this.notify();
		} catch {
			// Between a workbook going and the next one showing there is nothing to read yet.
		}
	}

	/** Notes whether the file a workbook was opened with holds pivot tables. */
	private notePivots(pkg: DocxPackage): void {
		this.hasPivots = [...pkg.parts.keys()].some((one) => one.startsWith('xl/pivotTables/'));
	}

	private askOfCalculation(): void {
		if (this.statusTimer !== null) window.clearTimeout(this.statusTimer);
		// Not at once: the editor closes the cell a moment after a change is told of, and a read in that moment would take the rest of what was typed.
		this.statusTimer = window.setTimeout(() => {
			this.statusTimer = null;
			void this.readCalculation();
		}, 400);
	}

	/** What the engine last said of the formulas it could not compute. */
	calculationState(): Calculation {
		return this.calculation;
	}

	/** Why the result of the cell the user is on may be wrong or stale, as the engine's last answer says of it; null when it says nothing of it. */
	calculationNote(): string | null {
		const current = this.selection();
		if (!current?.cells) return null;
		const at = current.active ?? current.cells.first;
		const key = `${current.sheet.name}!${a1Of(at.column + 1, at.row + 1)}`;
		if (this.calculation.cycle.some((one) => samePlace(one, key))) return `循环引用：${this.calculation.cycle.join('、')}（引擎按 0 计算；改掉其中一处引用）`;
		if (this.calculation.limited.some((one) => samePlace(one, key))) return '这个公式超出了单次计算的范围，显示的结果可能过期；可以用“全部重算”';
		const one = this.calculation.uncomputed.find((item) => samePlace(item.address, key));
		if (!one) return null;
		return one.functions.length > 0 ? `这个公式无法计算（${one.functions.join('、')}）：外部数据和脚本函数不会运行，显示的是文件里保存的结果` : '引擎暂不支持这个公式的计算，显示的是文件里保存的结果';
	}

	/** What is wrong or stale in the workbook's formulas, in a sentence; null when nothing is. */
	calculationSummary(): string | null {
		const { cycle, limited, uncomputed, exhausted, unrefreshed } = this.calculation;
		const parts: string[] = [];
		if (cycle.length > 0) parts.push(`循环引用 ${cycle.length} 处：${cycle.join('、')}（按 0 计算）`);
		if (limited.length > 0) parts.push(`${limited.length} 个单元格的结果可能过期：${limited.slice(0, 8).join('、')}${limited.length > 8 ? '…' : ''}`);
		if (uncomputed.length > 0) parts.push(`${uncomputed.length} 个公式无法计算，保留原有结果：${uncomputed.slice(0, 6).map((one) => `${one.address}${one.functions.length > 0 ? `（${one.functions.join('、')}）` : ''}`).join('、')}${uncomputed.length > 6 ? '…' : ''}`);
		if (exhausted && limited.length > 0) parts.push('计算超出了限额');
		if (unrefreshed) parts.push('改动后的结果没有重算，可能过期；可以用“全部重算”');
		return parts.length > 0 ? parts.join('；') : null;
	}

	/** Whether a whole workbook can be recalculated here. */
	canRecalculate(): boolean {
		return !this.readOnly && this.recalculator !== null;
	}

	/**
	 * Recalculates every formula of the workbook apart from the editor: the file as it is goes to a thread of its own with the engine's core,
	 * which recalculates and saves it. What the thread wrote is looked at before it replaces what is shown — every sheet must still be a worksheet,
	 * and the sheets the same — then it is opened in the engine and the selection put back, as a change in the file is.
	 */
	async recalculateAll(): Promise<RecalcReport> {
		if (this.readOnly) throw new AppError('permission', '只读显示不能重算；请在标签页中打开后编辑');
		if (!this.recalculator) throw new AppError('engine-unavailable', '这台设备不能在后台重算工作簿');
		const api = this.engine();
		if (this.working) throw new AppError('conflict', '上一个操作还没有结束');
		this.working = true;
		this.notify();
		try {
			await api.whenHydrated();
			// What the user was typing counts as written before the file is read.
			await api.version();
			const version = await api.version();
			const plan = Plan.keep(this.selection());
			const hadEdits = this.edited || this.commandEnabled('undo');
			const before = new Uint8Array(await api.save());
			this.replacing = true;
			const opened = this.loaded;
			const result = await this.recalculator(new Uint8Array(before));
			// The user may have gone on typing while the thread worked: what it recalculated is then not the workbook as it is, and is not put in its place. What was typed in the formula bar is kept off the editor while the work is at it, which is that too.
			const now = await api.version().catch(() => null);
			if (now !== version) throw new AppError('conflict', '表格在重算期间有了变化，没有替换；请再试一次');
			const checked = await DocxPackage.open(result.bytes);
			const sheets = sheetsOf(checked);
			for (const one of sheets) sheetDoc(checked, one.part);
			const names = sheets.map((one) => one.name).join('\n');
			const was = sheetsOf(await DocxPackage.open(before)).map((one) => one.name).join('\n');
			if (names !== was) throw new AppError('engine-unavailable', '重算后的工作簿与原来的不一样，没有替换');
			try {
				await this.replace(result.bytes, plan);
			} catch (error) {
				await this.backTo(before, plan);
				if (hadEdits) this.remember({ label: '此前的编辑', before: opened, after: before });
				throw error;
			}
			// The recalculation is nothing the user did, and is not a step to undo; what they did before it is kept as one, as the engine's
			// own history ended with the reopening.
			if (hadEdits) this.remember({ label: '此前的编辑', before: opened, after: before });
			// The editor says of the file it opened what it could not compute; whether the thread ran out of its budget is the thread's to say.
			this.calculation = { ...this.calculation, exhausted: result.budgetExhausted, unrefreshed: false };
			this.changed();
			return { ...this.calculation, warnings: result.warnings };
		} finally {
			this.working = false;
			this.replacing = false;
			this.notify();
		}
	}

	/**
	 * The worksheets as they were last read from the editor, for a control to show. Every selection and every change made through this document
	 * reads them again, and the editor changes none of itself; a control that asked the editor would end the typing under way, as every call of its
	 * API runs after pending input.
	 */
	knownSheets(): SheetInfo[] {
		return this.sheets;
	}

	/** What is selected now; null while the editor says nothing is. */
	selection(): Selection | null {
		const current = this.view.selection;
		if (!current) return null;
		const sheet = this.sheets[current.sheetIndex];
		if (!sheet) return null;
		return { sheet, cells: rectangleOf(current.cells), active: current.cells ? { row: current.cells.focus.row, column: current.cells.focus.col } : null, chart: current.chartId };
	}

	/** The selection with its cells; an error saying to select some when none is. */
	private requireCells(): Selection & { cells: Rectangle } {
		const current = this.selection();
		if (!current || !current.cells) throw new AppError('unsupported', '请先选中单元格');
		return { ...current, cells: current.cells };
	}

	/** Selects a rectangle on a sheet by name or place; one cell when a point is given, and where the user was last on the sheet when nothing is. Waits for an operation of the workbook to end first, as that would put the selection back where it was. Resolves when the editor has the selection. */
	async select(sheet: string | number, cells: Rectangle | Point | null, focus = false): Promise<void> {
		await this.waitForWork();
		await this.navigate(sheet, cells, focus);
	}

	/** Waits for a change made through the document to end: while one is at work, what the editor holds is going, and what is typed or saved meanwhile would meet it. */
	private async waitForWork(): Promise<void> {
		const started = performance.now();
		while (this.working && performance.now() - started < 15_000) await new Promise<void>((resolve) => window.setTimeout(resolve, 16));
	}

	private async navigate(sheet: string | number, cells: Rectangle | Point | null, focus: boolean): Promise<void> {
		const sheets = await this.catalog();
		const found = typeof sheet === 'number' ? sheets[sheet] : sheets.find((one) => one.name === sheet);
		if (!found) throw new AppError('unsupported', `工作簿里没有工作表「${sheet}」`);
		this.sheets = sheets;
		const first: Point = { row: 0, column: 0 };
		const rect: Rectangle = cells ? ('first' in cells ? cells : { first: cells, last: cells }) : { first, last: first };
		const engineCells: NonNullable<EngineCells> = cells
			? { anchor: { row: rect.first.row, col: rect.first.column }, focus: { row: rect.last.row, col: rect.last.column } }
			: (this.view.remembered(found.id) ?? { anchor: { row: first.row, col: first.column }, focus: { row: first.row, col: first.column } });
		const wanted: NonNullable<WorkbookView['selection']> = { sheetId: found.id, sheetIndex: found.index, cells: engineCells, chartId: null };
			// The editor tells of the selection when it has it. A selection other than the one last told of is waited for, as what follows reads where the selection is;
			// a word of a selection from before the request, still on its way, is passed over.
			const told = this.view.changes;
			const mustWait = this.unconfirmed !== null || !sameSelection(this.view.selection, wanted);
			this.view.selection = wanted;
			this.unconfirmed = mustWait ? wanted : null;
			await this.view.act(this.engine(), async (context) => {
				const result = await context.navigation.selectCells({ sheetId: found.id, selection: engineCells }, { expectVersion: context.snapshot.version, focus });
				if (!result.ok) throw new AppError('engine-unavailable', `没有选中单元格：${result.failure.message}`);
			});
			await this.settled(wanted, told, mustWait);
			this.notify();
		}

	/** A selection asked of the editor of which it has not told yet; null when none is. */
	private unconfirmed: NonNullable<WorkbookView['selection']> | null = null;

	/** Waits for the editor to tell of the selection asked of it; after a while it is taken as told. */
	private async settled(wanted: NonNullable<WorkbookView['selection']>, told: number, mustWait: boolean): Promise<void> {
		if (!mustWait) return;
		const started = performance.now();
		while (performance.now() - started < 1500) {
			if (this.view.changes > told && sameSelection(this.view.selection, wanted)) {
				this.unconfirmed = null;
				return;
			}
			await new Promise<void>((resolve) => window.setTimeout(resolve, 16));
		}
		this.unconfirmed = null;
		this.view.selection = wanted;
	}

	/** Goes to a reference as the name box takes it: a cell, a range, one on another sheet, or a name of the workbook. */
	async goTo(text: string): Promise<void> {
		const wanted = text.trim();
		if (wanted === '') throw new AppError('unsupported', '请输入单元格地址，如 A1、B2:D10 或 表名!A1');
		let named: Reference | null = readReference(wanted);
		let sheet: string | null = named?.sheet ?? null;
		if (!named) {
			const known = this.definedNames().find((one) => one.name.toLowerCase() === wanted.toLowerCase());
			if (!known) throw new AppError('unsupported', `没有地址或名称「${wanted}」`);
			named = readReference(known.refersTo);
			sheet = named?.sheet ?? null;
		}
		if (!named) throw new AppError('unsupported', `「${wanted}」不指向单元格`);
		const place = (one: { column: number; row: number }): Point => ({ row: one.row - 1, column: one.column - 1 });
		const cells: Rectangle = { first: place(named.from), last: place(named.to ?? named.from) };
		const current = this.selection();
		const target = sheet ?? current?.sheet.name ?? 0;
		await this.select(target, cells, true);
	}

	/** The names of the workbook as the file last opened holds them. */
	definedNames(): DefinedName[] {
		return this.opened ? definedNamesOf(this.opened) : [];
	}

	/** Reads the cells of a rectangle. */
	async read(rect: Rectangle, sheetId?: string): Promise<CellRead[][]> {
		const id = sheetId ?? this.requireCells().sheet.id;
		const result = await this.engine().readCells({ ranges: [{ sheetId: id, range: engineRange(rect) }] });
		if (!result.ok) throw this.refusal(result.failure);
		const read = result.ranges[0]?.cells ?? [];
		const rows = rect.last.row - rect.first.row + 1;
		const columns = rect.last.column - rect.first.column + 1;
		const empty: XlsxCellValue = { kind: 'empty' };
		return Array.from({ length: rows }, (_, row) =>
			Array.from({ length: columns }, (_, column) => {
				const one = read[row]?.[column];
				return one
					? { a1: one.a1, row: rect.first.row + row, column: rect.first.column + column, value: one.value, formula: one.formula, displayText: one.displayText }
					: { a1: a1Of(rect.first.column + column + 1, rect.first.row + row + 1), row: rect.first.row + row, column: rect.first.column + column, value: empty, formula: null, displayText: '' };
			}),
		);
	}

	private target(sheetId: string, rect: Rectangle): XlsxRangeTarget {
		return { sheetId, range: engineRange(rect) };
	}

	private refusal(failure: { code: string; message: string }): AppError {
		const say = REFUSALS[failure.code];
		return new AppError(failure.code === 'read-only' || failure.code === 'locked-target' ? 'permission' : 'unsupported', say ? say(failure.message) : `编辑器没有接受这次修改：${failure.message}`, failure);
	}

	/**
	 * Gives the engine a batch to make. The engine says first whether it would take all of it; what it would not take changes nothing.
	 * What it says of a batch it took is kept: which cells moved, in which sheets, and where it stopped at a circle or its limit.
	 */
	async apply(steps: XlsxEditStep[]): Promise<{ applied: boolean; changed: string[]; sheets: string[] }> {
		const api = this.engine();
		// What a rule of the file does not allow is not given to the engine at all: the first cell it would be written into is named.
		this.checkRules(steps);
		const request = { expectVersion: await api.version(), source: 'host' as const, history: 'separate' as const, steps };
		const checked = await api.validateEdits(request);
		if (!checked.ok) throw this.refusal(checked.failure);
		if (!checked.wouldApply) return { applied: false, changed: [], sheets: [] };
		const result = await api.applyEdits(request);
		if (!result.ok) {
			// The workbook moved on between its version being read and the batch. What it holds now is read again for the controls to show, and
			// the batch is not made again: its cells may no longer be what the user meant.
			if (result.failure.code === 'stale-version') await this.readCalculation();
			throw this.refusal(result.failure);
		}
		const names = new Map(this.sheets.map((one) => [one.id, one.name]));
		const changed = result.calculation.changed.map((cell) => placeOf(cell, names));
		const sheets = result.changedSheets.map((id) => names.get(id) ?? id);
		if (result.applied) {
			this.edited = true;
			this.future = [];
			this.noteCalculation(result.calculation, names);
		}
		// The receipt of a batch says what moved and where a circle is; of the formulas not computed at all only a read says.
		await this.readCalculation();
		return { applied: result.applied, changed, sheets };
	}

	/** Runs one of the engine's commands. */
	async command(id: string, args: unknown = null): Promise<CommandResult> {
		const run = this.engine().commands.execute.bind(this.engine().commands) as (id: string, args: unknown) => Promise<CommandResult>;
		const result = await run(id, args);
		if (!result.ok) throw new AppError(ENGINE_ERRORS[result.failure.code] ? 'unsupported' : 'engine-unavailable', ENGINE_ERRORS[result.failure.code] ?? `编辑器没有运行这个操作：${result.failure.message}`);
		return result;
	}

	/** Whether the engine can run a command now. */
	commandEnabled(id: string, args: unknown = null): boolean {
		if (!this.api) return false;
		const state = this.api.commands.getState.bind(this.api.commands) as (id: string, args: unknown) => { enabled: boolean };
		return state(id, args).enabled;
	}

	/** Gives cells a number format, as the engine's own formats do; `plainText` keeps what is typed as text, leading zeros and all. */
	async setNumberFormat(format: NumberFormatMutation | { type: 'custom'; pattern: string }, rect?: Rectangle): Promise<void> {
		const current = this.requireCells();
		await this.apply([{ op: 'setNumberFormat', target: this.target(current.sheet.id, rect ?? current.cells), format }]);
	}

	/** How the active cell of those selected looks, as the file keeps it; what is null is at its default. */
	look(): Look {
		const current = this.requireCells();
		const at = current.active ?? current.cells.first;
		const patch = this.opened ? formatsOf(this.opened, filedCells(this.opened, current.sheet.name, { column: at.column + 1, row: at.row + 1 }, { column: at.column + 1, row: at.row + 1 })[0]?.[0]?.style ?? 0).patch : {};
		return {
			font: patch.fontFamily ?? null,
			size: patch.fontSize ?? null,
			bold: patch.bold === true,
			italic: patch.italic === true,
			textColor: patch.textColor ?? null,
			fillColor: patch.fillColor ?? null,
			horizontal: patch.horizontalAlignment ?? null,
			vertical: patch.verticalAlignment ?? null,
			wrap: patch.textWrapping === 'wrap',
		};
	}

	/**
	 * Changes how the cells selected look by the engine's own commands: the font, the size, the weight, the slant, the two colours, the two
	 * alignments and the wrapping, each that is given. What is left out is left as it is; the weight and the slant are set as they are asked to be,
	 * by whether the active cell has them now. What was changed is said, by name.
	 */
	async setLook(change: Partial<Look>): Promise<string[]> {
		const before = this.look();
		const runs: Array<[string, unknown, string]> = [];
		if (change.font && change.font !== before.font) runs.push(['fontFamily', { family: change.font }, '字体']);
		if (change.size && change.size !== before.size) runs.push(['fontSize', { points: change.size }, '字号']);
		if (change.bold !== undefined && change.bold !== before.bold) runs.push(['bold', null, '粗体']);
		if (change.italic !== undefined && change.italic !== before.italic) runs.push(['italic', null, '倾斜']);
		if (change.textColor && change.textColor !== before.textColor) runs.push(['textColor', { color: change.textColor }, '文字颜色']);
		if (change.fillColor && change.fillColor !== before.fillColor) runs.push(['fillColor', { color: change.fillColor }, '填充颜色']);
		if (change.horizontal) runs.push(['horizontalAlignment', { value: change.horizontal }, '水平对齐']);
		if (change.vertical) runs.push(['verticalAlignment', { value: change.vertical }, '垂直对齐']);
		if (change.wrap !== undefined && change.wrap !== before.wrap) runs.push(['textWrapping', { value: change.wrap ? 'wrap' : 'overflow' }, '自动换行']);
		for (const [id, args] of runs) await this.command(id, args);
		if (runs.length > 0) {
			// The engine changed the file it holds; what is read of the file's structure is read again.
			await this.refreshFile();
			this.notify();
		}
		return runs.map(([, , named]) => named);
	}

	/** Makes the cells empty, keeping their formats. */
	async clear(rect?: Rectangle): Promise<void> {
		const current = this.requireCells();
		const area = rect ?? current.cells;
		const rows = area.last.row - area.first.row + 1;
		const columns = area.last.column - area.first.column + 1;
		if (rows * columns > 1_000_000) throw new AppError('resource-limit', '一次最多清空一百万个单元格；请缩小选择范围');
		await this.apply([{ op: 'setCellValues', target: this.target(current.sheet.id, area), values: Array.from({ length: rows }, () => Array.from({ length: columns }, () => ({ kind: 'empty' as const }))) }]);
	}

	/** What is frozen on the active sheet: how many columns and rows stand still. */
	freezeState(): { columns: number; rows: number } {
		return this.withSheet((doc) => freezeOf(doc)) ?? { columns: 0, rows: 0 };
	}

	/** The width of a column of the active sheet in characters; null when the sheet's default. */
	columnWidth(column: number): number | null {
		return this.withSheet((doc) => columnWidthOf(doc, column + 1)) ?? null;
	}

	/** The height of a row of the active sheet in points; null when the sheet's default. */
	rowHeight(row: number): number | null {
		return this.withSheet((doc) => rowHeightOf(doc, row + 1)) ?? null;
	}

	/** Whether the active sheet is protected from changes. */
	sheetProtected(): boolean {
		return this.withSheet((doc) => sheetLocked(doc)) ?? false;
	}

	/** The smallest rectangle from A1 with every cell of the active sheet; null for an empty sheet. */
	usedArea(): Area | null {
		return this.withSheet((doc) => usedAreaOf(doc)) ?? null;
	}

	private withSheet<T>(read: (doc: XmlDocument) => T): T | null {
		const current = this.selection();
		const entry = current && this.opened ? sheetsOf(this.opened).find((one) => one.name === current.sheet.name) : null;
		if (!this.opened || !entry) return null;
		return read(sheetDoc(this.opened, entry.part));
	}

	/** The sheet of a workbook by its name, as a tree; null when there is none of that name. */
	private docOf(pkg: DocxPackage, name: string): XmlDocument | null {
		const entry = sheetsOf(pkg).find((one) => one.name === name);
		return entry ? sheetDoc(pkg, entry.part) : null;
	}

	/** Where the user is, as a key: the sheet and the cells selected. */
	private selectionKey(): string {
		const one = this.view.selection;
		return one ? `${one.sheetId}\u0000${JSON.stringify(one.cells)}` : '';
	}

	/**
	 * What a sort would be made of, as a control shows it before it is made: the block of rows the active cell is in — as wide as the sheet
	 * is used — or, with several rows selected, those rows; whether the first is a heading; and what each column is called. Null when the
	 * active cell's row is empty.
	 */
	sortPlan(): SortPlan | null {
		const current = this.selection();
		if (!current?.cells || !this.opened) return null;
		return this.withSheet((doc) => {
			const at = current.active ?? current.cells!.first;
			const block = sortedArea(doc, { column: at.column + 1, row: at.row + 1 });
			if (!block) return null;
			const several = current.cells!.last.row > current.cells!.first.row;
			const area: Area = several ? { first: { column: block.first.column, row: current.cells!.first.row + 1 }, last: { column: block.last.column, row: current.cells!.last.row + 1 } } : block;
			const header = hasHeader(this.opened!, current.sheet.name, area);
			return { area, header, titles: columnTitles(this.opened!, current.sheet.name, area, header) };
		});
	}

	/** Sorts the rows of a rectangle of the sheet by its columns, the first key first. A filter on the sheet goes on filtering what moved. */
	async sort(area: Area, keys: SortKey[], header: boolean): Promise<void> {
		const current = this.requireCells();
		const sheet = current.sheet.name;
		if (keys.length === 0) throw new AppError('unsupported', '请选择按哪一列排序');
		const order = keys.map((one) => `${a1Of(one.column, area.first.row)}${one.order === 'descending' ? '降序' : '升序'}`).join('，');
		await this.rebuild(`按 ${order} 排序`, (pkg) => {
			const doc = this.unlockedSheet(pkg, sheet);
			const found = readFilter(doc);
			// Of the rows a filter hid before, those it hid are told from those hidden by hand, and after the sort told again.
			const known = found?.columns ? hiddenByFilter(pkg, sheet, found.area, found.columns) : (this.filterOf(sheet)?.hidden ?? []);
			sortRows(pkg, sheet, area, keys, header);
			if (found?.columns) this.filters.set(sheet, applyFilter(pkg, sheet, found.area, found.columns, known));
		}, Plan.keep);
	}

	/**
	 * The filter of a sheet as the document knows it: the rows it hid while the workbook was open, when the file's filter is still that one; of any
	 * other, the rows it hid are found again from the file, and kept from then on. Null when the sheet has no filter, or one whose conditions
	 * cannot be read.
	 */
	private filterOf(sheet: string): FilterState | null {
		if (!this.opened) return null;
		const doc = this.docOf(this.opened, sheet);
		const found = doc ? readFilter(doc) : null;
		if (!doc || !found?.columns) return null;
		const hidden = new Set(hiddenRowsOf(doc));
		const kept = this.filters.get(sheet);
		// Of the rows the filter hid, one that is no longer hidden was shown again by hand in the grid: it is not the filter's any more.
		const rows = kept && areaName(kept.area) === areaName(found.area) && JSON.stringify(kept.columns) === JSON.stringify(found.columns) ? kept.hidden.filter((row) => hidden.has(row)) : hiddenByFilter(this.opened, sheet, found.area, found.columns);
		const state = { area: found.area, columns: found.columns, hidden: rows };
		this.filters.set(sheet, state);
		return state;
	}

	/** Moves what is kept of a sheet's filter — its range, the columns of its conditions and the rows it hid — with rows or columns put in or taken out, as the file's filter is moved. */
	private moveFilters(sheet: string, movement: Movement): void {
		const kept = this.filters.get(sheet);
		if (!kept) return;
		const { at, count } = movement;
		// Where a line is after lines are put in before it or taken out around it; null where it is one of those taken out.
		const place = (before: number): number | null => {
			if (count > 0) return before >= at ? before + count : before;
			if (before >= at && before < at - count) return null;
			return before >= at - count ? before + count : before;
		};
		const area = movedArea(kept.area, movement);
		const columns = kept.columns.flatMap((one) => {
			const column = movement.kind === 'columns' ? place(one.column) : one.column;
			return column === null ? [] : [{ ...one, column }];
		});
		if (!area || columns.length === 0) this.filters.delete(sheet);
		else this.filters.set(sheet, { area, columns, hidden: kept.hidden.map(place).filter((one): one is number => one !== null) });
	}

	/** The filter of the sheet selected as a control shows it; null when the sheet has none. */
	filterState(): FilterView | null {
		const name = this.selection()?.sheet.name;
		if (!name || !this.opened) return null;
		const known = this.filterOf(name);
		if (known) return { ...known, unreadable: false };
		const doc = this.docOf(this.opened, name);
		const found = doc ? readFilter(doc) : null;
		return found ? { area: found.area, columns: [], hidden: [], unreadable: true } : null;
	}

	/** The range a filter takes from where the user is: the one the sheet's filter has, grown to rows added under it, or the block of rows around the cells selected. */
	filterRange(): Area | null {
		const kept = this.filterState();
		if (!kept) return this.sortPlan()?.area ?? null;
		return this.withSheet((doc) => filterArea(doc, kept.area)) ?? kept.area;
	}

	/** The values a column of the filter's rows holds, each with how many rows hold it; empty cells are not among them. Of the range a filter takes now, or of one given. */
	filterValues(column: number, area?: Area | null): Array<{ text: string; count: number }> {
		const name = this.selection()?.sheet.name;
		const range = area ?? this.filterRange();
		return name && range && this.opened ? distinctValues(this.opened, name, range, column) : [];
	}

	/** What each column of a rectangle of the sheet selected is called: the text of its heading where its first row is one, else nothing. */
	titlesOf(area: Area): string[] {
		const current = this.selection();
		if (!current || !this.opened) return [];
		return columnTitles(this.opened, current.sheet.name, area, hasHeader(this.opened, current.sheet.name, area));
	}

	/** What a rule lets be written into cells of the sheet selected, as it is said to the user; null when nothing is selected. */
	ruleSaid(rule: InputRule): string | null {
		const current = this.selection();
		return current && this.opened ? describeRule(this.opened, current.sheet.name, rule) : null;
	}

	/** Filters the rows of a range by what its columns hold: a row is shown that meets every column's condition. No conditions clear the filter, showing the rows it hid. */
	async filter(area: Area, columns: FilterColumn[]): Promise<void> {
		const current = this.requireCells();
		const sheet = current.sheet.name;
		const known = this.filterOf(sheet)?.hidden ?? [];
		const said = columns.map((one) => a1Of(one.column, area.first.row)).join('、');
		await this.rebuild(columns.length === 0 ? '清除筛选' : `筛选 ${said}`, (pkg) => {
			// A sheet that is protected keeps its filter as it is: the filter is part of the sheet, and the protection is not taken off.
			this.unlockedSheet(pkg, sheet);
			if (columns.length === 0) {
				removeFilter(pkg, sheet, known);
				this.filters.delete(sheet);
				return;
			}
			this.filters.set(sheet, applyFilter(pkg, sheet, area, columns, known));
		}, Plan.keep);
	}

	/** The rule a cell of the sheet selected is under, as the file keeps it; null under none. The cell as the engine counts it, from 0. */
	validationAt(cell: Point): KeptValidation | null {
		return this.withSheet((doc) => ruleFor(doc, cell.row + 1, cell.column + 1));
	}

	/** What may be written into the active cell, as its rule says; null when it is under none. */
	validationHint(): string | null {
		const current = this.selection();
		const at = current?.cells ? (current.active ?? current.cells.first) : null;
		if (!current || !at || !this.opened) return null;
		const kept = this.validationAt(at);
		return kept ? describeRule(this.opened, current.sheet.name, kept.rule) : null;
	}

	/** The values a list rule of a cell lets be written, for choosing among them; nothing when the cell is under no list. */
	listFor(cell: Point): string[] {
		const name = this.selection()?.sheet.name;
		const kept = this.validationAt(cell);
		return name && kept?.rule.kind === 'list' && this.opened ? listValues(this.opened, name, kept.rule) : [];
	}

	/** The rules that meet a rectangle of the sheet selected, as the file keeps them; the rectangle as the engine counts cells, from 0. */
	validationsIn(rect: Rectangle): KeptValidation[] {
		const filed = this.filed(rect);
		return this.withSheet((doc) => validationsOf(doc).filter((one) => overlapping(one.area, filed))) ?? [];
	}

	/** Writes what was chosen from a list into one cell, as typing it would — the cell as the engine counts it, from 0. What its rule does not allow is refused before it is given to the engine, as a paste is. */
	async writeCell(cell: Point, input: string): Promise<void> {
		const current = this.requireCells();
		const one = { first: cell, last: cell };
		await this.apply([{ op: 'setCellInputs', target: this.target(current.sheet.id, one), inputs: [[input]] }]);
		this.notify();
	}

	/** Gives a rectangle of the sheet selected a rule of what may be written into it, or takes the rule away (`null`). */
	async setValidation(rect: Rectangle | null, rule: InputRule | null, allowBlank: boolean): Promise<void> {
		const current = this.requireCells();
		const label = rule ? (rule.kind === 'list' ? '数据验证：下拉列表' : rule.kind === 'date' ? '数据验证：日期' : `数据验证：${rule.whole ? '整数' : '小数'}`) : '清除数据验证';
		await this.rebuild(label, (pkg) => {
			this.unlockedSheet(pkg, current.sheet.name);
			writeValidation(pkg, current.sheet.name, this.filed(rect ?? current.cells), rule, allowBlank);
		}, Plan.keep);
	}

	/** Why the last of the user's gestures that would write a cell was refused, as a rule of the file says; null when none was, or the user has moved on. */
	lastRefusal(): string | null {
		return this.refusalNote;
	}

	/** Says no more of a refusal: the user has gone on to do something else. */
	forgetRefusal(): void {
		if (this.refusalNote === null) return;
		this.refusalNote = null;
		this.notify();
	}

	/**
	 * Asked of the editor before a gesture of the user's writes a cell — typing, a paste, a cut, a clear. What a rule of the file does not
	 * allow is refused with why, as the engine's own gate refuses a cell that may not be written at all; while a change made in the file is
	 * at work, nothing is written to what is going.
	 */
	private decideCommit(commit: XlsxPluginCellCommit): XlsxPluginCommitDecision {
		if (this.replacing) return { action: 'refuse', message: BUSY_REASON };
		const sheet = this.sheets.find((one) => one.id === commit.sheetId);
		const doc = sheet && this.opened ? this.docOf(this.opened, sheet.name) : null;
		const kept = doc ? ruleFor(doc, commit.row + 1, commit.col + 1) : null;
		if (!sheet || !kept || !this.opened) return this.accepted();
		const message = refusalFor(this.opened, sheet.name, kept, { row: commit.row + 1, column: commit.col + 1, input: commit.input, kind: commit.kind });
		if (message === null) return this.accepted();
		// Of a paste or a cut the whole is refused at its first cell that fails, as the document's own paste is: said the same way.
		this.refusalNote = commit.source === 'paste' || commit.source === 'cut' ? `没有写入：${message}` : message;
		this.notify();
		return { action: 'refuse', message: this.refusalNote };
	}

	/** Takes a gesture of the user's: what was refused before is not said any more, as the cell has taken an input since. */
	private accepted(): XlsxPluginCommitDecision {
		if (this.refusalNote === null) return { action: 'accept' };
		this.refusalNote = null;
		this.notify();
		return { action: 'accept' };
	}

	/** Refuses a batch of the document's own — a paste, a choice from a list — that would write into a cell what its rule does not allow, naming the first cell it would. */
	private checkRules(steps: XlsxEditStep[]): void {
		if (!this.opened) return;
		const names = new Map(this.sheets.map((one) => [one.id, one.name]));
		const bySheet = new Map<string, Commit[]>();
		const textOf = (value: XlsxCellValue): string => (value.kind === 'empty' ? '' : value.kind === 'bool' ? (value.value ? 'TRUE' : 'FALSE') : String(value.value));
		for (const step of steps) {
			if (step.op !== 'setCellInputs' && step.op !== 'setCellValues' && step.op !== 'setFormulas') continue;
			const name = names.get(step.target.sheetId);
			if (!name) continue;
			// Where the batch's cells begin, as the engine counts them, from 0.
			const range = step.target.range;
			const place = range.kind === 'rowCol' ? { row: range.start.row, column: range.start.col } : (() => { const found = areaOf(range.a1).first; return { row: found.row - 1, column: found.column - 1 }; })();
			const cells: Array<Array<{ input: string; kind: Commit['kind'] }>> =
				step.op === 'setCellInputs'
					? step.inputs.map((line) => line.map((input) => ({ input, kind: 'value' as const })))
					: step.op === 'setCellValues'
						? step.values.map((line) => line.map((value) => ({ input: textOf(value), kind: value.kind === 'empty' ? ('clear' as const) : ('value' as const) })))
						: step.formulas.map((line) => line.map((formula) => ({ input: formula, kind: 'formula' as const })));
			const list = bySheet.get(name) ?? [];
			// Where the file counts cells: from 1.
			cells.forEach((line, row) => line.forEach((one, column) => list.push({ row: place.row + row + 1, column: place.column + column + 1, ...one })));
			bySheet.set(name, list);
		}
		for (const [name, commits] of bySheet) {
			const first = firstRefusal(this.opened, name, commits);
			if (!first) continue;
			// Said as a refusal of the user's is, so that the controls show why nothing was written.
			this.refusalNote = `没有写入：${first.message}`;
			this.notify();
			throw new AppError('unsupported', this.refusalNote);
		}
	}

	/** The charts on the sheet selected, as the file keeps them, in the order of its drawing. */
	charts(): SheetChart[] {
		const current = this.selection();
		return current && this.opened ? chartsOn(this.opened, current.sheet.name) : [];
	}

	/** The chart selected, while one is selected instead of cells; null when none is. */
	chartSelected(): SheetChart | null {
		const current = this.selection();
		return current?.chart && this.opened ? chartById(this.opened, current.sheet.name, current.chart) : null;
	}

	/** What the chart selected shows, for the status line: what it is and what it plots, and why its data cannot be read again when it cannot; null when no chart is selected. */
	chartNote(): string | null {
		const chart = this.chartSelected();
		const model = chart?.model;
		if (!chart) return null;
		if (!model) return chart.stale;
		const plotted = model.series.map((one) => one.values).join('、');
		return `${chart.name}：${CHART_KINDS[model.kind]}，${model.series.length} 个系列，取自 ${plotted}${chart.stale ? `。${chart.stale}` : ''}`;
	}

	/**
	 * The rectangle a new chart is made from: the cells selected when more than one is, else the block of rows the active cell is in; with
	 * whether the first row names the series and the first column holds the categories. Null when there are none.
	 */
	chartSource(): ChartSource | null {
		const current = this.selection();
		if (!current?.cells || !this.opened) return null;
		const several = current.cells.last.row > current.cells.first.row || current.cells.last.column > current.cells.first.column;
		const area = several ? this.filed(current.cells) : (this.sortPlan()?.area ?? null);
		return area ? { area, headerRow: hasHeader(this.opened, current.sheet.name, area), categoryColumn: true } : null;
	}

	/** Where a chart goes when the user names a cell: from there over six columns and ten rows, or over the rectangle named. */
	private anchorAt(text: string): ChartAnchor {
		const area = areaOf(text.trim().replace(/^[^!]+!/, ''));
		const single = area.first.column === area.last.column && area.first.row === area.last.row;
		return anchorBetween(area.first, single ? { column: area.first.column + 6, row: area.first.row + 10 } : area.last);
	}

	/**
	 * Where a new chart goes when the user does not say: to the right of the data, from the first row that is not a heading kept still at the
	 * top — the editor paints a chart that reaches into the rows kept still as a sliver — and under the charts there are; six columns more
	 * and ten rows more than where it starts.
	 */
	private freeAnchor(pkg: DocxPackage, sheet: string): ChartAnchor {
		const doc = this.docOf(pkg, sheet);
		const used = doc ? usedAreaOf(doc) : null;
		const taken = chartsOn(pkg, sheet).map((one) => one.anchor).filter((one) => one.to !== null);
		const column = (used?.last.column ?? 1) + 2;
		let row = Math.max((used?.first.row ?? 1) + 1, (doc ? freezeOf(doc).rows : 0) + 1);
		const overlaps = (): boolean => taken.some((one) => one.to !== null && column <= one.to.column + 1 && one.from.column <= column + 6 && row <= one.to.row + 1 && one.from.row <= row + 10);
		while (overlaps()) row += 11;
		return anchorBetween({ column, row }, { column: column + 6, row: row + 10 });
	}

	/**
	 * Puts a chart on the sheet selected: of the numbers in a rectangle of cells, a column a series, named by the first row where that is a
	 * heading, against the first column; where the user names, or to the right of the data. A pie chart takes the first series alone.
	 */
	async insertChart(kind: ChartKind, title: string, legend: LegendPlace | null, palette: string, source: ChartSource | null, at: string | null): Promise<SheetChart> {
		const current = this.requireCells();
		const sheet = current.sheet.name;
		// Said before what the selection holds is looked at: the sheet, not the selection, is why nothing will be drawn.
		if (this.sheetProtected()) throw new AppError('permission', `工作表「${sheet}」受保护，不能在上面放图表；请先撤销工作表保护`);
		let made: SheetChart | null = null;
		await this.rebuild(`插入${CHART_KINDS[kind]}`, (pkg) => {
			const from = source ?? this.chartSource();
			if (!from) throw new AppError('unsupported', '没有找到可以画成图表的数字：请先选中它们');
			const series = seriesFrom(pkg, sheet, from);
			if (series.length === 0) throw new AppError('unsupported', '选中的区域里没有数字可以画成图表');
			const model = colored({ kind, title, legend, categoryAxis: '', valueAxis: '', series: kind === 'pie' ? [series[0]!] : series }, palette);
			made = insertChartIn(pkg, { sheet, model, anchor: at ? this.anchorAt(at) : this.freeAnchor(pkg, sheet) });
		}, Plan.keep);
		if (!made) throw new AppError('export-failed', '图表没有做出来');
		return made;
	}

	/** Changes what a chart shows — its kind, title, legend, colours, the titles of its axes — and, where a rectangle of cells is given, what it plots; and moves it where the user names. */
	async changeChart(
		id: string,
		change: { kind: ChartKind; title: string; legend: LegendPlace | null; palette: string; categoryAxis: string; valueAxis: string; source: ChartSource | null; at: string | null },
	): Promise<SheetChart> {
		const current = this.requireCells();
		const sheet = current.sheet.name;
		let changed: SheetChart | null = null;
		await this.rebuild('修改图表', (pkg) => {
			const chart = chartById(pkg, sheet, id);
			if (!chart) throw new AppError('unsupported', '找不到这个图表：它可能已经被移走或删除');
			if (!chart.model) throw new AppError('unsupported', chart.stale ?? '这个图表无法修改');
			const series = change.source ? seriesFrom(pkg, sheet, change.source) : chart.model.series;
			if (series.length === 0) throw new AppError('unsupported', '选中的区域里没有数字可以画成图表');
			const model = colored({ kind: change.kind, title: change.title, legend: change.legend, categoryAxis: change.categoryAxis, valueAxis: change.valueAxis, series: change.kind === 'pie' ? [series[0]!] : series }, change.palette);
			changed = writeChart(pkg, sheet, chart, model);
			if (change.at) placeChart(pkg, changed, this.anchorAt(change.at));
		}, Plan.keep);
		if (!changed) throw new AppError('export-failed', '图表没有改成');
		return changed;
	}

	/** Takes a chart off the sheet selected; where it was the one selected, the cells selected before are selected again. */
	async deleteChart(id: string): Promise<void> {
		const current = this.requireCells();
		const sheet = current.sheet.name;
		await this.rebuild(
			'删除图表',
			(pkg) => {
				const chart = chartById(pkg, sheet, id);
				if (!chart) throw new AppError('unsupported', '找不到这个图表：它可能已经被移走或删除');
				removeChart(pkg, sheet, chart);
			},
			(selection) => (selection?.chart === id ? { sheet: selection.sheet.name, index: selection.sheet.index, cells: selection.cells, active: selection.active } : Plan.keep(selection)),
		);
	}

	/** Reads the cells each chart's series on the sheet selected refer to again, and writes what they hold into the charts' caches; why some of it could not be read, by chart. */
	async refreshCharts(): Promise<Array<{ name: string; stale: string | null }>> {
		const current = this.requireCells();
		const sheet = current.sheet.name;
		const result: Array<{ name: string; stale: string | null }> = [];
		await this.rebuild(
			'刷新图表数据',
			(pkg) => {
				const charts = chartsOn(pkg, sheet);
				if (charts.length === 0) throw new AppError('unsupported', '这张工作表没有图表');
				for (const chart of charts) result.push({ name: chart.name, stale: refreshCache(pkg, chart) });
			},
			Plan.keep,
		);
		return result;
	}

	/** The pivot tables of a sheet as the file keeps them — of the sheet selected unless one is named — each with why what it shows may be out of date. */
	pivots(sheet?: string): SheetPivot[] {
		const name = sheet ?? this.selection()?.sheet.name;
		if (!this.opened || !name) return [];
		return pivotsOn(this.opened, name).map((one) => this.withStale(one));
	}

	/** A pivot table as read, with what was found of its data since — said of every one the controls show, whichever way it is come by. */
	private withStale(one: SheetPivot): SheetPivot {
		return one.stale ? one : { ...one, stale: this.pivotStales.get(one.id) ?? null };
	}

	/** A pivot table by its part, on whichever sheet it stands, as read and with what was found of its data since; null where the file has none such. */
	pivotOf(id: string): SheetPivot | null {
		if (!this.opened) return null;
		const found = allPivots(this.opened).find((one) => one.id === id);
		return found ? this.withStale(found) : null;
	}

	/** The pivot table whose report covers the active cell; null where the user is in none. */
	pivotAtSelection(): SheetPivot | null {
		const current = this.selection();
		const at = current?.active ?? current?.cells?.first ?? null;
		const found = at && this.opened ? pivotAt(this.opened, current!.sheet.name, { column: at.column + 1, row: at.row + 1 }) : null;
		return found ? this.withStale(found) : null;
	}

	/**
	 * The data a new pivot table would be made from: the cells selected when more than one is, else the block of rows the active cell is in; with why it
	 * cannot be where it cannot. Null where the active cell is in no block of data.
	 */
	pivotSource(): { sheet: string; area: Area; problem: string | null } | null {
		const source = this.chartSource();
		const sheet = this.selection()?.sheet.name;
		if (!source || !sheet || !this.opened) return null;
		return { sheet, area: source.area, problem: sourceProblem(this.opened, { sheet, area: source.area }) };
	}

	/** Where to be after a pivot table was written: on its top left cell, so that the grid shows the report. */
	private pivotPlan(sheet: string, at: { column: number; row: number }): Plan {
		const index = this.sheets.find((one) => one.name === sheet)?.index ?? this.selection()?.sheet.index ?? 0;
		const cell = { row: at.row - 1, column: at.column - 1 };
		return { sheet, index, cells: { first: cell, last: cell }, active: cell };
	}

	/** Puts a pivot table on a sheet at a cell, on the data of a rectangle whose first row names the fields; nothing is laid out in it until the user puts fields in places. */
	async insertPivot(model: PivotModel): Promise<SheetPivot> {
		let made: SheetPivot | null = null;
		await this.rebuild(
			'插入透视表',
			(pkg) => {
				made = insertPivotIn(pkg, model);
			},
			() => this.pivotPlan(model.sheet, model.at),
		);
		if (!made) throw new AppError('export-failed', '透视表没有做成');
		return made;
	}

	/** Writes a pivot table anew as set: its layout, where it stands and its name, and its data where that is another rectangle. What it shows is what the cells hold now; what is said is fields the new data no longer has. */
	async writePivot(id: string, model: PivotModel): Promise<{ pivot: SheetPivot; note: string | null }> {
		let written: { pivot: SheetPivot; note: string | null } | null = null;
		await this.rebuild(
			'改透视表',
			(pkg) => {
				const pivot = pivotById(pkg, model.sheet, id);
				if (!pivot) throw new AppError('unsupported', '找不到这个透视表：它可能已经被删除');
				written = writePivotIn(pkg, pivot, model);
			},
			() => this.pivotPlan(model.sheet, model.at),
		);
		if (!written) throw new AppError('export-failed', '透视表没有改成');
		this.pivotStales.delete(id);
		return written;
	}

	/** Reads the data of the pivot tables of the sheet selected again — of one alone by its part — and writes their reports anew; what is said of each is fields the data no longer has, or why it could not be refreshed. */
	async refreshPivots(id: string | null): Promise<Array<{ name: string; note: string | null; stale: string | null }>> {
		const sheet = this.requireSelection().sheet.name;
		const result: Array<{ name: string; note: string | null; stale: string | null }> = [];
		await this.rebuild(
			'刷新透视表',
			(pkg) => {
				const targets = pivotsOn(pkg, sheet).filter((one) => id === null || one.id === id);
				if (targets.length === 0) throw new AppError('unsupported', '这张工作表没有透视表');
				for (const pivot of targets) {
					if (!pivot.layout || pivot.stale) {
						result.push({ name: pivot.name, note: null, stale: pivot.stale ?? '这个透视表的定义读不出来，不能刷新' });
						continue;
					}
					const { note } = refreshPivotIn(pkg, pivot);
					this.pivotStales.delete(pivot.id);
					result.push({ name: pivot.name, note, stale: null });
				}
			},
			Plan.keep,
		);
		return result;
	}

	/** Takes a pivot table off the sheet selected, with its cells and — where no other table goes on with it — its cache. */
	async removePivot(id: string): Promise<void> {
		const sheet = this.requireSelection().sheet.name;
		await this.rebuild(
			'删除透视表',
			(pkg) => {
				const pivot = pivotById(pkg, sheet, id);
				if (!pivot) throw new AppError('unsupported', '找不到这个透视表：它可能已经被删除');
				removePivotIn(pkg, pivot);
			},
			Plan.keep,
		);
	}

	/** What the status line says of the pivot table the user is in — what it shows and where its data is, and that its data changed when it did; null where the user is in none. */
	pivotHint(): string | null {
		const pivot = this.pivotAtSelection();
		if (!pivot) return null;
		const layout = pivot.layout;
		const named = (fields: number[]): string => fields.map((one) => pivot.fields[one] ?? '').join('、');
		const shown = layout
			? [
					layout.filters.length > 0 ? `筛选：${named(layout.filters)}` : '',
					layout.rows.length > 0 ? `行：${named(layout.rows)}` : '',
					layout.columns.length > 0 ? `列：${named(layout.columns)}` : '',
					layout.values.length > 0 ? `值：${layout.values.map((one) => `${AGGREGATE_LABELS[one.aggregate]}（${pivot.fields[one.field] ?? ''}）`).join('、')}` : '',
				]
					.filter(Boolean)
					.join('，')
			: '';
		const from = pivot.source ? `，取自 ${pivot.source.sheet}!${areaName(pivot.source.area)}` : '';
		return `透视表“${pivot.name}”${shown ? `，${shown}` : ''}${from}${pivot.stale ? `。${pivot.stale}` : ''}`;
	}

	/** Moves rows or columns in the sheet selected, after making sure the sheet may be changed. A report of a pivot table is not cut into: what is put in or taken away above or at the left of one moves it, as it moves the data the tables read. */
	private async shift(movement: Movement, label: string): Promise<void> {
		const current = this.requireCells();
		await this.rebuild(
			label,
			(pkg) => {
				this.unlockedSheet(pkg, current.sheet.name);
				const problem = shiftProblem(pkg, current.sheet.name, movement);
				if (problem) throw new AppError('unsupported', problem);
				shiftInWorkbook(pkg, current.sheet.name, movement);
				shiftReports(pkg, current.sheet.name, movement);
				movePivotSources(pkg, current.sheet.name, movement);
			},
			(selection) => this.planAfter(selection, movement),
		);
		this.moveFilters(current.sheet.name, movement);
	}

	/** Inserts as many rows as are selected, above them or below them. */
	async insertRows(where: 'above' | 'below' = 'above'): Promise<void> {
		const current = this.requireCells();
		const rows = current.cells.last.row - current.cells.first.row + 1;
		const at = (where === 'above' ? current.cells.first.row : current.cells.last.row + 1) + 1;
		await this.shift({ kind: 'rows', at, count: rows }, `插入 ${rows} 行`);
	}

	/** Takes away the rows selected. */
	async deleteRows(): Promise<void> {
		const current = this.requireCells();
		const count = current.cells.last.row - current.cells.first.row + 1;
		if (count >= LAST_ROW) throw new AppError('unsupported', '不能删除整张工作表的行');
		await this.shift({ kind: 'rows', at: current.cells.first.row + 1, count: -count }, `删除 ${count} 行`);
	}

	/** Inserts as many columns as are selected, to the left of them or to the right. */
	async insertColumns(where: 'left' | 'right' = 'left'): Promise<void> {
		const current = this.requireCells();
		const columns = current.cells.last.column - current.cells.first.column + 1;
		const at = (where === 'left' ? current.cells.first.column : current.cells.last.column + 1) + 1;
		await this.shift({ kind: 'columns', at, count: columns }, `插入 ${columns} 列`);
	}

	/** Takes away the columns selected. */
	async deleteColumns(): Promise<void> {
		const current = this.requireCells();
		const count = current.cells.last.column - current.cells.first.column + 1;
		if (count >= LAST_COLUMN) throw new AppError('unsupported', '不能删除整张工作表的列');
		await this.shift({ kind: 'columns', at: current.cells.first.column + 1, count: -count }, `删除 ${count} 列`);
	}

	/** Gives the columns selected a width in characters, or the sheet's default when null. */
	async setColumnWidth(width: number | null, rect?: Rectangle): Promise<void> {
		const current = this.requireCells();
		const area = rect ?? current.cells;
		if (area.last.column - area.first.column >= 20_000) throw new AppError('resource-limit', '请选择要调整的列（一次最多 20000 列）');
		if (width !== null && !(width > 0 && width <= 255)) throw new AppError('unsupported', '列宽要在 0 到 255 之间');
		await this.rebuild(width === null ? '恢复默认列宽' : `列宽设为 ${width}`, (pkg) => setColumnWidths(this.unlockedSheet(pkg, current.sheet.name), area.first.column + 1, area.last.column + 1, width), Plan.keep);
	}

	/** Gives the rows selected a height in points, or the sheet's default when null. */
	async setRowHeight(height: number | null, rect?: Rectangle): Promise<void> {
		const current = this.requireCells();
		const area = rect ?? current.cells;
		if (area.last.row - area.first.row >= 20_000) throw new AppError('resource-limit', '请选择要调整的行（一次最多 20000 行）');
		if (height !== null && !(height > 0 && height <= 409)) throw new AppError('unsupported', '行高要在 0 到 409 之间');
		await this.rebuild(height === null ? '恢复默认行高' : `行高设为 ${height}`, (pkg) => setRowHeights(this.unlockedSheet(pkg, current.sheet.name), area.first.row + 1, area.last.row + 1, height), Plan.keep);
	}

	/** Freezes the first row or the first column, or everything above and left of the active cell; `none` unfreezes. Freezing what is frozen unfreezes it. */
	async freeze(mode: FreezeMode): Promise<void> {
		const current = this.requireCells();
		const label = { rows: '首行', columns: '首列', at: '至当前单元格', none: '' }[mode];
		await this.rebuild(
			mode === 'none' ? '取消冻结' : `冻结${label}`,
			(pkg) => {
				const doc = this.unlockedSheet(pkg, current.sheet.name);
				const now = freezeOf(doc);
				const at = current.active ?? current.cells.first;
				const next =
					mode === 'none' ? { columns: 0, rows: 0 }
					: mode === 'rows' ? { columns: now.columns, rows: now.rows > 0 ? 0 : 1 }
						: mode === 'columns' ? { columns: now.columns > 0 ? 0 : 1, rows: now.rows }
							: { columns: at.column, rows: at.row };
				setFreeze(doc, next);
			},
			Plan.keep,
		);
	}

	/** A worksheet of the package that may be changed: found by name, and not protected. */
	private unlockedSheet(pkg: DocxPackage, sheet: string): XmlDocument {
		const entry = sheetsOf(pkg).find((one) => one.name === sheet);
		if (!entry) throw new AppError('unsupported', `工作簿里没有工作表「${sheet}」`);
		const doc = sheetDoc(pkg, entry.part);
		if (sheetLocked(doc)) throw new AppError('permission', '这张工作表受保护，不能改变它的行列和格式；请先撤销工作表保护');
		return doc;
	}

	/** The workbook's sheets may be added to, taken away, named again and moved. */
	private unlockedWorkbook(pkg: DocxPackage): void {
		if (structureLocked(pkg)) throw new AppError('permission', '工作簿的结构受保护，不能增删、重命名或移动工作表');
	}

	/** Adds an empty worksheet after the one selected, or where `index` says. */
	async insertSheet(name?: string, index?: number): Promise<void> {
		const current = this.selection();
		const place = index ?? (current ? current.sheet.index + 1 : this.sheets.length);
		const sheet = name ?? this.nextSheetName();
		await this.rebuild(`插入工作表「${sheet}」`, (pkg) => {
			this.unlockedWorkbook(pkg);
			insertSheet(pkg, sheet, place);
		}, () => ({ sheet, index: place, cells: null, active: null }));
	}

	/** A name no sheet has yet: Sheet1, Sheet2, and so on. */
	private nextSheetName(): string {
		const taken = new Set(this.sheets.map((one) => one.name));
		let number = 1;
		while (taken.has(`Sheet${number}`)) number += 1;
		return `Sheet${number}`;
	}

	/** Copies the sheet selected with everything on it — what it draws, and its pivot tables each as a table of the copy's own — and goes to the copy. */
	async copySheet(name?: string): Promise<void> {
		const current = this.requireSelection();
		const wanted = name ?? this.spareName(current.sheet.name);
		const place = current.sheet.index + 1;
		await this.rebuild(`复制工作表「${current.sheet.name}」`, (pkg) => {
			this.unlockedWorkbook(pkg);
			copySheet(pkg, current.sheet.name, wanted, place);
			adoptCopiedPivots(pkg, wanted);
		}, () => ({ sheet: wanted, index: place, cells: current.cells, active: current.active }));
	}

	/** Takes the sheet selected away, with the pivot tables on it and what only they used; the last one shown stays. */
	async deleteSheet(): Promise<void> {
		const current = this.requireSelection();
		if (this.sheets.filter((one) => one.visibility === 'visible').length <= 1) throw new AppError('unsupported', '不能删除最后一张可见的工作表');
		const index = Math.max(0, Math.min(current.sheet.index, this.sheets.length - 2));
		await this.rebuild(`删除工作表「${current.sheet.name}」`, (pkg) => {
			this.unlockedWorkbook(pkg);
			deleteSheet(pkg, current.sheet.name);
			pruneCaches(pkg);
		}, () => ({ sheet: null, index, cells: null, active: null }));
	}

	/** Gives the sheet selected another name; every reference to it is written again. */
	async renameSheet(name: string): Promise<void> {
		const current = this.requireSelection();
		if (this.opened) {
			const problem = sheetNameProblem(this.opened, name, current.sheet.name);
			if (problem) throw new AppError('unsupported', problem);
		}
		await this.rebuild(`工作表改名为「${name}」`, (pkg) => {
			this.unlockedWorkbook(pkg);
			renameSheet(pkg, current.sheet.name, name);
		}, () => ({ sheet: name, index: current.sheet.index, cells: current.cells, active: current.active }));
	}

	/** Moves the sheet selected to a place in the workbook's order. */
	async moveSheet(to: number): Promise<void> {
		const current = this.requireSelection();
		const place = Math.max(0, Math.min(to, this.sheets.length - 1));
		if (place === current.sheet.index) return;
		await this.rebuild('移动工作表', (pkg) => {
			this.unlockedWorkbook(pkg);
			moveSheet(pkg, current.sheet.name, place);
		}, () => ({ sheet: current.sheet.name, index: place, cells: current.cells, active: current.active }));
	}

	/** Hides the sheet selected; the last one shown stays shown. */
	async hideSheet(): Promise<void> {
		const current = this.requireSelection();
		if (this.sheets.filter((one) => one.visibility === 'visible').length <= 1) throw new AppError('unsupported', '不能隐藏最后一张可见的工作表');
		const first = this.sheets.find((one) => one.visibility === 'visible' && one.name !== current.sheet.name);
		await this.rebuild(`隐藏工作表「${current.sheet.name}」`, (pkg) => {
			this.unlockedWorkbook(pkg);
			setSheetState(pkg, current.sheet.name, 'hidden');
		}, () => ({ sheet: first?.name ?? null, index: first?.index ?? 0, cells: null, active: null }));
	}

	/** Shows a hidden sheet and goes to it. */
	async showSheet(name: string): Promise<void> {
		const sheet = this.sheets.find((one) => one.name === name);
		if (!sheet) throw new AppError('unsupported', `工作簿里没有工作表「${name}」`);
		if (sheet.visibility !== 'visible') {
			await this.rebuild(`显示工作表「${name}」`, (pkg) => {
				this.unlockedWorkbook(pkg);
				setSheetState(pkg, name, 'visible');
			}, () => ({ sheet: name, index: sheet.index, cells: null, active: null }));
			return;
		}
		await this.select(name, null);
	}

	/** A name for a copy of a sheet: the sheet's name with " 副本", then with a number, as Excel does, within 31 characters. */
	private spareName(name: string): string {
		const taken = new Set(this.sheets.map((one) => one.name.toLowerCase()));
		const base = name.replace(/ 副本( \d+)?$/, '');
		const spare = `${base} 副本`;
		let wanted = spare.slice(0, 31);
		let number = 2;
		while (taken.has(wanted.toLowerCase())) {
			wanted = `${spare.slice(0, 31 - String(number).length - 1)} ${number}`;
			number += 1;
		}
		return wanted;
	}

	private requireSelection(): Selection {
		const current = this.selection();
		if (!current) throw new AppError('unsupported', '请先选中一张工作表');
		return current;
	}

	/** The cells where they went after rows or columns moved: the same sheet, the selection where it is now. */
	private planAfter(selection: Selection | null, movement: Movement): Plan {
		if (!selection) return { sheet: null, index: 0, cells: null, active: null };
		const was = selection.cells ?? { first: { row: 0, column: 0 }, last: { row: 0, column: 0 } };
		const cells = movedRectangle(was, movement);
		const at = Math.min(movement.at - 1, (movement.kind === 'rows' ? LAST_ROW : LAST_COLUMN) - 2);
		const point = { row: movement.kind === 'rows' ? at : 0, column: movement.kind === 'columns' ? at : 0 };
		return { sheet: selection.sheet.name, index: selection.sheet.index, cells: cells ?? { first: point, last: point }, active: selection.active ? movedPoint(selection.active, movement) : null };
	}

	/**
	 * Makes a change in the file rather than in the engine: the engine writes the file, the change is made in it, and it is looked at before it replaces what is shown — every sheet must still be a worksheet — then opened in the engine, and the selection put back.
	 * What the change did to the results of formulas is computed again apart from the editor before that; what the engine had changed before is kept as a step of its own, so that it can be undone separately.
	 */
	private async rebuild(label: string, change: (pkg: DocxPackage) => void, planFor: (selection: Selection | null) => Plan): Promise<void> {
		if (this.readOnly) throw new AppError('permission', '只读显示不能修改；请在标签页中打开后编辑');
		const api = this.engine();
		if (this.working) throw new AppError('conflict', '上一个操作还没有结束');
		this.working = true;
		this.notify();
		try {
			await api.whenHydrated();
			// What the user was typing counts as written before the file is read.
			await api.version();
			const plan = planFor(this.selection());
			const hadEdits = this.edited || this.commandEnabled('undo');
			const before = new Uint8Array(await api.save());
			this.replacing = true;
			const opened = this.loaded;
			const pkg = await DocxPackage.open(before);
			change(pkg);
			const made = await DocxPackage.open(new Uint8Array(await pkg.bytes()));
			const recomputed = await this.recompute(made);
			const after = recomputed.bytes;
			const checked = await DocxPackage.open(after);
			for (const one of sheetsOf(checked)) sheetDoc(checked, one.part);
			this.notePivots(checked);
			try {
				await this.replace(after, plan);
			} catch (error) {
				await this.backTo(before, plan);
				if (hadEdits) this.remember({ label: '此前的编辑', before: opened, after: before });
				throw error;
			}
			if (hadEdits) this.remember({ label: '此前的编辑', before: opened, after: before });
			this.remember({ label, before, after });
			this.future = [];
			this.calculation = { ...this.calculation, exhausted: recomputed.exhausted, unrefreshed: recomputed.unrefreshed };
			this.changed();
		} finally {
			this.working = false;
			this.replacing = false;
			this.notify();
		}
	}

	/**
	 * Computes the results of a changed file's formulas apart from the editor, where the file has formulas and the device can. The editor keeps
	 * the results a file stores until a cell is edited itself: a reference the change left dangling would go on showing the number it had, in the
	 * file as in the editor, beside a formula that no longer has it.
	 */
	private async recompute(changed: DocxPackage): Promise<{ bytes: Uint8Array; exhausted: boolean; unrefreshed: boolean }> {
		const bytes = new Uint8Array(await changed.bytes());
		const plain = { bytes, exhausted: false, unrefreshed: false };
		if (!this.recalculator || !sheetsOf(changed).some((one) => changed.text(one.part).includes('<f'))) return plain;
		try {
			const result = await this.recalculator(bytes);
			return { bytes: result.bytes, exhausted: result.budgetExhausted, unrefreshed: false };
		} catch {
			// The change stands; what it did to the results is left as the file had them, and that is said.
			return { ...plain, unrefreshed: true };
		}
	}

	private remember(step: Step): void {
		this.past.push(step);
		if (this.past.length > HISTORY_LIMIT) this.past.shift();
	}

	/**
	 * Shows the workbook as it was before a change the editor did not come to show, so that the editor is not left without one. Where it cannot
	 * show that either, the document is of no workbook until the editor shows one, and says so: what it read of the file's structure is not
	 * trusted then.
	 */
	private async backTo(bytes: Uint8Array, plan: Plan): Promise<void> {
		try {
			await this.replace(bytes, plan);
		} catch {
			this.api = null;
			this.opened = null;
			this.sheets = [];
			this.edited = false;
			this.notify();
		}
	}

	/** Opens other bytes in the editor and puts the selection back. */
	private async replace(bytes: Uint8Array, plan: Plan): Promise<void> {
		if (!this.loader) throw new AppError('engine-unavailable', '编辑器尚未就绪');
		// What takes the grid's room makes way first: the editor says a workbook is shown once the grid has painted it, and the grid paints only where it has room.
		for (const one of this.reloading) one();
		const painted = this.view.painted();
		await this.loader(bytes);
		// The new workbook is open, and not yet on screen: a click or a keystroke that comes now would meet a grid that is not there.
		await painted;
		this.loaded = bytes;
		this.opened = await DocxPackage.open(bytes);
		this.edited = false;
		this.sheets = await this.catalog();
		const sheet = this.sheets.find((one) => one.name === plan.sheet) ?? this.sheets[Math.min(Math.max(plan.index, 0), this.sheets.length - 1)];
		if (!sheet) return;
		const cells = plan.cells ?? { first: { row: 0, column: 0 }, last: { row: 0, column: 0 } };
		await this.navigate(sheet.name, { first: cells.first, last: plan.active ?? cells.last }, false);
		this.notify();
	}

	canUndo(): boolean {
		return this.past.length > 0 || this.commandEnabled('undo');
	}

	canRedo(): boolean {
		return this.future.length > 0 || this.commandEnabled('redo');
	}

	/** Undoes the last change: the engine's own while it has one, then the changes made in the file, each by opening the file as it was before it. */
	async undo(): Promise<boolean> {
		this.refuseReadOnly();
		if (this.commandEnabled('undo')) {
			await this.command('undo');
			// What the engine undid may have been a merge or a split; what is read of the file's structure is read again.
			await this.refreshFile();
			this.notify();
			return true;
		}
		return this.stepBack(this.past, this.future, 'before');
	}

	async redo(): Promise<boolean> {
		this.refuseReadOnly();
		if (this.future.length === 0 && this.commandEnabled('redo')) {
			await this.command('redo');
			await this.refreshFile();
			this.notify();
			return true;
		}
		return this.stepBack(this.future, this.past, 'after');
	}

	private refuseReadOnly(): void {
		if (this.readOnly) throw new AppError('permission', '只读显示不能撤销或重做；请在标签页中打开后编辑');
	}

	private async stepBack(from: Step[], to: Step[], which: 'before' | 'after'): Promise<boolean> {
		const one = from[from.length - 1];
		if (!one) return false;
		if (this.working) throw new AppError('conflict', '上一个操作还没有结束');
		this.working = true;
		try {
			const api = this.engine();
			await api.whenHydrated();
			// What the user was typing counts as written before the file is read.
			await api.version();
			// What was edited since the file was opened counts as written: it is what is shown again where the editor cannot show the file as it was.
			const hadEdits = this.edited || this.commandEnabled('undo');
			const current = new Uint8Array(await api.save());
			this.replacing = true;
			const opened = this.loaded;
			const plan = Plan.keep(this.selection());
			from.pop();
			try {
				await this.replace(new Uint8Array(one[which]), plan);
			} catch (error) {
				await this.backTo(current, plan);
				from.push(one);
				if (hadEdits) this.remember({ label: '此前的编辑', before: opened, after: current });
				throw error;
			}
			to.push(one);
			this.changed();
		} finally {
			this.working = false;
			this.replacing = false;
		}
		return true;
	}

	/** Keeps what the cells selected look like and hold, to give other cells. */
	async copy(): Promise<{ rows: number; columns: number }> {
		const current = this.requireCells();
		await this.engine().version();
		const pkg = await DocxPackage.open(new Uint8Array(await this.engine().save()));
		const rect = current.cells;
		const filed = filedCells(pkg, current.sheet.name, { column: rect.first.column + 1, row: rect.first.row + 1 }, { column: rect.last.column + 1, row: rect.last.row + 1 });
		this.clipboard = {
			sheet: current.sheet.name,
			at: { row: rect.first.row, column: rect.first.column },
			rows: filed.length,
			columns: filed[0]?.length ?? 0,
			cells: filed.map((line) =>
				line.map((one) => {
					const formats = formatsOf(pkg, one.style);
					return { value: one.value, formula: one.formula, numberFormat: formats.numberFormat, patch: formats.patch };
				}),
			),
		};
		this.notify();
		return { rows: this.clipboard.rows, columns: this.clipboard.columns };
	}

	/** Copies the cells selected and then makes them empty, as a cut does when it is pasted at once. */
	async cut(): Promise<{ rows: number; columns: number }> {
		const current = this.requireCells();
		const copied = await this.copy();
		await this.clear(current.cells);
		return copied;
	}

	/** Whether anything was copied and not yet forgotten. */
	hasCopy(): boolean {
		return this.clipboard !== null;
	}

	/** Gives the cells copied to the rectangle selected, or from its first cell on; the formulas move as a copy moves them. */
	async paste(): Promise<{ rows: number; columns: number }> {
		const copied = this.clipboard;
		if (!copied) throw new AppError('unsupported', '还没有复制单元格');
		const current = this.requireCells();
		const rows = current.cells.last.row - current.cells.first.row + 1;
		const columns = current.cells.last.column - current.cells.first.column + 1;
		const one = rows === 1 && columns === 1;
		if (!one && (rows !== copied.rows || columns !== copied.columns)) throw new AppError('unsupported', `选择区域要和复制的一样大（${copied.rows} 行 ${copied.columns} 列），或只选一个单元格`);
		const area: Rectangle = one ? { first: current.cells.first, last: { row: current.cells.first.row + copied.rows - 1, column: current.cells.first.column + copied.columns - 1 } } : current.cells;
		// A formula goes as a copy moves it: by as many rows and columns as its new cell is from the one it was copied from.
		const move = { rows: area.first.row - copied.at.row, columns: area.first.column - copied.at.column };
		const steps: XlsxEditStep[] = [];
		// What each cell holds, in runs along the rows: a run of formulas, then a run of values.
		for (let row = 0; row < copied.rows; row++) {
			let run: { kind: 'formula'; start: number; items: string[] } | { kind: 'value'; start: number; items: XlsxCellValue[] } | null = null;
			const flush = (): void => {
				if (!run) return;
				const rect = { first: { row: area.first.row + row, column: area.first.column + run.start }, last: { row: area.first.row + row, column: area.first.column + run.start + run.items.length - 1 } };
				steps.push(run.kind === 'formula' ? { op: 'setFormulas', target: this.target(current.sheet.id, rect), formulas: [run.items] } : { op: 'setCellValues', target: this.target(current.sheet.id, rect), values: [run.items] });
				run = null;
			};
			for (let column = 0; column < copied.columns; column++) {
				const cell = copied.cells[row]?.[column];
				const kind = cell?.formula != null ? 'formula' : 'value';
				if (!run || run.kind !== kind) {
					flush();
					run = kind === 'formula' ? { kind, start: column, items: [] } : { kind, start: column, items: [] };
				}
				if (run.kind === 'formula') run.items.push(copiedFormula(cell?.formula ?? '', move.rows, move.columns));
				else run.items.push(cell?.value ?? { kind: 'empty' });
			}
			flush();
		}
		// What each cell looks like, for the cells that look the same, in runs along the rows.
		const looks = new Map<string, { numberFormat: string | null; patch: RangeStylePatch; points: Point[] }>();
		copied.cells.forEach((line, row) =>
			line.forEach((cell, column) => {
				const key = `${cell.numberFormat ?? ''}\u0000${JSON.stringify(cell.patch)}`;
				const look = looks.get(key) ?? { numberFormat: cell.numberFormat, patch: cell.patch, points: [] };
				look.points.push({ row: area.first.row + row, column: area.first.column + column });
				looks.set(key, look);
			}),
		);
		for (const look of looks.values()) {
			let run: { start: Point; end: Point } | null = null;
			const flush = (): void => {
				if (!run) return;
				const rect = { first: run.start, last: run.end };
				if (look.numberFormat) steps.push({ op: 'setNumberFormat', target: this.target(current.sheet.id, rect), format: { type: 'custom', pattern: look.numberFormat } });
				if (Object.keys(look.patch).length > 0) steps.push({ op: 'patchStyle', target: this.target(current.sheet.id, rect), patch: look.patch });
				run = null;
			};
			for (const point of look.points) {
				if (run && run.end.row === point.row && run.end.column + 1 === point.column) run.end = point;
				else {
					flush();
					run = { start: point, end: point };
				}
			}
			flush();
		}
		await this.apply(steps);
		this.notify();
		return { rows: copied.rows, columns: copied.columns };
	}

	/** Ends the typing under way as a spreadsheet's own save does: the cell open takes what was typed, and is closed. Nothing is done when none is. Waits first for a change made through the document to end, as what is typed meanwhile would be written to what is going. */
	async settleInput(): Promise<void> {
		await this.waitForWork();
		// A read of the engine runs after pending input: the editor commits what is typed and closes before it answers.
		try {
			await this.engine().version();
		} catch (error) {
			// What a rule of the file refused stays in the cell, open: the editor keeps it there and refuses every read until it is changed or given
			// up. A save asked for cannot take it, and says that rather than the engine's own error.
			if (error instanceof Error && error.name === 'XlsxCommandAdmissionError') throw new AppError('unsupported', `${error.message}。它还留在单元格里，没有保存：改成允许的值，或按 Esc 放弃它`);
			throw error;
		}
	}

	/** The file as it is saved: what the engine writes, with the workbook opening at a sheet that is shown when the user is on a hidden one. Nothing is exported while a cell is open to typing, which a save made on its own leaves as it is, nor while a change made through the document is at work. */
	async export(): Promise<Uint8Array> {
		await this.waitForWork();
		const api = this.engine();
		await api.whenHydrated();
		const bytes = new Uint8Array(await this.saved());
		const current = this.selection();
		if (!current || current.sheet.visibility === 'visible') return bytes;
		const pkg = await DocxPackage.open(bytes);
		const first = sheetsOf(pkg).findIndex((one) => one.state === 'visible');
		if (first < 0 || activeSheetIndex(pkg) === first) return bytes;
		activateSheet(pkg, first);
		return new Uint8Array(await pkg.bytes());
	}

	/** What the engine writes now; refused, as `input-pending`, while the user is typing in a cell. */
	private async saved(): Promise<Uint8Array> {
		try {
			return await this.engine().save();
		} catch (error) {
			const code = (error as { code?: unknown } | null)?.code;
			if (code === 'input-pending') throw new AppError('input-pending', '单元格还在输入中，保存等输入结束', { code });
			throw error;
		}
	}

	/** Gives the workbook a name for cells or a value; `localSheet` names one sheet, `null` the whole workbook. */
	async defineName(name: string, refersTo: string, localSheet: string | null = null): Promise<void> {
		const problem = definedNameProblem(name);
		if (problem) throw new AppError('unsupported', problem);
		const index = localSheet === null ? null : (this.sheets.find((one) => one.name === localSheet)?.index ?? null);
		if (localSheet !== null && index === null) throw new AppError('unsupported', `工作簿里没有工作表「${localSheet}」`);
		await this.rebuild(`命名区域「${name}」`, (pkg) => setDefinedName(pkg, name, refersTo, index), Plan.keep);
	}

	/** Takes a name away. */
	async undefineName(name: string, localSheet: string | null = null): Promise<void> {
		const index = localSheet === null ? null : (this.sheets.find((one) => one.name === localSheet)?.index ?? null);
		if (!this.definedNames().some((one) => one.name === name && one.localSheet === index)) throw new AppError('unsupported', `没有名称「${name}」`);
		await this.rebuild(`删除名称「${name}」`, (pkg) => removeDefinedName(pkg, name, index), Plan.keep);
	}

	/** The merged rectangles of the active sheet, as references. */
	merges(): string[] {
		return this.withSheet((doc) => mergesOf(doc).map((area) => areaName(area))) ?? [];
	}

	/** Makes one cell of the rectangle selected, as the engine merges them: what the first cell holds is what it shows, and the other cells keep what they hold out of sight until the cell is split. Merged rectangles the selection touches become part of it. */
	async merge(): Promise<void> {
		const current = this.requireCells();
		if (current.cells.first.row === current.cells.last.row && current.cells.first.column === current.cells.last.column) throw new AppError('unsupported', '要合并，请选择两个以上的单元格');
		await this.command('merge', { value: 'all' });
		// The engine changed the file it holds; what is read of the file's structure is read again.
		await this.refreshFile();
		this.notify();
	}

	/** Splits every merged rectangle that has a cell among those selected; says how many were split. */
	async unmerge(): Promise<{ removed: number }> {
		const current = this.requireCells();
		await this.refreshFile();
		const before = this.merges().filter((ref) => overlapping(areaOf(ref), this.filed(current.cells))).length;
		await this.command('merge', { value: 'unmerge' });
		await this.refreshFile();
		this.notify();
		return { removed: before - this.merges().filter((ref) => overlapping(areaOf(ref), this.filed(current.cells))).length };
	}

	/** The conditional rules of the active sheet, as the file last opened keeps them. */
	conditions(): KeptRule[] {
		const sheet = this.selection()?.sheet.name;
		return sheet && this.opened ? rulesIn(this.opened, sheet) : [];
	}

	/** Reads the file again as the engine now holds it, for what the controls show of it. It is refused while a cell is open to typing, as the engine's own save is; a control asks for it when the user has come to it, which closes the cell. */
	async refreshFile(): Promise<void> {
		if (!this.api || this.working) return;
		const bytes = new Uint8Array(await this.saved());
		this.opened = await DocxPackage.open(bytes);
	}

	/** Gives the cells selected a conditional rule: those whose value compares to numbers as said are filled with a colour. */
	async addCondition(rule: Rule, rect?: Rectangle): Promise<void> {
		const current = this.requireCells();
		const area = rect ?? current.cells;
		await this.rebuild(`条件格式：${COMPARISONS[rule.comparison]?.label ?? ''} ${rule.values.join(' 和 ')}`, (pkg) => addRule(pkg, this.unlockedSheet(pkg, current.sheet.name), this.filed(area), rule), Plan.keep);
	}

	/** Takes the conditional rules away that name the cells selected. */
	async clearConditions(rect?: Rectangle): Promise<{ removed: number }> {
		const current = this.requireCells();
		const area = rect ?? current.cells;
		let removed = 0;
		await this.rebuild('清除条件格式', (pkg) => {
			removed = removeRules(this.unlockedSheet(pkg, current.sheet.name), this.filed(area));
		}, Plan.keep);
		return { removed };
	}

	/** A rectangle from 1, as the file counts cells. */
	private filed(rect: Rectangle): Area {
		return { first: { column: rect.first.column + 1, row: rect.first.row + 1 }, last: { column: rect.last.column + 1, row: rect.last.row + 1 } };
	}
}
