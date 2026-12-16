/**
 * The workbook's own controls, above the engine's toolbar: what the engine
 * has no button for and no way to do — rows and columns, their sizes,
 * freezing, the sheets themselves, sorting, filtering and the rules of what a
 * cell may hold — and, for a phone, the copy, cut, paste and clear that a
 * keyboard otherwise gives. They are plain elements beside the editor, and
 * every one of them does its work through the document.
 */
import { askChoice, askDialog, type DialogChoice, type DialogField } from '../../core/dialog';
import { element, setText } from '../../core/dom';
import { isAppError } from '../../core/contracts';
import { a1Of, parseReference, refToA1 } from './sheet-cells';
import { COMPARISONS, type Comparison } from './conditions';
import type { Condition, FilterColumn, Test, TextTest } from './filter';
import { quotedWhenNeeded } from './formula';
import { areaName, areaOf, overlapping, type Area, type Cell } from './sheets';
import { EMPTY_LIST, type Operator, type Rule as InputRule } from './validation';
import { PALETTES, anchorName, paletteOf, type ChartKind, type ChartSource, type LegendPlace } from './charts';
import { AGGREGATE_LABELS, type PivotAggregate, type PivotLayout, type PivotPlace, type SheetPivot } from './pivot';
import type { Rectangle, SheetInfo, WorkbookDocument } from './workbook';

/** What one control does. An error it throws is shown in the status line, not thrown on. */
export type WorkbookItem = { label: string; run: (book: WorkbookDocument) => void | Promise<void>; title?: string; enabled?(book: WorkbookDocument): boolean };
export type WorkbookGroup = { label: string; items: WorkbookItem[] };

/** The fonts offered by name: those the editor's own toolbar lists, and those Chinese text is set in. */
const FONTS = ['Calibri', 'Arial', 'Cambria', 'Georgia', 'Roboto', 'Times New Roman', 'SimSun（宋体）', 'SimHei（黑体）', 'Microsoft YaHei（微软雅黑）', 'KaiTi（楷体）', 'FangSong（仿宋）', 'DengXian（等线）'];
/** What a font is called in the file: the name before the bracket. */
const familyOf = (label: string): string => label.replace(/（.*$/, '');
const KEEP = { label: '（不改）', value: '' };
/** The colours offered by name, and one of the user's own; `custom` says the colour below is the one. */
const COLOURS: Array<[string, string]> = [
	['黑色', '#000000'],
	['白色', '#ffffff'],
	['红色', '#ff0000'],
	['绿色', '#008000'],
	['蓝色', '#0000ff'],
	['黄色', '#ffff00'],
];
const colourFields = (name: string, label: string, now: string | null): DialogField[] => [
	{ name, label, type: 'select', value: '', options: [KEEP, ...COLOURS.map(([named, value]) => ({ label: named, value })), { label: '自定（用下面的颜色）', value: 'custom' }] },
	{ name: `${name}Custom`, label: `自定${label}`, type: 'color', value: now ?? '#000000' },
];
const onOff = (on: string, off: string): DialogChoice[] => [KEEP, { label: on, value: 'on' }, { label: off, value: 'off' }];
/** How long a drag may go without being heard of before the panel stops waiting for it; a drag out of the window may never say it ended. */
const DRAG_PATIENCE = 10_000;

/** What each place of a report is called. */
const PLACE_LABELS: Record<PivotPlace, string> = { filters: '筛选', columns: '列', rows: '行', values: '值' };
/** The places a field can be moved to from the button beside it, as the menu lists them; a field in no place cannot be taken out. */
const MOVES: Array<[string, PivotPlace | null]> = [
	['移到筛选', 'filters'],
	['移到列', 'columns'],
	['移到行', 'rows'],
	['移到值', 'values'],
	['移出透视表', null],
];

/** A rectangle as a reference: `A1` or `B2:C4`. */
const addressOf = (cells: Rectangle | null): string => {
	if (!cells) return '';
	const single = cells.first.row === cells.last.row && cells.first.column === cells.last.column;
	return a1Of(cells.first.column + 1, cells.first.row + 1) + (single ? '' : `:${a1Of(cells.last.column + 1, cells.last.row + 1)}`);
};

/** A rectangle as a dialog takes it — `A1:E5`, with the sheet's name allowed before it. */
const areaFrom = (text: string): Area => {
	const bare = text.trim().replace(/^[^!]+!/, '');
	if (bare === '') throw new Error('请填写区域，如 A1:E5');
	return areaOf(bare);
};

/** Below this width in pixels a grid has no room for a chart to the right of its data: there a chart made goes under the data. */
const NARROW_GRID = 720;

/**
 * The cell a chart goes on when it goes under a rectangle of data: a row left free between them, and not in column A — the editor paints a chart that
 * starts in the first column, or in the first row, one cell wide or high.
 */
const underData = (area: Area): Area => {
	const cell = { column: Math.max(area.first.column, 2), row: area.last.row + 2 };
	return { first: cell, last: cell };
};

/** The letters of a column, as the headers of the grid name it. */
const letters = (column: number): string => a1Of(column, 1).replace(/\d+$/, '');

/** The columns of a rectangle as a dialog lists them: by their place in it, each with what it is called. */
const columnChoices = (area: Area, titles: string[]): DialogChoice[] =>
	Array.from({ length: area.last.column - area.first.column + 1 }, (_, at) => ({ value: String(at), label: `${letters(area.first.column + at)}：${titles[at] ?? ''}` }));

/** What one column of a filter is to meet, as it is said to the user. */
const OPERATOR_LABELS: Record<Operator, string> = {
	between: '介于',
	notBetween: '不介于',
	equal: '等于',
	notEqual: '不等于',
	greaterThan: '大于',
	greaterThanOrEqual: '不小于',
	lessThan: '小于',
	lessThanOrEqual: '不大于',
};

const TEST_LABELS: Record<Test['operator'], string> = {
	contains: '包含',
	notContains: '不包含',
	equal: '等于',
	notEqual: '不等于',
	beginsWith: '开头是',
	endsWith: '结尾是',
	greaterThan: '大于',
	greaterThanOrEqual: '不小于',
	lessThan: '小于',
	lessThanOrEqual: '不大于',
};

/** What a condition of a filter asks, as it is said to the user. */
const conditionSaid = (condition: Condition): string => {
	if (condition.kind === 'values') {
		const named = condition.values.slice(0, 5).map((one) => `“${one}”`).join('、') + (condition.values.length > 5 ? '…' : '');
		return `只显示${named}${condition.blanks ? `${named ? '和' : ''}空单元格` : ''}`;
	}
	if (condition.kind === 'blanks') return '只显示空单元格';
	if (condition.kind === 'notBlank') return '只显示不空的单元格';
	const tests = condition.tests.map((one) => `${TEST_LABELS[one.operator]}${'text' in one ? `“${one.text}”` : one.number}`);
	return `只显示${tests.join(condition.kind === 'all' ? '并且' : '或者')}`;
};

/** What a dialog may ask of a column of a filter. */
type ConditionKind = 'choose' | 'clear' | 'between' | 'blanks' | 'notBlank' | TextTest['operator'];

/** The kinds of chart a dialog offers, and where a legend may stand. */
const CHART_KINDS: Array<{ value: ChartKind; label: string }> = [
	{ value: 'bar', label: '柱形图' },
	{ value: 'line', label: '折线图' },
	{ value: 'pie', label: '饼图' },
];
const KIND_LABELS: Record<ChartKind, string> = { bar: '柱形图', line: '折线图', pie: '饼图' };
const LEGENDS: Array<{ value: string; label: string }> = [
	{ value: 'r', label: '右侧' },
	{ value: 'b', label: '下方' },
	{ value: 't', label: '上方' },
	{ value: 'l', label: '左侧' },
	{ value: 'tr', label: '右上' },
	{ value: '', label: '不显示图例' },
];
const legendOf = (value: string): LegendPlace | null => (value === '' ? null : (value as LegendPlace));
const legendValue = (place: LegendPlace | null): string => place ?? '';

/** Whether the cell the user is on is under a list with values to choose from. */
const fromList = (book: WorkbookDocument): boolean => {
	const current = book.selection();
	if (!current?.cells) return false;
	return book.listFor(current.active ?? current.cells.first).length > 0;
};

/** Whether more than one cell is selected. */
const several = (book: WorkbookDocument): boolean => {
	const cells = book.selection()?.cells;
	return !!cells && (cells.first.row !== cells.last.row || cells.first.column !== cells.last.column);
};

/** Whether a merged rectangle of the sheet has a cell among those selected. */
const mergedWithin = (book: WorkbookDocument): boolean => {
	const cells = book.selection()?.cells;
	if (!cells) return false;
	const area = { first: { column: cells.first.column + 1, row: cells.first.row + 1 }, last: { column: cells.last.column + 1, row: cells.last.row + 1 } };
	return book.merges().some((ref) => overlapping(areaOf(ref), area));
};

export class WorkbookTools {
	readonly el: HTMLElement;
	private readonly statusEl: HTMLElement;
	private readonly waitEl: HTMLElement;
	private readonly sheetEl: HTMLSelectElement;
	private readonly addressEl: HTMLInputElement | null = null;
	private readonly buttons: Array<{ button: HTMLButtonElement; item: WorkbookItem }> = [];
	private readonly timer: number;
	private unwatch: (() => void) | null = null;
	private unfold: (() => void) | null = null;
	/** The button behind which a phone keeps the rows used least; nothing where the controls are read-only. */
	private readonly toggle: HTMLButtonElement | null = null;
	private listed = '';
	/** The sheets as they were last read. */
	private sheets: SheetInfo[] = [];
	/** What a control said of its work; it stays until the user is on other cells. */
	private said = '';
	/** Where the user was when that was said. */
	private where = '';
	/** Whether a change made through a control was at work at the last refresh. */
	private wasBusy = false;
	/** The rows a phone keeps behind its one button; made with the first of them. */
	private more: HTMLElement | null = null;
	/** The pivot table whose fields the panel shows, by the part of its definition; null while the panel is closed. */
	private pivotOpen: string | null = null;
	/** The panel of a pivot table's fields, beside the grid; made with the first table shown. */
	private pivotPanel: HTMLElement | null = null;
	/** The field being dragged from one place to another; the panel is not drawn again until it is let go. */
	private pivotDrag: number | null = null;
	/** When the drag of that field began. */
	private pivotDragAt = 0;
	/** What the panel was last drawn of: the table, its layout and why it may be out of date. */
	private pivotDrawn = '';

	constructor(private readonly options: { host: HTMLElement; book: WorkbookDocument }) {
		const { host, book } = options;
		const doc = host.ownerDocument;
		this.el = element(doc, 'div', { cls: 'anyview-word-tools anyview-xlsx-tools', attr: { role: 'toolbar', 'aria-label': '工作簿工具' } });
		const editor = host.querySelector<HTMLElement>('.anyview-xlsx-editor');
		if (!editor) throw new Error('工作簿的编辑器还没有放进页面');
		host.insertBefore(this.el, editor);
		const sheetRow = this.addRow('工作表');
		this.sheetEl = element(doc, 'select', { cls: 'anyview-word-select anyview-xlsx-sheet', attr: { 'aria-label': '工作表' }, parent: sheetRow });
		this.sheetEl.addEventListener('change', () => void this.safe((one) => one.select(this.sheetEl.value, null, true)));
		this.statusEl = element(doc, 'span', { cls: 'anyview-word-status', attr: { 'aria-live': 'polite' }, parent: this.el });
		this.waitEl = element(doc, 'div', { cls: 'anyview-word-wait anyview-hidden', attr: { 'aria-hidden': 'true' }, parent: editor });
		if (book.readOnly) {
			host.classList.add('anyview-xlsx-host');
			this.timer = window.setInterval(() => this.refresh(), 400);
			return;
		}
		// Shown on a phone alone, where the rows behind it are hidden until it is pressed.
		const toggle = element(doc, 'button', { cls: 'anyview-word-button anyview-xlsx-toggle', text: '更多…', attr: { type: 'button', 'aria-expanded': 'false', title: '显示或隐藏工作表、行列、公式、排序筛选、数据验证、图表、透视表、冻结和尺寸的控件' }, parent: sheetRow });
		this.toggle = toggle;
		toggle.addEventListener('click', () => this.fold(host.classList.contains('anyview-xlsx-open')));
		// The engine's own history ends at the reopening a change in the file needs: these go on across it.
		const history = this.addRow('历史');
		this.addButton(history, { label: '撤销', title: '撤销上一步：最后一次输入，或上一项工作簿操作', run: async (one) => { await one.undo(); }, enabled: (one) => one.canUndo() });
		this.addButton(history, { label: '重做', title: '重做一步', run: async (one) => { await one.redo(); }, enabled: (one) => one.canRedo() });
		// What is typed is calculated as it goes; every formula at once, those left beyond a limit too, is done apart from the editor.
		this.addGroup('公式', [
			{
				label: '全部重算',
				title: '重新计算工作簿里的每一个公式，超出单次计算范围的也在内',
				run: async (one) => {
					await one.recalculateAll();
					const problems = one.calculationSummary();
					this.say(problems ? `已重算全部公式；${problems}` : '已重算全部公式，每个公式都有结果');
				},
				enabled: (one) => one.canRecalculate(),
			},
		], true);
		this.addGroup('工作表', [
			{ label: '插入', title: '在这张工作表后面插入一张空的工作表', run: (one) => one.insertSheet() },
			{ label: '复制', title: '复制这张工作表，连同它上面的图表和图片', run: (one) => one.copySheet() },
			{ label: '删除', title: '删除这张工作表；最后一张可见的工作表不能删除', run: (one) => this.removeSheet(one) },
			{ label: '重命名', title: '给这张工作表换一个名字，公式和命名区域跟着改', run: (one) => this.renameSheet(one) },
			{ label: '◀', title: '向左移动这张工作表', run: (one) => one.moveSheet((one.selection()?.sheet.index ?? 1) - 1) },
			{ label: '▶', title: '向右移动这张工作表', run: (one) => one.moveSheet((one.selection()?.sheet.index ?? -1) + 1) },
			{ label: '隐藏', title: '隐藏这张工作表；最后一张可见的工作表不能隐藏', run: (one) => one.hideSheet() },
			{ label: '显示…', title: '重新显示一张隐藏的工作表', run: (one) => this.showSheet(one) },
			{ label: '名称…', title: '工作簿里的命名区域', run: (one) => this.showNames(one) },
		], true);
		this.addGroup('行和列', [
			{ label: '↑ 上方插入行', title: '在选中的行上方插入同样多的行', run: (one) => one.insertRows('above') },
			{ label: '↓ 下方插入行', title: '在选中的行下方插入同样多的行', run: (one) => one.insertRows('below') },
			{ label: '删除行', title: '删除选中的行', run: (one) => one.deleteRows() },
			{ label: '← 左侧插入列', title: '在选中的列左边插入同样多的列', run: (one) => one.insertColumns('left') },
			{ label: '→ 右侧插入列', title: '在选中的列右边插入同样多的列', run: (one) => one.insertColumns('right') },
			{ label: '删除列', title: '删除选中的列', run: (one) => one.deleteColumns() },
		], true);
		this.addGroup('单元格', [
			{ label: '合并单元格', title: '把选中的单元格合并成一个，只显示左上角的内容', run: async (one) => { await one.merge(); this.say(`合并了 ${addressOf(one.selection()?.cells ?? null)}`); }, enabled: (one) => several(one) },
			{
				label: '拆分单元格',
				title: '把选中的合并单元格拆开，各自的内容重新可见',
				run: async (one) => {
					const { removed } = await one.unmerge();
					this.say(removed === 0 ? '选中的单元格没有合并' : `拆开了 ${removed} 处合并`);
				},
				enabled: (one) => mergedWithin(one),
			},
			{ label: '文本格式', title: '把选中的单元格设为文本：输入 001 这样的内容时保留开头的 0', run: (one) => one.setNumberFormat({ type: 'custom', pattern: '@' }) },
			{ label: '字体和颜色…', title: '改选中单元格的字体、字号、粗体、倾斜、文字和填充颜色、对齐、自动换行：留空或选“不改”的不动', run: (one) => this.askLook(one), enabled: (one) => !!one.selection()?.cells },
		], true);
		// What the engine has no command for: the rows are moved or hidden in the file, and the workbook is shown in the engine again.
		this.addGroup('排序和筛选', [
			{ label: '排序…', title: '按一到三列排序，整行一起移动：内容、格式、公式、批注和超链接', run: (one) => this.askSort(one) },
			{ label: '筛选…', title: '只显示满足条件的行：从值里选、包含文本、数字范围、空值', run: (one) => this.askFilter(one) },
			{ label: '清除筛选', title: '去掉这张工作表的筛选，显示被筛掉的行', run: (one) => this.clearFilter(one), enabled: (one) => one.filterState() !== null },
		], true);
		this.addGroup('数据验证', [
			{ label: '数据验证…', title: '限制单元格能填什么：下拉列表、整数或小数的范围、日期的范围', run: (one) => this.askValidation(one) },
			{ label: '清除验证', title: '去掉选中单元格的数据验证', run: (one) => this.clearValidation(one) },
			{ label: '从列表选择…', title: '从当前单元格的下拉列表里选一个值填入', run: (one) => this.pickFromList(one), enabled: fromList },
		], true);
		// What the editor draws and moves but does not make: a chart is made, changed and taken away in the file.
		this.addGroup('图表', [
			{ label: '插入图表…', title: '把选中的数字画成柱形图、折线图或饼图：每列一个系列，第一列是分类', run: (one) => this.askChart(one), enabled: (one) => !!one.selection()?.cells },
			{ label: '图表…', title: '改选中图表的类型、标题、图例、配色、轴标题和数据源', run: (one) => this.askChartOf(one), enabled: (one) => !!one.chartSelected()?.model },
			{ label: '删除图表', title: '从工作表上去掉选中的图表', run: (one) => this.removeChartOf(one), enabled: (one) => one.chartSelected() !== null },
			{ label: '刷新图表数据', title: '按图表的引用重新读取单元格，更新每个图表保存的数据', run: (one) => this.refreshCharts(one), enabled: (one) => one.charts().length > 0 },
		], true);
		// What the editor knows nothing of: a report is made in the file with a cache of its data, and the cells it shows are written into the sheet.
		this.addGroup('透视表', [
			{ label: '插入透视表…', title: '把一块数据做成透视表：选数据区域和放的位置，再在字段面板里把字段拖到行、列、值或筛选里', run: (one) => this.askPivot(one), enabled: (one) => !!one.selection()?.cells },
			{ label: '字段面板', title: '显示或收起当前透视表的字段：把字段拖到筛选、列、行、值里，或拖出来', run: (one) => this.togglePivot(one), enabled: (one) => one.pivotAtSelection() !== null || this.pivotOpen !== null },
			{ label: '刷新透视表', title: '重新读取数据，按现在的单元格重做这张工作表上的透视表', run: (one) => this.refreshPivotsOf(one), enabled: (one) => one.pivots().length > 0 },
			{ label: '删除透视表', title: '去掉当前透视表和它显示的单元格；数据不变', run: (one) => this.removePivotOf(one), enabled: (one) => one.pivotAtSelection() !== null },
		], true);
		this.addGroup('冻结和尺寸', [
			{ label: '冻结首行', title: '让第一行在滚动时留在上面；再按一次取消', run: (one) => one.freeze('rows') },
			{ label: '冻结首列', title: '让第一列在滚动时留在左边；再按一次取消', run: (one) => one.freeze('columns') },
			{ label: '冻结至当前单元格', title: '让当前单元格上方和左边的行列都留在原处', run: (one) => one.freeze('at') },
			{ label: '取消冻结', title: '取消所有的冻结', run: (one) => one.freeze('none') },
			{ label: '列宽…', title: '设置选中各列的宽度', run: (one) => this.askSize(one, 'columns') },
			{ label: '行高…', title: '设置选中各行的高度', run: (one) => this.askSize(one, 'rows') },
			{ label: '条件格式…', title: '数值满足条件的单元格填上颜色', run: (one) => this.askCondition(one) },
			{ label: '清除条件格式', title: '去掉选中单元格上的条件格式', run: (one) => this.clearConditions(one) },
		], true);
		this.addGroup('剪贴板', [
			{ label: '复制', title: '复制选中的单元格', run: async (one) => { const size = await one.copy(); this.say(`复制了 ${size.rows} 行 ${size.columns} 列`); } },
			{ label: '剪切', title: '复制选中的单元格，然后把它们清空', run: async (one) => { const size = await one.cut(); this.say(`剪切了 ${size.rows} 行 ${size.columns} 列`); } },
			{ label: '粘贴', title: '把复制的单元格放到选中的位置；公式按位置换算', run: async (one) => { const size = await one.paste(); this.say(`粘贴了 ${size.rows} 行 ${size.columns} 列`); }, enabled: (one) => one.hasCopy() },
			{ label: '清空', title: '清空选中的单元格，保留格式', run: (one) => one.clear() },
		]);
		const addressRow = this.addFoldedRow('跳转');
		this.addressEl = element(addressRow.ownerDocument, 'input', { cls: 'anyview-word-select anyview-xlsx-address', attr: { type: 'text', placeholder: '地址或名称，如 A1、B2:D10、汇总!A1', 'aria-label': '跳转到地址或名称' }, parent: addressRow });
		this.addressEl.addEventListener('keydown', (event) => {
			if (event.key !== 'Enter') return;
			event.preventDefault();
			void this.safe((one) => one.goTo(this.addressEl?.value ?? ''));
		});
		this.el.appendChild(this.statusEl);
		host.classList.add('anyview-xlsx-host');
		this.unwatch = book.subscribe(() => this.refresh());
		// While the rows behind the button are shown, a phone's grid has no height, and the editor says a workbook is shown once the grid has
		// painted it: they are folded before the editor is asked to show another.
		this.unfold = book.onReload(() => this.fold(true));
		this.timer = window.setInterval(() => this.refresh(), 400);
	}

	/** Shows the rows a phone keeps behind its button, or hides them again; nothing where there is no such button. */
	private fold(folded: boolean): void {
		const { host } = this.options;
		if (!this.toggle) return;
		host.classList.toggle('anyview-xlsx-open', !folded);
		this.toggle.setAttribute('aria-expanded', String(!folded));
		setText(this.toggle, folded ? '更多…' : '收起');
	}

	private addRow(name: string): HTMLElement {
		return element(this.el.ownerDocument, 'div', { cls: 'anyview-word-row', attr: { role: 'group', 'aria-label': name }, parent: this.el });
	}

	/** A row among those a phone keeps behind its one button; made where the controls have got to. */
	private addFoldedRow(name: string): HTMLElement {
		this.more ??= element(this.el.ownerDocument, 'div', { cls: 'anyview-xlsx-more', attr: { role: 'group', 'aria-label': '工作表、行列、公式、排序和筛选、数据验证、图表、透视表、冻结和尺寸' }, parent: this.el });
		return element(this.el.ownerDocument, 'div', { cls: 'anyview-word-row', attr: { role: 'group', 'aria-label': name }, parent: this.more });
	}

	private addGroup(name: string, items: WorkbookItem[], folded = false): void {
		const row = folded ? this.addFoldedRow(name) : this.addRow(name);
		for (const item of items) this.addButton(row, item);
	}

	private addButton(row: HTMLElement, item: WorkbookItem): void {
		const button = element(row.ownerDocument, 'button', { cls: 'anyview-word-button', text: item.label, attr: { type: 'button', ...(item.title ? { title: item.title } : {}) }, parent: row });
		button.addEventListener('click', () => void this.safe(item.run));
		this.buttons.push({ button, item });
	}

	/** Asks for a width or a height and sets it. */
	private async askSize(book: WorkbookDocument, axis: 'rows' | 'columns'): Promise<void> {
		this.unlocked(book);
		const selection = book.selection();
		const cells = selection?.cells;
		if (!cells) throw new Error('请先选中单元格');
		// The sizes shown are those the engine holds now, as it may have changed them by the handles on the headers.
		await book.refreshFile();
		const current = axis === 'rows' ? book.rowHeight(cells.first.row) : book.columnWidth(cells.first.column);
		const count = axis === 'rows' ? cells.last.row - cells.first.row + 1 : cells.last.column - cells.first.column + 1;
		const answer = await askDialog(this.options.host, {
			title: axis === 'rows' ? '行高' : '列宽',
			message: `选中的 ${count} ${axis === 'rows' ? '行' : '列'}。留空恢复默认的${axis === 'rows' ? '行高' : '列宽'}。`,
			fields: [{ name: 'size', label: axis === 'rows' ? '行高（磅）' : '列宽（字符）', type: 'number', value: current ?? undefined, min: 0, max: axis === 'rows' ? 409 : 255, step: 0.1 }],
			okLabel: '确定',
		});
		if (answer === null) return;
		const text = String(answer.size ?? '').trim();
		if (axis === 'rows') await book.setRowHeight(text === '' ? null : Number(text));
		else await book.setColumnWidth(text === '' ? null : Number(text));
	}

	/**
	 * Asks how the cells selected are to look — each of the font, the size, the weight, the slant, the two colours, the two alignments and the
	 * wrapping that is not left at "no change" — and sets them by the engine's own commands. One dialog for all of it: on a phone the editor's
	 * own toolbar keeps its formatting behind further buttons, one setting at a time.
	 */
	private async askLook(book: WorkbookDocument): Promise<void> {
		this.unlocked(book);
		const cells = book.selection()?.cells;
		if (!cells) throw new Error('请先选中单元格');
		// What is shown is what the file holds now: the engine may have changed it by its own toolbar.
		await book.refreshFile();
		const now = book.look();
		const answer = await askDialog(this.options.host, {
			title: '字体和颜色',
			message: `选中的 ${addressOf(cells)}。只改填了的项；粗体和倾斜按第一格现在的状态（${now.bold ? '粗体' : '非粗体'}、${now.italic ? '倾斜' : '不倾斜'}）判断。`,
			fields: [
				{ name: 'font', label: `字体（现在是 ${now.font ?? '默认'}）`, type: 'select', value: '', options: [KEEP, ...FONTS.map((label) => ({ label, value: label }))] },
				{ name: 'size', label: `字号（现在是 ${now.size ?? '默认'}；留空不改）`, type: 'number', min: 1, max: 409, step: 0.5 },
				{ name: 'bold', label: '粗体', type: 'select', value: '', options: onOff('加粗', '不加粗') },
				{ name: 'italic', label: '倾斜', type: 'select', value: '', options: onOff('倾斜', '不倾斜') },
				...colourFields('textColor', '文字颜色', now.textColor),
				...colourFields('fillColor', '填充颜色', now.fillColor),
				{ name: 'horizontal', label: '水平对齐', type: 'select', value: '', options: [KEEP, { label: '靠左', value: 'left' }, { label: '居中', value: 'center' }, { label: '靠右', value: 'right' }] },
				{ name: 'vertical', label: '垂直对齐', type: 'select', value: '', options: [KEEP, { label: '靠上', value: 'top' }, { label: '居中', value: 'middle' }, { label: '靠下', value: 'bottom' }] },
				{ name: 'wrap', label: '自动换行', type: 'select', value: '', options: onOff('换行', '不换行') },
			],
			okLabel: '应用',
		});
		if (answer === null) return;
		const chosen = (name: string): string => String(answer[name] ?? '');
		const colour = (name: string): string | undefined => {
			const picked = chosen(name);
			return picked === '' ? undefined : picked === 'custom' ? chosen(`${name}Custom`) : picked;
		};
		const size = Number(chosen('size'));
		const changed = await book.setLook({
			font: chosen('font') ? familyOf(chosen('font')) : undefined,
			size: Number.isFinite(size) && size > 0 ? size : undefined,
			bold: chosen('bold') === '' ? undefined : chosen('bold') === 'on',
			italic: chosen('italic') === '' ? undefined : chosen('italic') === 'on',
			textColor: colour('textColor'),
			fillColor: colour('fillColor'),
			horizontal: chosen('horizontal') || undefined,
			vertical: chosen('vertical') || undefined,
			wrap: chosen('wrap') === '' ? undefined : chosen('wrap') === 'on',
		});
		this.say(changed.length === 0 ? `选中的单元格已经是这样了（${addressOf(cells)}）` : `改了 ${addressOf(cells)} 的${changed.join('、')}`);
	}

	private async renameSheet(book: WorkbookDocument): Promise<void> {
		const current = book.selection()?.sheet.name;
		if (!current) throw new Error('请先选中一张工作表');
		const answer = await askDialog(this.options.host, { title: '重命名工作表', fields: [{ name: 'name', label: '新的名称（最多 31 个字符）', type: 'text', value: current }], okLabel: '确定' });
		if (answer === null) return;
		await book.renameSheet(String(answer.name ?? '').trim());
	}

	private async removeSheet(book: WorkbookDocument): Promise<void> {
		const current = book.selection()?.sheet.name;
		if (!current) throw new Error('请先选中一张工作表');
		const answer = await askDialog(this.options.host, { title: `删除工作表「${current}」`, message: '这张工作表和它上面的内容会被删除；公式里指向它的引用会变成 #REF!。可以用撤销恢复。', okLabel: '删除', danger: true });
		if (answer === null) return;
		await book.deleteSheet();
	}

	private async showSheet(book: WorkbookDocument): Promise<void> {
		const hidden = (await book.catalog()).filter((one) => one.visibility !== 'visible');
		if (hidden.length === 0) throw new Error('没有隐藏的工作表');
		const chosen = await askChoice(this.options.host, { title: '显示工作表', message: '选择要重新显示的工作表。', choices: hidden.map((one) => ({ label: one.name })) });
		if (chosen === null) return;
		await book.showSheet(chosen);
	}

	private async showNames(book: WorkbookDocument): Promise<void> {
		const names = book.definedNames();
		const listed = names.length === 0 ? '工作簿里还没有命名区域。' : names.map((one) => `${one.name}${one.localSheet === null ? '' : `（只用于第 ${one.localSheet + 1} 张工作表）`} → ${one.refersTo}`).join('\n');
		const answer = await askDialog(this.options.host, {
			title: '命名区域',
			message: listed,
			fields: [
				{ name: 'action', label: '操作', type: 'select', value: 'add', options: [{ label: '新建或替换', value: 'add' }, { label: '删除', value: 'remove' }] },
				{ name: 'name', label: '名称', type: 'text', placeholder: '如 税率 或 总额' },
				{ name: 'refersTo', label: '指向（如 汇总!B2 或 0.13）', type: 'text', placeholder: '汇总!B2' },
			],
			okLabel: '确定',
		});
		if (answer === null) return;
		const name = String(answer.name ?? '').trim();
		if (answer.action === 'remove') await book.undefineName(name);
		else await book.defineName(name, String(answer.refersTo ?? '').trim());
	}

	/** Asks for a rule and gives the cells selected a colour for the values that meet it. */
	private async askCondition(book: WorkbookDocument): Promise<void> {
		this.unlocked(book);
		const selection = book.selection();
		if (!selection?.cells) throw new Error('请先选中单元格');
		const answer = await askDialog(this.options.host, {
			title: '条件格式',
			message: '数值满足条件的单元格会填上颜色。文件里已有的其他规则保持不变。',
			fields: [
				{ name: 'comparison', label: '条件', type: 'select', value: 'greaterThan', options: Object.entries(COMPARISONS).map(([value, one]) => ({ value, label: one.label })) },
				{ name: 'first', label: '数值', type: 'number', value: 20 },
				{ name: 'second', label: '上限（只在“介于”和“不介于”时用）', type: 'number', value: 30 },
				{ name: 'fill', label: '填充颜色', type: 'color', value: '#ffd54a' },
			],
			okLabel: '确定',
		});
		if (answer === null) return;
		const comparison = String(answer.comparison) as Comparison;
		const values = COMPARISONS[comparison]?.values === 2 ? [Number(answer.first), Number(answer.second)] : [Number(answer.first)];
		await book.addCondition({ comparison, values, fill: String(answer.fill) });
		this.say(`条件格式：${COMPARISONS[comparison]?.label ?? ''} ${values.join(' 到 ')}`);
	}

	/** Takes the conditional rules off the cells selected. */
	private async clearConditions(book: WorkbookDocument): Promise<void> {
		const selection = book.selection();
		if (!selection?.cells) throw new Error('请先选中单元格');
		const { first, last } = selection.cells;
		const within = (reference: string): boolean => {
			const [begin, end] = reference.split(':');
			const from = refToA1(begin ?? 'A1');
			const to = refToA1(end ?? begin ?? 'A1');
			return from.column - 1 >= first.column && to.column - 1 <= last.column && from.row - 1 >= first.row && to.row - 1 <= last.row;
		};
		if (!book.conditions().some((one) => one.sqref.split(/\s+/).some(within))) {
			this.say('选中的单元格没有条件格式');
			return;
		}
		const { removed } = await book.clearConditions();
		this.say(`去掉了 ${removed} 处条件格式`);
	}

	/** Asks by which columns, in which order, the rows of a rectangle are sorted, and sorts them. */
	private async askSort(book: WorkbookDocument): Promise<void> {
		this.unlocked(book);
		// What is shown of the file is read again first: rows may have been added since the document last read it.
		await book.refreshFile();
		const plan = book.sortPlan();
		if (!plan) throw new Error('请先选中数据区域里的一个单元格');
		const columns = columnChoices(plan.area, plan.titles);
		const order: DialogChoice[] = [
			{ value: 'ascending', label: '升序（小的在前）' },
			{ value: 'descending', label: '降序（大的在前）' },
		];
		const none = { value: '', label: '（不再按别的列）' };
		const answer = await askDialog(this.options.host, {
			title: '排序',
			message: '整行一起移动：内容、格式、公式、批注和超链接。同值的行保持原来的先后；空的单元格在两种次序下都排在最后。',
			fields: [
				{ name: 'area', label: '区域', type: 'text', value: areaName(plan.area), placeholder: '如 A1:E5' },
				{ name: 'header', label: '第一行是标题，不参与排序', type: 'checkbox', value: plan.header },
				{ name: 'key1', label: '主要关键字', type: 'select', value: '0', options: columns },
				{ name: 'order1', label: '次序', type: 'select', value: 'ascending', options: order },
				{ name: 'key2', label: '次要关键字（主要关键字相同时按它）', type: 'select', value: '', options: [none, ...columns] },
				{ name: 'order2', label: '次序', type: 'select', value: 'ascending', options: order },
				{ name: 'key3', label: '第三关键字', type: 'select', value: '', options: [none, ...columns] },
				{ name: 'order3', label: '次序', type: 'select', value: 'ascending', options: order },
			],
			okLabel: '排序',
		});
		if (answer === null) return;
		const area = areaFrom(String(answer.area));
		const header = answer.header === true;
		if (header && area.first.row === area.last.row) throw new Error('区域只有一行，不能把它当作标题：请扩大区域，或去掉“第一行是标题”');
		// A key is chosen by its column's place in the rectangle, so that it is right whatever rectangle is typed.
		const width = area.last.column - area.first.column + 1;
		const keys = ([1, 2, 3] as const).flatMap((one) => {
			const place = Number(answer[`key${one}`]);
			if (answer[`key${one}`] === '' || !Number.isInteger(place) || place < 0 || place >= width) return [];
			return [{ column: area.first.column + place, order: answer[`order${one}`] === 'descending' ? ('descending' as const) : ('ascending' as const) }];
		});
		if (keys.length === 0) throw new Error('请选择按哪一列排序');
		await book.sort(area, keys, header);
		const titles = book.titlesOf(area);
		this.say(`按 ${keys.map((one) => `${letters(one.column)} 列${titles[one.column - area.first.column] ? `（${titles[one.column - area.first.column]}）` : ''}${one.order === 'descending' ? '降序' : '升序'}`).join('，')}排序了 ${area.last.row - area.first.row + 1 - (header ? 1 : 0)} 行`);
	}

	/**
	 * Asks what the rows of a rectangle are filtered by — values chosen from a column, a text a column holds, a range of numbers, being empty
	 * or not — and hides the rows that do not meet it. What the other columns are filtered by goes on, unless the dialog clears it.
	 */
	private async askFilter(book: WorkbookDocument): Promise<void> {
		this.unlocked(book);
		await book.refreshFile();
		const kept = book.filterState();
		const range = book.filterRange();
		if (!range) throw new Error('请先选中数据区域里的一个单元格');
		const columns = columnChoices(range, book.titlesOf(range));
		const conditions: DialogChoice[] = [
			{ value: 'choose', label: '从这一列的值里选要显示的' },
			{ value: 'contains', label: '包含文本' },
			{ value: 'notContains', label: '不包含文本' },
			{ value: 'equal', label: '等于' },
			{ value: 'notEqual', label: '不等于' },
			{ value: 'beginsWith', label: '开头是' },
			{ value: 'endsWith', label: '结尾是' },
			{ value: 'between', label: '数字在范围内' },
			{ value: 'blanks', label: '为空' },
			{ value: 'notBlank', label: '不为空' },
			{ value: 'clear', label: '清除这一列的条件' },
		];
		const answer = await askDialog(this.options.host, {
			title: '筛选',
			message: [
				kept?.unreadable ? '这张工作表的筛选里有这里读不懂的条件（如“前 10 项”）：确定后，它们会换成这里设的条件。' : '',
				'不满足条件的行被隐藏，内容还在，公式照常计算它们。手工隐藏的行不受影响。',
			]
				.filter(Boolean)
				.join('\n'),
			fields: [
				{ name: 'area', label: '区域（第一行是标题，不参与筛选）', type: 'text', value: areaName(range), placeholder: '如 A1:E5' },
				{ name: 'column', label: '按哪一列', type: 'select', value: '0', options: columns },
				{ name: 'condition', label: '条件', type: 'select', value: 'choose', options: conditions },
				{ name: 'text', label: '文本（包含、等于、开头是等条件用）', type: 'text' },
				{ name: 'low', label: '最小值，含（数字范围用）', type: 'number' },
				{ name: 'high', label: '最大值，含（数字范围用）', type: 'number' },
				{ name: 'keep', label: '保留其他列已设的条件', type: 'checkbox', value: true },
			],
			okLabel: '确定',
		});
		if (answer === null) return;
		const area = areaFrom(String(answer.area));
		const place = Number(answer.column);
		if (!Number.isInteger(place) || place < 0 || place > area.last.column - area.first.column) throw new Error('请选择按哪一列筛选');
		const column = area.first.column + place;
		const before = kept && !kept.unreadable ? kept.columns.find((one) => one.column === column) : undefined;
		const others: FilterColumn[] = kept && !kept.unreadable && answer.keep === true ? kept.columns.filter((one) => one.column !== column) : [];
		const kind = String(answer.condition) as ConditionKind;
		let condition: Condition | null = null;
		if (kind === 'choose') {
			const values = book.filterValues(column, area);
			if (values.length === 0) throw new Error('这一列在区域里没有值可以选');
			const shown = values.slice(0, 200);
			const chosen = before?.condition.kind === 'values' ? before.condition : null;
			const picked = await askDialog(this.options.host, {
				title: '选择要显示的值',
				message: `“${letters(column)}”这一列有 ${values.length} 个不同的值${values.length > shown.length ? '，这里列出前 200 个；其余的请用文本条件' : ''}。`,
				fields: [
					...shown.map((one, at) => ({ name: `v${at}`, label: `${one.text}（${one.count} 行）`, type: 'checkbox' as const, value: chosen?.values.includes(one.text) ?? false })),
					{ name: 'blanks', label: '同时显示空单元格', type: 'checkbox', value: chosen?.blanks ?? false },
				],
				okLabel: '显示这些行',
			});
			if (picked === null) return;
			const wanted = shown.filter((_, at) => picked[`v${at}`] === true).map((one) => one.text);
			if (wanted.length === 0 && picked.blanks !== true) throw new Error('请至少选一个值');
			condition = { kind: 'values', values: wanted, blanks: picked.blanks === true };
		} else if (kind === 'between') {
			const low = String(answer.low ?? '').trim();
			const high = String(answer.high ?? '').trim();
			const tests: Test[] = [];
			if (low !== '') tests.push({ operator: 'greaterThanOrEqual', number: Number(low) });
			if (high !== '') tests.push({ operator: 'lessThanOrEqual', number: Number(high) });
			if (tests.length === 0) throw new Error('请填写数字范围');
			condition = { kind: 'all', tests };
		} else if (kind === 'blanks') condition = { kind: 'blanks' };
		else if (kind === 'notBlank') condition = { kind: 'notBlank' };
		else if (kind !== 'clear') {
			const text = String(answer.text ?? '').trim();
			if (text === '') throw new Error('请填写要比较的文本');
			condition = { kind: 'any', tests: [{ operator: kind, text }] };
		}
		const all = condition ? [...others, { column, condition }] : others;
		await book.filter(area, all);
		const hidden = book.filterState()?.hidden.length ?? 0;
		if (!condition) this.say(`去掉了 ${letters(column)} 列的筛选条件${all.length > 0 ? '；其他列的条件还在' : '，筛选已清除'}`);
		else this.say(`筛选 ${areaName(area)}：${letters(column)} 列${conditionSaid(condition)}，隐藏了 ${hidden} 行`);
	}

	/** Takes the filter of the sheet away and shows the rows it hid; rows hidden by hand stay hidden. */
	private async clearFilter(book: WorkbookDocument): Promise<void> {
		await book.refreshFile();
		const kept = book.filterState();
		if (!kept) throw new Error('这张工作表没有筛选');
		const rows = kept.hidden.length;
		await book.filter(kept.area, []);
		this.say(rows > 0 ? `清除了筛选，${rows} 行重新显示` : '清除了筛选的条件；筛选原先隐藏的行还是隐藏的，可以在行头上取消隐藏');
	}

	/** Asks what a rectangle's cells may hold — a list, a whole number, a decimal or a date within a range — and gives them the rule. */
	private async askValidation(book: WorkbookDocument): Promise<void> {
		this.unlocked(book);
		const current = book.selection();
		if (!current?.cells) throw new Error('请先选中单元格');
		const existing = book.validationAt(current.active ?? current.cells.first);
		const rule = existing?.rule;
		const kind = rule ? (rule.kind === 'list' ? 'list' : rule.kind === 'date' ? 'date' : rule.whole ? 'whole' : 'decimal') : 'list';
		const limit = rule && rule.kind !== 'list' ? rule.limit : null;
		const answer = await askDialog(this.options.host, {
			title: '数据验证',
			message: '规则写进文件，Excel 打开时也照它检查。在网格里输入、粘贴或剪切时，不符合的内容不会写入，状态行说明哪一格、为什么。',
			fields: [
				{ name: 'area', label: '区域', type: 'text', value: addressOf(current.cells), placeholder: '如 B2:B20' },
				{
					name: 'kind',
					label: '允许填什么',
					type: 'select',
					value: kind,
					options: [
						{ value: 'list', label: '下拉列表里的值' },
						{ value: 'whole', label: '整数' },
						{ value: 'decimal', label: '小数' },
						{ value: 'date', label: '日期' },
						{ value: 'any', label: '任何值（去掉规则）' },
					],
				},
				{ name: 'source', label: '列表来源：用逗号分开的值，或一个区域', type: 'text', value: rule?.kind === 'list' ? rule.formula : '', placeholder: '笔,纸 或 汇总!$A$2:$A$4' },
				{ name: 'operator', label: '范围', type: 'select', value: limit?.operator ?? 'between', options: Object.entries(OPERATOR_LABELS).map(([value, label]) => ({ value, label })) },
				{ name: 'low', label: '界限：数字、日期（如 2026-01-05）或单元格（如 B2）', type: 'text', value: limit?.low ?? '' },
				{ name: 'high', label: '另一界限（“介于”和“不介于”用）', type: 'text', value: limit?.high ?? '' },
				{ name: 'allowBlank', label: '允许留空', type: 'checkbox', value: existing?.allowBlank ?? true },
			],
			okLabel: '确定',
		});
		if (answer === null) return;
		const area = areaFrom(String(answer.area));
		// The document counts cells as the engine does, from 0.
		const rect: Rectangle = { first: { column: area.first.column - 1, row: area.first.row - 1 }, last: { column: area.last.column - 1, row: area.last.row - 1 } };
		const operator = String(answer.operator) as Operator;
		const low = String(answer.low ?? '').trim();
		const high = String(answer.high ?? '').trim();
		const allowBlank = answer.allowBlank === true;
		let given: InputRule | null = null;
		if (answer.kind === 'list') {
			const source = String(answer.source ?? '').trim().replace(/^=/, '');
			if (source === '') throw new Error('请填写列表来源');
			// Values written one after another are kept as the file keeps them, in quotes; what already is a list in quotes, a range, a name or a formula is kept as it is.
			const kept = /^".*"$/s.test(source) || /[!:(]/.test(source);
			given = { kind: 'list', formula: kept ? source : `"${source.replace(/"/g, '""')}"` };
		} else if (answer.kind === 'whole' || answer.kind === 'decimal' || answer.kind === 'date') {
			if (low === '') throw new Error('请填写界限');
			const two = operator === 'between' || operator === 'notBetween';
			if (two && high === '') throw new Error('“介于”和“不介于”需要两个界限');
			const limit = { operator, low, high: two ? high : null };
			given = answer.kind === 'date' ? { kind: 'date', limit } : { kind: 'number', whole: answer.kind === 'whole', limit };
		}
		await book.setValidation(rect, given, allowBlank);
		const said = given ? (book.ruleSaid(given) ?? '') : '';
		this.say(given ? `${areaName(area)} ${said}${said === EMPTY_LIST ? '；列表来源里现在没有值，请检查它' : ''}` : `去掉了 ${areaName(area)} 的数据验证`);
	}

	/** Takes the rules off the cells selected. */
	private async clearValidation(book: WorkbookDocument): Promise<void> {
		const current = book.selection();
		if (!current?.cells) throw new Error('请先选中单元格');
		if (book.validationsIn(current.cells).length === 0) {
			this.say('选中的单元格没有数据验证');
			return;
		}
		await book.setValidation(null, null, false);
		this.say(`去掉了 ${addressOf(current.cells)} 的数据验证`);
	}

	/** Lets the user choose one of the values the active cell's list allows, and writes it into the cell. */
	private async pickFromList(book: WorkbookDocument): Promise<void> {
		const current = book.selection();
		if (!current?.cells) throw new Error('请先选中单元格');
		await book.refreshFile();
		const at = current.active ?? current.cells.first;
		const allowed = book.listFor(at);
		if (allowed.length === 0) throw new Error('当前单元格不在下拉列表的规则里；可以先在“数据验证…”里给它设一个列表');
		const chosen = await askChoice(this.options.host, { title: '从列表选择', message: `填入 ${a1Of(at.column + 1, at.row + 1)}：`, choices: allowed.map((label) => ({ label })) });
		if (chosen === null) return;
		await book.writeCell(at, chosen);
		this.say(`在 ${a1Of(at.column + 1, at.row + 1)} 填入了 ${chosen}`);
	}

	/** The fields a chart is given by: its kind, its title, where its legend stands, and the colours of its series. */
	private chartFields(kind: ChartKind, title: string, legend: LegendPlace | null, palette: string): DialogField[] {
		return [
			{ name: 'kind', label: '图表类型', type: 'select', value: kind, options: CHART_KINDS },
			{ name: 'title', label: '图表标题（留空没有标题）', type: 'text', value: title },
			{ name: 'legend', label: '图例', type: 'select', value: legendValue(legend), options: LEGENDS },
			{ name: 'palette', label: '配色（每个系列一种颜色）', type: 'select', value: palette, options: PALETTES.map((one) => ({ value: one.id, label: one.label })) },
		];
	}

	/** Asks what to make of the numbers selected — a column, a line or a pie — and puts the chart on the sheet. */
	private async askChart(book: WorkbookDocument): Promise<void> {
		this.unlocked(book);
		await book.refreshFile();
		const source = book.chartSource();
		if (!source) throw new Error('请先选中要画成图表的数字，或数据区域里的一个单元格');
		// Where the grid is too narrow for a chart to the right of the data, it goes under the data, in sight.
		const narrow = this.options.host.clientWidth < NARROW_GRID;
		const under = areaName(underData(source.area));
		const answer = await askDialog(this.options.host, {
			title: '插入图表',
			message: `数据区域 ${areaName(source.area)}：每一列数字是一个系列${source.headerRow ? '，第一行是系列名' : ''}，第一列是分类。${narrow ? `这里网格窄，图表放在数据的下面（${under} 起）。` : '图表放在数据的右边。'}`,
			fields: [
				...this.chartFields('bar', '', 'r', 'default'),
				{ name: 'area', label: '数据区域（留空就是上面这个；饼图只取第一个系列）', type: 'text', placeholder: areaName(source.area) },
				{ name: 'headerRow', label: '第一行是系列名', type: 'checkbox', value: source.headerRow },
				{ name: 'categoryColumn', label: '第一列是分类', type: 'checkbox', value: true },
				{ name: 'at', label: `放在哪个单元格（留空放在数据${narrow ? '下面' : '右边'}；要在冻结行的下面）。左上角不要选 A 列或第 1 行：编辑器会把从那里开始的图表画成一条窄边`, type: 'text', placeholder: narrow ? `如 ${under}` : '如 G2' },
			],
			okLabel: '插入',
		});
		if (answer === null) return;
		const typed = String(answer.area ?? '').trim();
		const from: ChartSource = {
			area: typed ? areaFrom(typed) : source.area,
			headerRow: answer.headerRow === true,
			categoryColumn: answer.categoryColumn === true,
		};
		const named = String(answer.at ?? '').trim();
		const made = await book.insertChart(String(answer.kind) as ChartKind, String(answer.title ?? '').trim(), legendOf(String(answer.legend)), String(answer.palette), from, named || (narrow ? areaName(underData(from.area)) : null));
		// The grid is brought to where the chart was put, which on a narrow screen is not where the data is.
		await book.goTo(anchorName({ from: made.anchor.from, to: null }));
		this.say(`插入了${made.model ? KIND_LABELS[made.model.kind] : '图表'}“${made.name}”（${anchorName(made.anchor)}），${made.model?.series.length ?? 0} 个系列${made.stale ? `；${made.stale}` : ''}`);
	}

	/** Asks what the chart selected is to show, and changes it. */
	private async askChartOf(book: WorkbookDocument): Promise<void> {
		this.unlocked(book);
		await book.refreshFile();
		const chart = book.chartSelected();
		if (!chart) throw new Error('请先在网格里点选一个图表');
		if (!chart.model) throw new Error(chart.stale ?? '这个图表无法修改');
		const model = chart.model;
		const answer = await askDialog(this.options.host, {
			title: '图表',
			message: [`${chart.name}，取自 ${model.series.map((one) => one.values).join('、')}`, chart.stale ?? ''].filter(Boolean).join('\n'),
			fields: [
				...this.chartFields(model.kind, model.title, model.legend, paletteOf(model)),
				{ name: 'categoryAxis', label: '分类轴的标题', type: 'text', value: model.categoryAxis },
				{ name: 'valueAxis', label: '数值轴的标题', type: 'text', value: model.valueAxis },
				{ name: 'area', label: '改成取自这个区域（留空保持不变）', type: 'text', placeholder: '如 A1:E5' },
				{ name: 'headerRow', label: '第一行是系列名', type: 'checkbox', value: true },
				{ name: 'categoryColumn', label: '第一列是分类', type: 'checkbox', value: true },
				{ name: 'at', label: '位置：左上角所在的单元格（也可以在网格里拖动）。不要选 A 列或第 1 行：编辑器会把从那里开始的图表画成一条窄边', type: 'text', value: anchorName({ from: chart.anchor.from, to: null }) },
			],
			okLabel: '确定',
		});
		if (answer === null) return;
		const typed = String(answer.area ?? '').trim();
		const source: ChartSource | null = typed ? { area: areaFrom(typed), headerRow: answer.headerRow === true, categoryColumn: answer.categoryColumn === true } : null;
		const changed = await book.changeChart(chart.id, {
			kind: String(answer.kind) as ChartKind,
			title: String(answer.title ?? '').trim(),
			legend: legendOf(String(answer.legend)),
			palette: String(answer.palette),
			categoryAxis: String(answer.categoryAxis ?? '').trim(),
			valueAxis: String(answer.valueAxis ?? '').trim(),
			source,
			at: String(answer.at ?? '').trim() || null,
		});
		this.say(`改了图表“${changed.name}”：${changed.model ? KIND_LABELS[changed.model.kind] : ''}，${changed.model?.series.length ?? 0} 个系列${changed.stale ? `；${changed.stale}` : ''}`);
	}

	/** Takes the chart selected off the sheet, once the user says so. */
	private async removeChartOf(book: WorkbookDocument): Promise<void> {
		this.unlocked(book);
		const chart = book.chartSelected();
		if (!chart) throw new Error('请先在网格里点选一个图表');
		const answer = await askDialog(this.options.host, { title: `删除图表“${chart.name}”`, message: '图表会从工作表上去掉；单元格里的数据不变。可以用撤销恢复。', okLabel: '删除', danger: true });
		if (answer === null) return;
		await book.deleteChart(chart.id);
		this.say(`删除了图表“${chart.name}”`);
	}

	/** Reads the cells the charts' series refer to again. */
	private async refreshCharts(book: WorkbookDocument): Promise<void> {
		const result = await book.refreshCharts();
		const stale = result.filter((one) => one.stale !== null);
		this.say(`刷新了 ${result.length} 个图表的数据${stale.length > 0 ? `；${stale.map((one) => `${one.name}：${one.stale}`).join('；')}` : ''}`, stale.length > 0 ? 'warning' : 'info');
	}

	/** A place as a dialog takes it — `汇总!A5` or `A5`, on the sheet selected — as the sheet and the cells it names; refused where it names none. */
	private placeOf(text: string, current: string, what: string): { sheet: string; first: Cell; last: Cell } {
		const named = text.match(/^(.*)!(.+)$/);
		const sheet = named ? named[1]!.replace(/^'(.*)'$/, '$1').replace(/''/g, "'") : current;
		const found = parseReference(`${quotedWhenNeeded(sheet)}!${(named?.[2] ?? text).replace(/\$/g, '')}`);
		if (!found) throw new Error(`${what}无效：请写成 表名!A1 或 表名!A1:E5`);
		return { sheet: found.sheet, first: found.from, last: found.to };
	}

	/** Asks what data a pivot table is made from and where it is put, and puts an empty one there; its fields are put in places from the panel, which opens then. */
	private async askPivot(book: WorkbookDocument): Promise<void> {
		// What is shown of the file is read again first: rows may have been added since the document last read it.
		await book.refreshFile();
		const found = book.pivotSource();
		if (!found) throw new Error('请先选中要作透视的数据：第一行是各列的名字，下面是数据；或者选中数据区域里的一个单元格');
		const current = book.selection()?.sheet.name ?? '';
		const used = book.usedArea();
		const free = { column: 1, row: used ? used.last.row + 2 : 1 };
		const offered = `${quotedWhenNeeded(current)}!${a1Of(free.column, free.row)}`;
		const answer = await askDialog(this.options.host, {
			title: '插入透视表',
			message: found.problem
				? `这个区域不能作透视表的数据：${found.problem}`
				: `数据区域 ${quotedWhenNeeded(found.sheet)}!${areaName(found.area)}：第一行是各列的名字，下面每行是一条记录。透视表插入时是空的，在字段面板里把字段拖到筛选、列、行或值里。`,
			fields: [
				{ name: 'area', label: '数据区域（第一行是各列的名字；可以带表名）', type: 'text', value: `${quotedWhenNeeded(found.sheet)}!${areaName(found.area)}` },
				{ name: 'at', label: `放在哪张表的哪个单元格（留空放在当前表数据下面的空处）`, type: 'text', placeholder: offered },
			],
			okLabel: '插入',
		});
		if (answer === null) return;
		const source = this.placeOf(String(answer.area ?? '').trim() || `${quotedWhenNeeded(found.sheet)}!${areaName(found.area)}`, current, '数据区域');
		const at = this.placeOf(String(answer.at ?? '').trim() || offered, current, '位置');
		const made = await book.insertPivot({
			sheet: at.sheet,
			name: '',
			at: at.first,
			source: { sheet: source.sheet, area: { first: source.first, last: source.last } },
			layout: { filters: [], columns: [], rows: [], values: [] },
		});
		this.pivotOpen = made.id;
		this.fold(true);
		const from = made.source ?? { sheet: source.sheet, area: { first: source.first, last: source.last } };
		this.say(`插入了透视表“${made.name}”（${made.sheet}!${a1Of(made.at.column, made.at.row)}），取自 ${from.sheet}!${areaName(from.area)}。在字段面板里把字段拖到行、列和值里`);
	}

	/** Shows the fields of the pivot table the user is in beside the grid, or hides them again. */
	private togglePivot(book: WorkbookDocument): void {
		if (this.pivotOpen !== null) this.pivotOpen = null;
		else {
			const pivot = book.pivotAtSelection();
			if (!pivot) throw new Error('请先在网格里点选透视表里的一个单元格');
			this.pivotOpen = pivot.id;
		}
		this.fold(true);
		this.refresh();
	}

	/** The pivot table whose fields the panel shows, as the file keeps it now, on whichever sheet it stands; null where it is gone. */
	private openPivot(book: WorkbookDocument): SheetPivot | null {
		return this.pivotOpen === null ? null : book.pivotOf(this.pivotOpen);
	}

	/**
	 * Says the sheet selected is protected before anything else is asked of the user. The operations refuse it in their turn; but a dialog that
	 * opens, and is then closed on a refusal, or a message about the selection when the sheet is the reason, is not the whole truth of it.
	 */
	private unlocked(book: WorkbookDocument): void {
		if (book.sheetProtected()) throw new Error('这张工作表受保护，不能改动它；请先撤销工作表保护');
	}

	/**
	 * Waits for a change made through a control to end before a pivot table is read and changed. The controls are held off meanwhile, but the
	 * chips of the panel are not: a field dragged while another is being put in place waits its turn, and goes on from what the first left —
	 * read before, it would be laid out from what the file held before the first change, and undo it.
	 */
	private async whenQuiet(book: WorkbookDocument): Promise<void> {
		const started = Date.now();
		while (book.busy && Date.now() - started < 15_000) await new Promise((resolve) => window.setTimeout(resolve, 16));
	}

	/** Puts a field of the pivot table shown in a place — after the fields there — or in none; the report is made anew and so are its cells. */
	private async moveField(book: WorkbookDocument, field: number, place: PivotPlace | null): Promise<void> {
		await this.whenQuiet(book);
		const pivot = this.openPivot(book);
		if (!pivot || !pivot.layout || !pivot.source) throw new Error(pivot?.stale ?? '请先点选一个透视表');
		const old = pivot.layout;
		const values = old.values.filter((one) => one.field !== field);
		const layout: PivotLayout = { filters: old.filters.filter((one) => one !== field), columns: old.columns.filter((one) => one !== field), rows: old.rows.filter((one) => one !== field), values };
		// A field of values is added up where it holds numbers, and counted where it does not.
		if (place === 'values') values.push({ field, aggregate: pivot.numeric[field] ? 'sum' : 'count' });
		else if (place === 'filters') layout.filters.push(field);
		else if (place === 'columns') layout.columns.push(field);
		else if (place === 'rows') layout.rows.push(field);
		const written = await book.writePivot(pivot.id, { sheet: pivot.sheet, name: pivot.name, at: pivot.at, source: pivot.source, layout });
		const name = pivot.fields[field] ?? '';
		this.say(place === null ? `把“${name}”移出了透视表“${written.pivot.name}”` : `把“${name}”放到${PLACE_LABELS[place]}里（${written.pivot.sheet}!${areaName(written.pivot.rect)}）${written.note ? `；${written.note}` : ''}`);
	}

	/** Asks what data the pivot table shown is made from and where it stands, and writes it anew: its fields stay where they are, found again by name. */
	private async askPivotOf(book: WorkbookDocument, id: string): Promise<void> {
		this.unlocked(book);
		await this.whenQuiet(book);
		const pivot = book.pivotOf(id);
		if (!pivot || !pivot.source || !pivot.layout) throw new Error(pivot?.stale ?? '找不到这个透视表：它可能已经被删除');
		// What is shown of the file is read again first.
		await book.refreshFile();
		const answer = await askDialog(this.options.host, {
			title: `透视表“${pivot.name}”`,
			message: '数据区域的第一行是各列的名字，下面每行是一条记录。字段留在原来的位置里；数据里没有了的字段会从透视表里去掉。',
			fields: [
				{ name: 'area', label: '数据区域（可以带表名）', type: 'text', value: `${quotedWhenNeeded(pivot.source.sheet)}!${areaName(pivot.source.area)}` },
				{ name: 'at', label: '放在哪张表的哪个单元格', type: 'text', value: `${quotedWhenNeeded(pivot.sheet)}!${a1Of(pivot.at.column, pivot.at.row)}` },
			],
			okLabel: '确定',
		});
		if (answer === null) return;
		const source = this.placeOf(String(answer.area ?? '').trim(), pivot.source.sheet, '数据区域');
		const at = this.placeOf(String(answer.at ?? '').trim(), pivot.sheet, '位置');
		const written = await book.writePivot(id, { sheet: at.sheet, name: pivot.name, at: at.first, source: { sheet: source.sheet, area: { first: source.first, last: source.last } }, layout: pivot.layout });
		this.say(`透视表“${written.pivot.name}”改为取自 ${source.sheet}!${areaName({ first: source.first, last: source.last })}，放在 ${at.sheet}!${a1Of(at.first.column, at.first.row)}（${areaName(written.pivot.rect)}）${written.note ? `；${written.note}` : ''}`);
	}

	/** Asks where a field is to go, as a tap can; a drag is the other way. */
	private async moveByMenu(book: WorkbookDocument, pivot: SheetPivot, field: number, from: PivotPlace | null): Promise<void> {
		const here = from === null ? null : PLACE_LABELS[from];
		// A field in a place can go to any other place or out of the table; one in none can only go into a place.
		const choices = MOVES.filter(([label]) => (from === null ? label !== '移出透视表' : label !== `移到${here}`)).map(([label]) => ({ label }));
		const chosen = await askChoice(this.options.host, {
			title: `把“${pivot.fields[field] ?? ''}”移到`,
			message: from === null ? '' : `现在在${here}里。`,
			choices,
		});
		if (chosen === null) return;
		await this.moveField(book, field, MOVES.find(([label]) => label === chosen)?.[1] ?? null);
	}

	/** Sets how a field of values is added up. */
	private async setAggregate(book: WorkbookDocument, pivot: SheetPivot, field: number, aggregate: PivotAggregate): Promise<void> {
		// Asked for from what was drawn; gone on with from what the file holds once quiet.
		await this.whenQuiet(book);
		const now = this.openPivot(book) ?? pivot;
		if (!now.layout || !now.source || !now.layout.values.some((one) => one.field === field && one.aggregate !== aggregate)) return;
		const layout: PivotLayout = { ...now.layout, values: now.layout.values.map((one) => (one.field === field ? { field, aggregate } : one)) };
		const written = (await book.writePivot(now.id, { sheet: now.sheet, name: now.name, at: now.at, source: now.source, layout })).pivot;
		this.say(`“${now.fields[field] ?? ''}”改为${AGGREGATE_LABELS[aggregate]}（透视表“${written.name}”）`);
	}

	/** Reads the data of the pivot tables of the sheet selected again — of one alone where it is named — and writes their reports anew. */
	private async refreshPivotsOf(book: WorkbookDocument, only: string | null = null): Promise<void> {
		this.unlocked(book);
		await this.whenQuiet(book);
		const result = await book.refreshPivots(only);
		const wrong = [...result.filter((one) => one.stale !== null).map((one) => `${one.name}：${one.stale}`), ...result.filter((one) => one.note !== null).map((one) => `${one.name}：${one.note}`)];
		this.say(`刷新了 ${result.length} 个透视表${wrong.length > 0 ? `；${wrong.join('；')}` : ''}`, result.some((one) => one.stale !== null) ? 'warning' : 'info');
	}

	/** Takes the pivot table the user is in off its sheet — or the one named — once the user says so. */
	private async removePivotOf(book: WorkbookDocument, id: string | null = null): Promise<void> {
		this.unlocked(book);
		await this.whenQuiet(book);
		const pivot = (id === null ? null : book.pivotOf(id)) ?? book.pivotAtSelection();
		if (!pivot) throw new Error('请先在网格里点选透视表里的一个单元格');
		const answer = await askDialog(this.options.host, { title: `删除透视表“${pivot.name}”`, message: '透视表和它显示的单元格会从工作表上去掉；数据不变。可以用撤销恢复。', okLabel: '删除', danger: true });
		if (answer === null) return;
		await book.removePivot(pivot.id);
		if (this.pivotOpen === pivot.id) this.pivotOpen = null;
		this.say(`删除了透视表“${pivot.name}”`);
	}

	/**
	 * Draws the panel of the pivot table's fields beside the grid: its four places and the fields in none of them, each to be dragged into a place or
	 * moved by the button beside it. The panel goes when no table is shown; while a field is being dragged it stays as it was drawn.
	 */
	private renderPivot(book: WorkbookDocument): void {
		const doc = this.el.ownerDocument;
		const editor = this.options.host.querySelector<HTMLElement>('.anyview-xlsx-editor');
		if (!editor) return;
		// The user went into another table: its fields are the ones shown.
		if (this.pivotOpen !== null && this.pivotDrag === null) {
			const here = book.pivotAtSelection();
			if (here) this.pivotOpen = here.id;
		}
		const pivot = this.openPivot(book);
		// While a change made through a control is at work, where the editor says the user is cannot be trusted: the workbook is being opened
		// again, and the selection passes through other sheets before it is put back. And while a field is held, the panel stays under the
		// pointer — taken away, it would end the drag without a word. The panel is neither taken away nor hidden then, but at the next refresh,
		// once all is still.
		const moving = book.busy || this.pivotDrag !== null;
		// The panel goes when its table is gone; while the user is on a sheet where it does not stand — the sheet of its data, to add rows to them —
		// it is only hidden, and is back when they return.
		if (!pivot || (!moving && pivot.sheet !== book.selection()?.sheet.name)) {
			if (!pivot) this.pivotOpen = null;
			editor.classList.remove('anyview-xlsx-pivoting');
			this.pivotPanel?.remove();
			this.pivotPanel = null;
			return;
		}
		this.pivotPanel ??= element(doc, 'aside', { cls: 'anyview-xlsx-pivot', attr: { role: 'complementary', 'aria-label': '透视表字段' } });
		const panel = this.pivotPanel;
		if (panel.parentNode !== editor) editor.appendChild(panel);
		editor.classList.add('anyview-xlsx-pivoting');
		const drawn = `${pivot.id}\u0000${JSON.stringify(pivot.layout)}\u0000${pivot.stale ?? ''}`;
		// Not drawn again while a field is being dragged, whatever changed meanwhile — the change made by the drag before it, most of all: the chip
		// under the pointer must stay the one the user took, and a chip taken out of the document ends the drag without a word. It is drawn when
		// the drag ends; and a drag not heard of again for a while is taken as ended, for its end is not always told of — let go outside the
		// window, it may be — and the panel must not stay as it was for good.
		if (this.pivotDrag !== null && Date.now() - this.pivotDragAt < DRAG_PATIENCE) return;
		this.pivotDrag = null;
		this.pivotDrawn = drawn;
		for (const one of Array.from(panel.childNodes)) panel.removeChild(one);
		const head = element(doc, 'div', { cls: 'anyview-xlsx-pivot-head', parent: panel });
		const title = element(doc, 'p', { parent: head });
		element(doc, 'strong', { text: `透视表“${pivot.name}”`, parent: title });
		element(doc, 'span', { cls: 'anyview-xlsx-pivot-from', text: `${pivot.source ? `取自 ${pivot.source.sheet}!${areaName(pivot.source.area)}` : ''}${pivot.stale ? `。${pivot.stale}` : ''}`, parent: title });
		element(doc, 'button', { cls: 'anyview-word-button', text: '关闭', attr: { type: 'button', title: '收起字段面板' }, parent: head }).addEventListener('click', () => {
			this.pivotOpen = null;
			this.refresh();
		});
		if (pivot.layout) {
			const layout = pivot.layout;
			const zone = (place: PivotPlace, label: string): HTMLElement => {
				const box = element(doc, 'div', { cls: 'anyview-xlsx-pivot-zone', attr: { 'data-place': place, 'aria-label': `${label}里的字段` }, parent: panel });
				element(doc, 'h4', { text: label, parent: box });
				this.dropZone(box, place);
				return box;
			};
			const filters = zone('filters', '筛选');
			const columns = zone('columns', '列');
			const rows = zone('rows', '行');
			const values = zone('values', '值');
			for (const field of layout.filters) this.chipOf(pivot, field, 'filters', filters);
			for (const field of layout.columns) this.chipOf(pivot, field, 'columns', columns);
			for (const field of layout.rows) this.chipOf(pivot, field, 'rows', rows);
			for (const one of layout.values) this.chipOf(pivot, one.field, 'values', values);
			// The fields in no place yet, to be dragged into one.
			const placed = new Set([...layout.filters, ...layout.columns, ...layout.rows, ...layout.values.map((one) => one.field)]);
			const pool = element(doc, 'div', { cls: 'anyview-xlsx-pivot-zone anyview-xlsx-pivot-pool', attr: { 'data-place': 'none', 'aria-label': '还没放进透视表的字段' }, parent: panel });
			element(doc, 'h4', { text: '字段（拖到上面的位置里）', parent: pool });
			this.dropZone(pool, null);
			pivot.fields.forEach((_name, field) => {
				if (!placed.has(field)) this.chipOf(pivot, field, null, pool);
			});
			if (placed.size === pivot.fields.length) element(doc, 'span', { cls: 'anyview-xlsx-pivot-none', text: '字段都在透视表里了；把一个拖回来就移出它', parent: pool });
		} else element(doc, 'p', { cls: 'anyview-xlsx-pivot-empty', text: pivot.stale ?? '', parent: panel });
		const actions = element(doc, 'div', { cls: 'anyview-xlsx-pivot-actions', parent: panel });
		const act = (label: string, tip: string, run: (one: WorkbookDocument) => Promise<void>): void => {
			element(doc, 'button', { cls: 'anyview-word-button', text: label, attr: { type: 'button', title: tip }, parent: actions }).addEventListener('click', () => void this.safe(run));
		};
		act('改数据区域…', '换一块数据，或把区域扩大到新加的行；字段留在原来的位置里', (one) => this.askPivotOf(one, pivot.id));
		act('刷新透视表', '重新读取数据，按现在的单元格重做这个透视表', (one) => this.refreshPivotsOf(one, pivot.id));
		act('删除透视表', '去掉这个透视表和它显示的单元格；数据不变', (one) => this.removePivotOf(one, pivot.id));
	}

	/** A field as the panel shows it: its name, dragged into a place or moved by the button beside it; with how it is added up where it is a field of values. */
	private chipOf(pivot: SheetPivot, field: number, place: PivotPlace | null, box: HTMLElement): void {
		const doc = this.el.ownerDocument;
		const name = pivot.fields[field] ?? '';
		const chip = element(doc, 'span', { cls: 'anyview-xlsx-pivot-chip', attr: { draggable: 'true', 'data-field': String(field) }, parent: box });
		const value = place === 'values' ? pivot.layout?.values.find((one) => one.field === field) : null;
		if (value) {
			// How it is added up, chosen beside its name; the pointer on it does not start a drag.
			const select = element(doc, 'select', { cls: 'anyview-word-select', attr: { 'aria-label': `“${name}”怎么汇总` }, parent: chip });
			for (const [way, label] of Object.entries(AGGREGATE_LABELS)) element(doc, 'option', { text: label, attr: { value: way, ...(way === value.aggregate ? { selected: 'selected' } : {}) }, parent: select });
			select.addEventListener('pointerdown', (event) => event.stopPropagation());
			select.addEventListener('dragstart', (event) => event.preventDefault());
			select.addEventListener('change', () => void this.safe((one) => this.setAggregate(one, pivot, field, select.value as PivotAggregate)));
		}
		element(doc, 'span', { cls: 'anyview-xlsx-pivot-name', text: name, parent: chip });
		element(doc, 'button', { cls: 'anyview-word-button anyview-xlsx-pivot-move', text: '移至…', attr: { type: 'button', title: `把“${name}”移到别的位置：拖动的另一种做法`, 'aria-label': `把“${name}”移到别的位置` }, parent: chip }).addEventListener('click', (event) => {
			event.stopPropagation();
			void this.safe((one) => this.moveByMenu(one, pivot, field, place));
		});
		chip.addEventListener('dragstart', (event) => {
			this.pivotDrag = field;
			this.pivotDragAt = Date.now();
			chip.setAttribute('data-dragging', 'true');
			event.dataTransfer?.setData('text/plain', String(field));
			if (event.dataTransfer) event.dataTransfer.effectAllowed = 'move';
		});
		chip.addEventListener('dragend', () => {
			this.pivotDrag = null;
			chip.removeAttribute('data-dragging');
			this.options.host.querySelectorAll('.anyview-xlsx-pivot-zone[data-over]').forEach((one) => one.removeAttribute('data-over'));
			// What changed while the field was held is drawn now.
			this.refresh();
		});
	}

	/** Lets a field be dropped into a box: a place of the report, or out of it where the place is null. */
	private dropZone(box: HTMLElement, place: PivotPlace | null): void {
		box.addEventListener('dragover', (event) => {
			if (this.pivotDrag === null) return;
			event.preventDefault();
			if (event.dataTransfer) event.dataTransfer.dropEffect = 'move';
			box.setAttribute('data-over', 'true');
		});
		box.addEventListener('dragleave', (event) => {
			if (!box.contains(event.target as Node | null)) box.removeAttribute('data-over');
		});
		box.addEventListener('drop', (event) => {
			event.preventDefault();
			box.removeAttribute('data-over');
			// The field is the one this drag holds. Where that is no longer remembered — the drag was taken as ended before it let go — it is the
			// one the drag itself carried from its chip, which is the field's number and nothing else.
			const carried = event.dataTransfer?.getData('text/plain') ?? '';
			const field = this.pivotDrag ?? (carried !== '' && carried.length < 9 && /^\d+$/.test(carried) ? Number(carried) : null);
			this.pivotDrag = null;
			if (field === null) return;
			void this.safe((one) => this.moveField(one, field, place));
		});
	}

	/** What the document is doing, or nothing; the editor is closed to input while it does. */
	report(message: string, tone: 'info' | 'warning' | 'error' = 'info'): void {
		// An error is kept as what a control said of its work, until the user is on other cells: the hints shown at each refresh do not replace it.
		if (tone === 'error') this.said = message;
		else if (message !== '') this.said = '';
		setText(this.statusEl, message);
		this.statusEl.setAttribute('data-tone', tone);
		this.waitEl.classList.toggle('anyview-hidden', !this.options.book.busy);
	}

	/** Says what became of an operation, in the status line; it stays until the user is on other cells. */
	say(message: string, tone: 'info' | 'warning' = 'info'): void {
		this.report(message, tone);
		this.said = message;
	}

	/** Runs a control; what goes wrong is said, not thrown. */
	async safe(action: (book: WorkbookDocument) => void | Promise<void>): Promise<void> {
		const book = this.options.book;
		// What was refused of the user's typing is not said any more once they do something else.
		book.forgetRefusal();
		try {
			await action(book);
			if (!book.busy && !this.said) {
				// Of what a change left wrong or stale — a circle, a formula that cannot run — the user is told, unless the control said its own.
				const problems = book.calculationSummary();
				if (problems) this.report(problems, 'warning');
				else this.report('');
			}
			this.refresh();
		} catch (error) {
			const code = isAppError(error) ? error.code : '';
			if (code === 'cancelled') {
				this.report('');
				return;
			}
			this.report(isAppError(error) || error instanceof Error ? error.message : String(error), 'error');
		}
	}

	refresh(): void {
		const book = this.options.book;
		if (!book.ready) return;
		const doc = this.el.ownerDocument;
		try {
			// The sheets are those the document read last: asking the engine now would end any typing under way.
			this.sheets = book.knownSheets();
			const names = this.sheets.map((one) => `${one.name}${one.visibility !== 'visible' ? '（隐藏）' : ''}`).join('\n');
			if (names !== this.listed) {
				this.listed = names;
				while (this.sheetEl.firstChild) this.sheetEl.removeChild(this.sheetEl.firstChild);
				for (const one of this.sheets) element(doc, 'option', { text: `${one.name}${one.visibility !== 'visible' ? '（隐藏）' : ''}`, attr: { value: one.name }, parent: this.sheetEl });
			}
			const current = book.selection();
			if (current && this.sheetEl.value !== current.sheet.name) this.sheetEl.value = current.sheet.name;
			const selection = current;
			// What was said of an operation is about the cells it was done to — or the chart selected; once the user is on other cells, it is not said any more.
			const where = selection ? `${selection.sheet.name}\u0000${addressOf(selection.cells)}\u0000${selection.chart ?? ''}` : '';
			if (where !== this.where) {
				this.where = where;
				this.said = '';
			}
			if (selection?.cells && this.addressEl && doc.activeElement !== this.addressEl) this.addressEl.value = addressOf(selection.cells);
			const frozen = book.freezeState();
			const labelOf = (title: string, label: string): void => {
				const found = this.buttons.find((one) => one.item.title === title);
				if (found && found.button.textContent !== label) setText(found.button, label);
			};
			labelOf('让第一行在滚动时留在上面；再按一次取消', frozen.rows > 0 ? '取消冻结首行' : '冻结首行');
			labelOf('让第一列在滚动时留在左边；再按一次取消', frozen.columns > 0 ? '取消冻结首列' : '冻结首列');
			const busy = book.busy;
			this.enable(busy);
			// The fields of the pivot table the user is in, where the panel is open.
			this.renderPivot(book);
			// The moment a change begins is not the moment to say it is at work: one that is over before the next refresh says nothing of it.
			if (!busy || this.wasBusy) this.hint();
			this.wasBusy = busy;
		} catch {
			// Between a workbook going and the next one showing there is nothing to read yet.
		}
	}

	/** Says, while nothing else is said, why the cell the user is on may not be written — while a change made through the controls is at work, most of all — why its last input was refused, what the chart selected shows, what the pivot table the user is in shows, what the cell's rule lets be written, or why its result may be wrong or stale. */
	private hint(): void {
		const book = this.options.book;
		if (book.readOnly) return;
		const refused = book.lastRefusal();
		// What a control said of its work gives way to why the user's own input was refused: the editor says nothing of why it did not take it.
		if (this.said && !refused) return;
		const blocked = book.blockedReason();
		const stale = book.calculationNote();
		// A chart selected is told of — what it shows, and why its data cannot be read again where it cannot; a chart that can is not a warning.
		const selected = book.chartSelected();
		const chart = selected ? book.chartNote() : null;
		// So is the pivot table the user is in, and that its data changed where it did.
		const pivot = book.pivotAtSelection();
		const report = pivot ? book.pivotHint() : null;
		const text = refused ?? blocked ?? stale ?? chart ?? report ?? book.validationHint() ?? '';
		const tone = refused ? 'error' : blocked || text === '' ? 'info' : stale || selected?.stale || pivot?.stale ? 'warning' : 'info';
		if ((this.statusEl.textContent ?? '') === text && (this.statusEl.getAttribute('data-tone') ?? '') === tone) return;
		setText(this.statusEl, text);
		this.statusEl.setAttribute('data-tone', tone);
	}

	/** Sets whether each control can be used now, and holds the editor off while a change made through one is at work. */
	private enable(busy: boolean): void {
		const book = this.options.book;
		const shown = this.sheets.filter((one) => one.visibility === 'visible').length;
		for (const { button, item } of this.buttons) {
			const last = (item.label === '删除' || item.label === '隐藏') && shown <= 1;
			const enabled = !busy && !last && (item.enabled ? item.enabled(book) : true);
			if (button.disabled !== !enabled) button.disabled = !enabled;
		}
		// What the editor holds is going: input is held off it.
		this.waitEl.classList.toggle('anyview-hidden', !busy);
	}

	dispose(): void {
		window.clearInterval(this.timer);
		this.unwatch?.();
		this.unfold?.();
		this.el.remove();
		this.waitEl.remove();
		this.pivotPanel?.remove();
		this.options.host.querySelector('.anyview-xlsx-editor')?.classList.remove('anyview-xlsx-pivoting');
		this.options.host.classList.remove('anyview-xlsx-host');
	}
}
