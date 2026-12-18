import type { Candidate, EditSession, EditorMenuItem } from '../../core/contracts';
import { AppError } from '../../core/contracts';
import { element, documentOf, clear } from '../../core/dom';
import { encodeText, type DecodedText, type Encoding } from '../../core/text';
import { sha256Hex } from '../../core/bytes';
import { compareValues, CsvModel, type CsvBaseline } from './model';
import { dominantEnding, parseClipboardGrid, parseDocument } from './parser';
import { decodeOrThrow } from '../shared/decode';

const HISTORY_LIMIT = 120;
const HISTORY_BYTE_LIMIT = 8 * 1024 * 1024;
const MAX_FULL_RENDER_ROWS = 5000;
const RENDER_PAGE = 1000;

type Cell = { record: number; column: number };

type PendingPaste = { text: string; record: number; column: number; rows: number; columns: number };

/**
 * CSV grid and source editor sharing one model. Display-only operations (sort
 * preview, filter, widths) never touch the file; only explicit cell edits and
 * structural commands create a new revision.
 */
export class CsvEditor implements EditSession {
	private readonly host: HTMLElement;
	private readonly doc: Document;
	private readonly signal: AbortSignal;
	private readonly decoded: DecodedText;
	private readonly changed: () => void;
	private readonly readOnly: boolean;
	private model: CsvModel;
	private sourceMode = false;
	private revisionValue = 0;
	private readonly gridHost: HTMLElement;
	private readonly sourceHost: HTMLElement;
	private readonly sourceArea: HTMLTextAreaElement;
	private readonly issueEl: HTMLElement;
	private statusListener: (() => void) | null = null;
	private contextMenu: HTMLElement | null = null;

	private readonly formula: HTMLInputElement;
	private readonly history: string[] = [];
	private readonly redoStack: string[] = [];
	private historyBytes = 0;
	private selection: Cell = { record: 0, column: 0 };
	private anchor: Cell | null = null;
	private editing: Cell | null = null;
	private filters: string[] = [];
	private filterEnabled = false;
	private headerEnabled = true;
	private pendingSort: { column: number; ascending: boolean } | null = null;
	private renderOffset = 0;
	private composing = false;
	private compositionResolve: (() => void) | null = null;
	private lastSnapshotAt = 0;
	private pendingPaste: PendingPaste | null = null;
	private saveRequested: (() => void) | null = null;
	private disposed = false;
	private scrollTop = 0;
	private readonly onKeyDown: (event: KeyboardEvent) => void;
	private readonly onPaste: (event: ClipboardEvent) => void;
	private readonly onCopy: (event: ClipboardEvent) => void;
	private sourceEnding = '\n';
	private sourceDirty = false;
	/** The file as it was last saved, which what the editor exports is compared with. */
	private baseline: CsvBaseline;

	constructor(options: {
		host: HTMLElement;
		decoded: DecodedText;
		model: CsvModel;
		changed: () => void;
		signal: AbortSignal;
		readOnly?: boolean;
	}) {
		this.host = options.host;
		this.doc = documentOf(this.host);
		this.signal = options.signal;
		this.decoded = options.decoded;
		this.changed = options.changed;
		this.readOnly = options.readOnly ?? false;
		this.model = options.model;
		this.baseline = parseDocument(options.decoded.text, options.model.separator);
		this.sourceEnding = dominantEnding(options.model.records);
		this.filters = Array.from({ length: Math.max(1, this.model.columnCount) }, () => '');

		this.host.classList.add('anyview-csv');
		// The grid is the whole tab: structural commands live in the right-click menu and the tab's ⋯ menu,
		// position and size in the host's status bar. Only what needs a decision shows a banner.
		this.issueEl = element(this.doc, 'div', { cls: 'anyview-banner anyview-csv-issues anyview-hidden', parent: this.host });

		const tableWrap = element(this.doc, 'div', { cls: 'anyview-csv-scroll', parent: this.host });
		// The formula line floats over the grid while a cell is open, as a spreadsheet's own does. It sits
		// beside the scroll area, not inside it, so it never scrolls away with the rows.
		this.formula = element(this.doc, 'input', {
			cls: 'anyview-csv-formula anyview-hidden',
			attr: { type: 'text', placeholder: '当前单元格' },
			parent: this.host,
		});
		this.gridHost = element(this.doc, 'div', { cls: 'anyview-csv-grid', parent: tableWrap });
		this.sourceHost = element(this.doc, 'div', {
			cls: 'anyview-csv-source anyview-hidden', parent: this.host,
		});
		this.sourceArea = element(this.doc, 'textarea', {
			cls: 'anyview-text-area anyview-csv-source-area',
			attr: { spellcheck: 'false', autocapitalize: 'off' },
			parent: this.sourceHost,
		});
		this.sourceArea.setAttribute('autocorrect', 'off');


		const on = (target: EventTarget, type: string, fn: EventListener) => {
			target.addEventListener(type, fn, { signal: options.signal });
		};
		on(this.gridHost, 'contextmenu', (event) => this.showGridMenu(event as MouseEvent));
		on(this.formula, 'keydown', (event) => {
			if ((event as KeyboardEvent).key === 'Enter') {
				event.preventDefault();
				this.commitFormula();
			}
		});
		on(this.formula, 'blur', () => this.commitFormula());
		on(this.sourceArea, 'input', () => {
			if (!this.composing) this.sourceChanged();
		});
		on(this.sourceArea, 'compositionstart', () => {
			this.composing = true;
		});
		on(this.sourceArea, 'compositionend', () => {
			this.composing = false;
			this.compositionResolve?.();
			this.compositionResolve = null;
			this.sourceChanged();
		});
		this.onKeyDown = (event) => this.gridKeyDown(event);
		this.onPaste = (event) => this.gridPaste(event);
		this.onCopy = (event) => this.gridCopy(event);
		on(this.gridHost, 'keydown', (event) => this.onKeyDown(event as KeyboardEvent));
		on(this.gridHost, 'paste', (event) => this.onPaste(event as ClipboardEvent));
		on(this.gridHost, 'copy', (event) => this.onCopy(event as ClipboardEvent));
		on(this.sourceArea, 'keydown', (event) => {
			const keyboard = event as KeyboardEvent;
			if ((keyboard.metaKey || keyboard.ctrlKey) && !keyboard.altKey) {
				const key = keyboard.key.toLowerCase();
				if (key === 's') {
					keyboard.preventDefault();
					this.saveRequested?.();
				} else if (key === 'z' && !keyboard.shiftKey) {
					keyboard.preventDefault();
					void this.undo();
				} else if ((key === 'z' && keyboard.shiftKey) || key === 'y') {
					keyboard.preventDefault();
					void this.redo();
				}
			}
		});
		this.render();
	}

	/** What the tab's ⋯ menu and the grid's right-click menu offer: the same commands, on the current selection. */
	menuItems(): EditorMenuItem[] {
		const items: EditorMenuItem[] = [];
		if (!this.readOnly) {
			items.push(
				{ title: '添加行', icon: 'plus', run: () => this.addRow() },
				{ title: '添加列', icon: 'plus', run: () => this.addColumn() },
				{ title: '删除行', icon: 'trash-2', run: () => this.deleteRow() },
				{ title: '删除列', icon: 'trash-2', run: () => this.deleteColumn() },
				{ title: '按此列升序（仅显示）', icon: 'arrow-up-narrow-wide', run: () => this.sortBy(true) },
				{ title: '按此列降序（仅显示）', icon: 'arrow-down-wide-narrow', run: () => this.sortBy(false) },
			);
			if (this.pendingSort) {
				items.push({ title: '将排序写入文件', icon: 'check', run: () => this.applySort() });
			}
		}
		items.push(
			{ title: '筛选', icon: 'filter', checked: this.filterEnabled, run: () => { this.filterEnabled = !this.filterEnabled; this.render(); } },
			{ title: '标题行', icon: 'heading', checked: this.headerEnabled, run: () => { this.headerEnabled = !this.headerEnabled; this.render(); } },
			{ title: this.sourceMode ? '网格视图' : '源码视图', icon: 'code', run: () => this.toggleSource() },
		);
		return items;
	}

	onStatusChange(fn: () => void): void {
		this.statusListener = fn;
	}

	/** Rows, columns, separator and selection, for the host's status bar. */
	statusParts(): string[] {
		const parts = [
			`${this.model.rowCount} 行`,
			`${this.model.columnCount} 列`,
			`分隔符 ${this.model.separator === '\t' ? '制表符' : this.model.separator}`,
			`第 ${this.selection.record + 1} 行第 ${this.selection.column + 1} 列`,
		];
		if (this.sourceMode) parts.push('源码视图');
		if (this.filterEnabled) parts.push('筛选仅影响显示');
		if (this.pendingSort) parts.push(`待应用排序：第 ${this.pendingSort.column + 1} 列${this.pendingSort.ascending ? '升序' : '降序'}`);
		if (this.model.issues.length > 0) parts.push('原文结构待修复');
		return parts;
	}

	private sortBy(ascending: boolean): void {
		this.pendingSort = { column: this.selection.column, ascending };
		this.render();
		this.renderStatus();
	}

	/** The grid's own menu, at the pointer: the same commands the ⋯ menu carries, on the cell that was right-clicked. */
	private showGridMenu(event: MouseEvent): void {
		event.preventDefault();
		const cell = (event.target as HTMLElement | null)?.closest?.('[data-record]');
		if (cell instanceof HTMLElement) {
			const record = Number(cell.dataset.record);
			const column = Number(cell.dataset.column);
			if (Number.isFinite(record) && Number.isFinite(column)) {
				this.selection = { record, column };
				this.anchor = this.selection;
				this.renderSelection();
				this.renderStatus();
			}
		}
		this.closeGridMenu();
		const box = element(this.doc, 'div', { cls: 'anyview-context-menu', parent: this.host });
		const rect = this.host.getBoundingClientRect();
		box.style.left = `${Math.max(0, event.clientX - rect.left)}px`;
		box.style.top = `${Math.max(0, event.clientY - rect.top)}px`;
		for (const item of this.menuItems()) {
			const button = element(this.doc, 'button', {
				text: `${item.checked ? '✓ ' : ''}${item.title}`,
				cls: 'anyview-context-item',
				attr: { type: 'button' },
				parent: box,
			});
			button.addEventListener('click', () => {
				this.closeGridMenu();
				item.run();
			});
		}
		this.contextMenu = box;
		// Anywhere pressed outside the menu ends it; a press inside is the item's own click, which ends it too.
		this.doc.addEventListener('pointerdown', (other: Event) => {
			if (other instanceof MouseEvent && box.contains(other.target as Node)) return;
			this.closeGridMenu();
		}, { signal: this.signal });
		this.doc.addEventListener('keydown', (key) => {
			if (key.key === 'Escape') this.closeGridMenu();
		}, { signal: this.signal });
	}

	private closeGridMenu(): void {
		this.contextMenu?.remove();
		this.contextMenu = null;
	}

		setSaveRequested(fn: () => void): void {
		this.saveRequested = fn;
	}

	/** What was exported is the file now: what the editor says of its changes is counted from it. */
	saved(bytes: Uint8Array): void {
		const text = decodeOrThrow(bytes).decoded.text;
		this.baseline = parseDocument(text, this.model.separator);
	}

	private snapshot(): void {
		const text = this.model.toText();
		this.history.push(text);
		this.historyBytes += text.length;
		while (this.historyBytes > HISTORY_BYTE_LIMIT && this.history.length > 1) {
			const removed = this.history.shift();
			if (removed) this.historyBytes -= removed.length;
		}
		while (this.history.length > HISTORY_LIMIT) {
			const removed = this.history.shift();
			if (removed) this.historyBytes -= removed.length;
		}
		this.redoStack.length = 0;
	}

	private markChanged(): void {
		this.revisionValue++;
		this.changed();
		this.renderStatus();
	}

	private addRow(): void {
		if (this.readOnly) return;
		this.snapshot();
		const at = this.headerEnabled
			? Math.max(1, this.selection.record + 1)
			: this.selection.record + 1;
		this.model.insertRow(at);
		this.selection = { record: Math.min(at, this.model.rowCount - 1), column: this.selection.column };
		this.markChanged();
		this.render();
	}

	private addColumn(): void {
		if (this.readOnly) return;
		this.snapshot();
		this.model.insertColumn(this.selection.column + 1);
		this.filters.splice(this.selection.column + 1, 0, '');
		this.markChanged();
		this.render();
	}

	private deleteRow(): void {
		if (this.readOnly) return;
		this.snapshot();
		if (!this.model.deleteRow(this.selection.record)) {
			this.history.pop();
			return;
		}
		this.selection.record = Math.max(0, Math.min(this.selection.record, this.model.rowCount - 1));
		this.markChanged();
		this.render();
	}

	private deleteColumn(): void {
		if (this.readOnly) return;
		this.snapshot();
		if (!this.model.deleteColumn(this.selection.column)) {
			this.history.pop();
			return;
		}
		this.filters.splice(this.selection.column, 1);
		this.selection.column = Math.max(0, Math.min(this.selection.column, this.model.columnCount - 1));
		this.markChanged();
		this.render();
	}

	private applySort(): void {
		if (this.readOnly || !this.pendingSort) return;
		this.snapshot();
		this.model.sort([this.pendingSort], this.headerEnabled);
		// Sorting a filtered view is only allowed after clearing the filter.
		this.filterEnabled = false;
		this.pendingSort = null;
		this.markChanged();
		this.render();
	}

	/** Grid ⇄ source, asked for from the header icon or the ⋯ menu; what the source shows is parsed back into the grid. */
	toggleSource(): void {
		this.commitEdit(false);
		if (!this.sourceMode) {
			this.sourceMode = true;
			this.sourceDirty = false;
			this.sourceArea.value = this.model.toText().replace(/\r\n|\r/g, '\n');
			this.gridHost.parentElement?.classList.add('anyview-hidden');
			this.sortBanner?.classList.add('anyview-hidden');
			this.sourceHost.classList.remove('anyview-hidden');
			this.formula.classList.add('anyview-hidden');
			this.sourceArea.focus();
			this.renderStatus();
		} else {
			const sourceText = this.sourceDirty
				? this.sourceArea.value.replace(/\r\n|\r|\n/g, this.sourceEnding)
				: this.model.toText();
			const parsed = CsvModel.fromText(sourceText, this.model.separator);
			this.model = parsed;
			this.sourceDirty = false;
			this.filters = Array.from({ length: Math.max(1, parsed.columnCount) }, () => '');
			this.sourceMode = false;
			this.sourceHost.classList.add('anyview-hidden');
			this.gridHost.parentElement?.classList.remove('anyview-hidden');
			this.sortBanner?.classList.remove('anyview-hidden');
			this.render();
		}
	}

	/** True while the raw text is shown instead of the grid: the header icon says which way it goes. */
	isSourceMode(): boolean {
		return this.sourceMode;
	}

	private sourceChanged(): void {
		if (this.readOnly) return;
		this.sourceDirty = true;
		const now = Date.now();
		if (now - this.lastSnapshotAt > 500) {
			const before = this.model.toText();
			this.history.push(before);
			this.historyBytes += before.length;
			this.redoStack.length = 0;
			this.lastSnapshotAt = now;
		}
		this.revisionValue++;
		this.changed();
		this.renderStatus();
	}

	private render(): void {
		if (this.disposed) return;
		if (this.sourceMode) {
			this.renderStatus();
			return;
		}
		if (this.filters.length !== Math.max(1, this.model.columnCount)) {
			this.filters = Array.from({ length: Math.max(1, this.model.columnCount) }, () => '');
		}
		const previousScroll = this.gridHost.parentElement?.scrollTop ?? this.scrollTop;
		clear(this.gridHost);
		const doc = this.doc;
		const filterBar = element(doc, 'div', { cls: 'anyview-csv-filterbar', parent: this.gridHost });
		if (this.filterEnabled) {
			for (let column = 0; column < this.model.columnCount; column++) {
				const input = element(doc, 'input', {
					cls: 'anyview-csv-filter',
					attr: { type: 'search', placeholder: `筛选第 ${column + 1} 列` },
					parent: filterBar,
				});
				input.value = this.filters[column] ?? '';
				input.addEventListener('input', () => {
					this.filters[column] = input.value;
					this.renderBody();
					this.renderStatus();
				});
			}
		}
		if (this.model.issues.length > 0) {
			this.issueEl.classList.remove('anyview-hidden');
			this.issueEl.textContent = `原文结构存在问题：${this.model.issuesText()}。请在源码视图修复后再保存。`;
		} else {
			this.issueEl.classList.add('anyview-hidden');
		}
		this.renderBody();
		if (previousScroll > 0) this.gridHost.parentElement!.scrollTop = previousScroll;
	}

	private visibleRecords(): number[] {
		const rows: number[] = [];
		const start = this.headerEnabled ? 1 : 0;
		for (let record = start; record < this.model.rowCount; record++) {
			if (!this.rowMatches(record)) continue;
			rows.push(record);
		}
		// An order asked for and not yet written is shown, and only shown: the same order the writing gives.
		if (this.pendingSort) {
			const { column, ascending } = this.pendingSort;
			rows.sort((a, b) => {
				const comparison = compareValues(this.model.value(a, column), this.model.value(b, column));
				return ascending ? comparison : -comparison;
			});
		}
		return rows;
	}

	private rowMatches(record: number): boolean {
		if (!this.filterEnabled) return true;
		for (let column = 0; column < this.filters.length; column++) {
			const query = this.filters[column] ?? '';
			if (!query) continue;
			const value = this.model.value(record, column);
			if (!value.toLowerCase().includes(query.toLowerCase())) return false;
		}
		return true;
	}

	private renderBody(): void {
		const doc = this.doc;
		const oldTable = this.gridHost.querySelector('table');
		oldTable?.remove();
		this.gridHost.querySelector('.anyview-csv-more')?.remove();
		const table = element(doc, 'table', { cls: 'anyview-csv-table', parent: this.gridHost });
		const head = element(doc, 'thead', { parent: table });
		const headerRow = element(doc, 'tr', { parent: head });
		element(doc, 'th', { text: '#', cls: 'anyview-csv-rownum', parent: headerRow });
		if (this.headerEnabled && this.model.rowCount > 0) {
			for (let c = 0; c < this.model.columnCount; c++) {
				const th = element(doc, 'th', {
					text: this.model.value(0, c),
					attr: { tabindex: '0', 'data-record': '0', 'data-column': String(c) },
					cls: this.isSelected(0, c) ? 'anyview-csv-selected' : '',
					parent: headerRow,
				});
				this.bindCell(th, { record: 0, column: c });
			}
		} else {
			for (let c = 0; c < this.model.columnCount; c++) {
				element(doc, 'th', { text: columnLabel(c), parent: headerRow });
			}
		}
		const body = element(doc, 'tbody', { parent: table });
		const records = this.visibleRecords();
		const paged = records.length > MAX_FULL_RENDER_ROWS;
		// A long file is shown a page at a time. The page starts where it was asked to, but never past the last
		// record: a filter that hides rows can leave it beyond the ones that are left.
		if (paged) {
			const lastStart = Math.floor((records.length - 1) / RENDER_PAGE) * RENDER_PAGE;
			this.renderOffset = Math.max(0, Math.min(this.renderOffset, lastStart));
		} else {
			this.renderOffset = 0;
		}
		const limit = paged ? RENDER_PAGE : records.length;
		const shown = Math.min(limit, records.length - this.renderOffset);
		const slice = records.slice(this.renderOffset, this.renderOffset + shown);
		for (const record of slice) {
			const tr = element(doc, 'tr', { parent: body });
			element(doc, 'td', {
				text: String(record + 1),
				cls: 'anyview-csv-rownum',
				parent: tr,
			});
			for (let c = 0; c < this.model.columnCount; c++) {
				const td = element(doc, 'td', {
					text: this.model.value(record, c),
					attr: { tabindex: '0', 'data-record': String(record), 'data-column': String(c) },
					cls: this.isSelected(record, c) ? 'anyview-csv-selected' : '',
					parent: tr,
				});
				this.bindCell(td, { record, column: c });
			}
		}
		if (paged) {
			const note = element(doc, 'div', {
				cls: 'anyview-csv-more',
				text: `为保持滚动流畅，当前显示第 ${this.renderOffset + 1}–${this.renderOffset + shown} 行，共 ${records.length} 行。`,
				parent: this.gridHost,
			});
			const pageButton = (label: string, to: number) => {
				const button = element(doc, 'button', {
					text: label, cls: 'anyview-button', parent: note,
				});
				button.addEventListener('click', () => {
					this.renderOffset = to;
					this.render();
				});
			};
			// The last page has no page after it, and every page but the first has the ones before it.
			if (this.renderOffset + shown < records.length) pageButton('加载更多', this.renderOffset + RENDER_PAGE);
			if (this.renderOffset > 0) {
				pageButton('前一页', this.renderOffset - RENDER_PAGE);
				pageButton('回到首行', 0);
			}
		}
	}

	private bindCell(cell: HTMLElement, position: Cell): void {
		cell.addEventListener('click', (event) => {
			if (event.shiftKey && this.anchor) {
				this.selection = position;
			} else {
				this.anchor = position;
				this.selection = position;
			}
			this.renderSelection();
			this.renderStatus();
		});
		cell.addEventListener('dblclick', () => this.beginEdit(position));
		cell.addEventListener('keydown', (event) => {
			const keyboard = event;
			if (keyboard.key === 'Enter' && !this.editing) {
				keyboard.preventDefault();
				this.beginEdit(position);
			}
		});
	}

	private startCell(): Cell {
		if (!this.anchor) return this.selection;
		const a = this.anchor;
		const b = this.selection;
		return {
			record: Math.min(a.record, b.record),
			column: Math.min(a.column, b.column),
		};
	}

	private endCell(): Cell {
		if (!this.anchor) return this.selection;
		const a = this.anchor;
		const b = this.selection;
		return {
			record: Math.max(a.record, b.record),
			column: Math.max(a.column, b.column),
		};
	}

	private isSelected(record: number, column: number): boolean {
		const start = this.startCell();
		const end = this.endCell();
		return record >= start.record && record <= end.record && column >= start.column && column <= end.column;
	}

	private renderSelection(): void {
		this.gridHost.querySelectorAll<HTMLElement>('td,th[data-record]').forEach((td) => {
			const r = Number(td.dataset.record);
			const c = Number(td.dataset.column);
			if (!Number.isFinite(r) || !Number.isFinite(c)) return;
			td.classList.toggle('anyview-csv-selected', this.isSelected(r, c));
		});
	}

	private beginEdit(position: Cell): void {
		if (this.readOnly || this.editing) return;
		const target = this.gridHost.querySelector<HTMLElement>(
			`[data-record="${position.record}"][data-column="${position.column}"]`,
		);
		if (!target) return;
		const value = this.model.value(position.record, position.column);
		clear(target);
		const input = element(this.doc, 'textarea', {
			cls: 'anyview-csv-cell-editor',
			attr: { rows: '1' },
			parent: target,
		});
		input.value = value;
		this.editing = position;
		this.formula.value = value;
		this.formula.classList.remove('anyview-hidden');
		input.addEventListener('input', () => this.mirrorFormula());
		input.focus();
		const commit = (save: boolean) => {
			if (!this.editing) return;
			this.editing = null;
			input.remove();
			this.formula.classList.add('anyview-hidden');
			if (save) {
				this.snapshot();
				if (!this.model.setValue(position.record, position.column, input.value)) {
					this.history.pop();
				} else {
					this.markChanged();
				}
			}
			this.render();
			// The rerender replaced the cell; focus the same position again.
			const again = this.gridHost.querySelector<HTMLElement>(
				`[data-record="${this.selection.record}"][data-column="${this.selection.column}"]`,
			);
			again?.focus();
		};
		input.addEventListener('keydown', (event) => {
			const keyboard = event;
			if (keyboard.key === 'Enter' && !keyboard.shiftKey) {
				keyboard.preventDefault();
				event.stopPropagation();
				commit(true);
			} else if (keyboard.key === 'Escape') {
				keyboard.preventDefault();
				event.stopPropagation();
				commit(false);
			}
		});
		input.addEventListener('blur', () => commit(true));
	}

	/** The formula line's Enter or blur: what it holds goes into the open cell, which takes it as its own value. */
	private commitFormula(): void {
		if (this.readOnly || this.sourceMode || !this.editing) return;
		const input = this.gridHost.querySelector<HTMLTextAreaElement>('textarea.anyview-csv-cell-editor');
		if (input) input.value = this.formula.value;
	}

	/** The value being typed into the open cell is mirrored on the formula line, as a spreadsheet does. */
	private mirrorFormula(): void {
		if (this.editing) this.formula.value = this.gridHost.querySelector<HTMLTextAreaElement>('textarea.anyview-csv-cell-editor')?.value ?? '';
	}

	private commitEdit(save: boolean): void {
		const input = this.gridHost.querySelector<HTMLTextAreaElement>('textarea.anyview-csv-cell-editor');
		if (!input) return;
	 if (save) input.blur();
		else input.remove();
		this.editing = null;
	}

	private gridKeyDown(event: KeyboardEvent): void {
		if (this.editing) return;
		const command = event.metaKey || event.ctrlKey;
		if (command) {
			if (event.key.toLowerCase() === 'c') {
				// Let the native copy event read the selection.
				return;
			}
			if (event.key.toLowerCase() === 'v') return;
			if (event.key.toLowerCase() === 's') {
				event.preventDefault();
				this.saveRequested?.();
				return;
			}
		}
		const delta: Record<string, Cell> = {
			ArrowUp: { record: -1, column: 0 },
			ArrowDown: { record: 1, column: 0 },
			ArrowLeft: { record: 0, column: -1 },
			ArrowRight: { record: 0, column: 1 },
		};
		const move = delta[event.key];
		if (move) {
			event.preventDefault();
			const next: Cell = {
				record: Math.max(0, Math.min(this.selection.record + move.record, this.model.rowCount - 1)),
				column: Math.max(0, Math.min(this.selection.column + move.column, this.model.columnCount - 1)),
			};
			this.selection = next;
			this.anchor = next;
			this.renderSelection();
			this.renderStatus();
			this.gridHost.querySelector<HTMLElement>(
				`[data-record="${next.record}"][data-column="${next.column}"]`,
			)?.focus();
		return;
		}
		if (event.key === 'Delete' || event.key === 'Backspace') {
			event.preventDefault();
			this.clearSelection();
		}
	}

	private clearSelection(): void {
		if (this.readOnly) return;
		const start = this.startCell();
		const end = this.endCell();
		this.snapshot();
		let changed = false;
		for (let r = start.record; r <= end.record; r++) {
			for (let c = start.column; c <= end.column; c++) {
				if (this.model.setValue(r, c, '')) changed = true;
			}
		}
		if (!changed) this.history.pop();
		else this.markChanged();
		this.render();
	}

	private selectionText(): string {
		const start = this.startCell();
		const end = this.endCell();
		const lines: string[] = [];
		for (let r = start.record; r <= end.record; r++) {
			const row: string[] = [];
			for (let c = start.column; c <= end.column; c++) {
				row.push(this.model.value(r, c));
			}
			lines.push(row.join('\t'));
		}
		return lines.join('\n');
	}

	private gridCopy(event: ClipboardEvent): void {
		if (this.editing) return;
		const text = this.selectionText();
		if (!text) return;
		event.clipboardData?.setData('text/plain', text);
		event.preventDefault();
	}

	private gridPaste(event: ClipboardEvent): void {
		if (this.readOnly || this.editing) return;
		const text = event.clipboardData?.getData('text/plain') ?? '';
		if (!text) return;
		event.preventDefault();
		const grid = parseClipboardGrid(text);
		const start = this.startCell();
		const affected = grid.slice(0, 50).map((row) => row.slice(0, 20));
		this.pendingPaste = {
			text,
			record: start.record,
			column: start.column,
			rows: grid.length,
			columns: Math.max(...affected.map((row) => row.length), 0),
		};
		this.showPasteConfirm();
	}

	private showPasteConfirm(): void {
		const paste = this.pendingPaste;
		if (!paste) return;
		const existing = this.host.querySelector('.anyview-csv-paste-confirm');
		existing?.remove();
		const doc = this.doc;
		const box = element(doc, 'div', { cls: 'anyview-csv-paste-confirm', parent: this.host });
		element(doc, 'span', {
			text: `将粘贴 ${paste.rows}×${paste.columns} 到第 ${paste.record + 1} 行第 ${paste.column + 1} 列。`,
			parent: box,
		});
		const confirm = element(doc, 'button', { text: '粘贴', cls: 'anyview-button mod-cta', parent: box });
		const cancel = element(doc, 'button', { text: '取消', cls: 'anyview-button', parent: box });
		confirm.addEventListener('click', () => {
			const grid = parseClipboardGrid(paste.text);
			this.snapshot();
			if (this.model.paste(paste.record, paste.column, grid) > 0) this.markChanged();
			else this.history.pop();
			this.pendingPaste = null;
			box.remove();
			this.render();
		});
		cancel.addEventListener('click', () => {
			this.pendingPaste = null;
			box.remove();
		});
	}

	private renderStatus(): void {
		this.statusListener?.();
		this.renderSortBanner();
	}

	/** An order asked for and not yet written is a decision waiting: a thin banner says it, with the one way to write it. */
	private sortBanner: HTMLElement | null = null;

	private renderSortBanner(): void {
		this.sortBanner?.remove();
		this.sortBanner = null;
		if (!this.pendingSort || this.readOnly) return;
		const { column, ascending } = this.pendingSort;
		const box = element(this.doc, 'div', { cls: 'anyview-banner anyview-csv-sort-banner' });
		// Above the grid, under any structural warning: thin, and gone once the order is written or cancelled.
		this.host.insertBefore(box, this.issueEl.nextSibling);
		element(this.doc, 'span', {
			text: `第 ${column + 1} 列按${ascending ? '升' : '降'}序显示，尚未写入文件。`,
			parent: box,
		});
		const apply = element(this.doc, 'button', { text: '写入文件', cls: 'anyview-button mod-cta', parent: box });
		apply.addEventListener('click', () => this.applySort(), { signal: this.signal });
		const cancel = element(this.doc, 'button', { text: '取消排序', cls: 'anyview-button', parent: box });
		cancel.addEventListener('click', () => {
			this.pendingSort = null;
			this.render();
			this.renderStatus();
		}, { signal: this.signal });
		this.sortBanner = box;
	}

 async flushInput(): Promise<void> {
		if (this.composing) {
			await Promise.race([
				new Promise<void>((resolve) => {
					this.compositionResolve = resolve;
				}),
				new Promise<void>((resolve) => setTimeout(resolve, 5000)),
			]);
		}
		const input = this.gridHost.querySelector<HTMLTextAreaElement>('textarea.anyview-csv-cell-editor');
		if (input) input.blur();
	}

	revision(): number {
		return this.revisionValue;
	}

	/** The table as file text and as the verifier holds it, with what is said of the change; what every export is made of. */
	private exported(): { text: string; bytes: (encoding: Encoding) => Uint8Array; changedParts: string[]; intent: string[] } {
		const text = this.sourceMode
			? (this.sourceDirty
				? this.sourceArea.value.replace(/\r\n|\r|\n/g, this.sourceEnding)
				: this.model.toText())
			: this.model.toText();
		const parsed = this.sourceMode ? CsvModel.fromText(text, this.model.separator) : this.model;
		// Found again from the file's text and this one, as the verifier finds what it holds the export to: it
		// is true after an undo or a redo rebuilt the table, and after a save made the file what it is.
		const changes = parsed.changesFrom(this.baseline);
		return {
			text,
			bytes: (encoding) => {
				const encoded = encodeText(text, encoding, this.decoded.bom);
				if (!encoded.ok) throw new AppError('export-failed', encoded.reason);
				return encoded.bytes;
			},
			changedParts: changes.includes('structural') ? ['structure'] : changes,
			intent: [
				`csv-canonical:${parsed.canonicalHash()}`,
				`csv-separator:${parsed.separator}`,
				`csv-trailing:${parsed.trailingEnding ? '1' : '0'}`,
				`csv-changed:${changes.join(',')}`,
				`csv-text-sha256:${sha256Hex(new TextEncoder().encode(text))}`,
			],
		};
	}

	async serialize(): Promise<Candidate> {
		if (this.readOnly) throw new AppError('export-failed', '只读会话不能导出');
		// The file's own encoding cannot be written: the table is given as it can be saved, which is as a copy. Said so by the
		// coordinator, as a write to the original is not even tried.
		if (!this.decoded.canEncode) return this.serializeCopy();
		const { bytes, changedParts, intent } = this.exported();
		return {
			revision: this.revisionValue,
			bytes: bytes(this.decoded.encoding),
			changedParts,
			intent,
			writeMode: 'in-place',
		};
	}

	/**
	 * What "save as" writes: a file that can be written back is copied in its
	 * own encoding; one in an encoding the runtime can only read is given as
	 * UTF-8 — a file that can be edited from then on — and only as a new file.
	 */
	async serializeCopy(): Promise<Candidate> {
		if (this.readOnly) throw new AppError('export-failed', '只读会话不能导出');
		if (this.decoded.canEncode) return this.serialize();
		const { bytes, changedParts, intent } = this.exported();
		return {
			revision: this.revisionValue,
			bytes: bytes('utf-8'),
			changedParts,
			intent: [...intent, 'encoding:utf-8'],
			writeMode: 'copy-only',
			copyNote: '当前编码只能读取，可另存 UTF-8 副本',
		};
	}

	async undo(): Promise<void> {
		if (this.readOnly) return;
		await this.flushInput();
		const previous = this.history.pop();
		if (previous === undefined) return;
	 this.redoStack.push(this.sourceMode ? this.sourceArea.value : this.model.toText());
		this.restoreText(previous);
	}

	async redo(): Promise<void> {
		if (this.readOnly) return;
		await this.flushInput();
		const next = this.redoStack.pop();
		if (next === undefined) return;
		this.history.push(this.sourceMode ? this.sourceArea.value : this.model.toText());
		this.restoreText(next);
	}

	private restoreText(text: string): void {
		this.model = CsvModel.fromText(text, this.model.separator);
		this.renderOffset = 0;
		this.sourceDirty = false;
		this.filters = Array.from({ length: Math.max(1, this.model.columnCount) }, () => '');
		if (this.sourceMode) this.sourceArea.value = text.replace(/\r\n|\r/g, '\n');
		this.revisionValue++;
		this.changed();
		this.render();
	}

	dispose(): void {
		if (this.disposed) return;
		this.disposed = true;
		this.compositionResolve?.();
		this.contextMenu = null;
		this.sortBanner = null;
		while (this.host.firstChild) this.host.removeChild(this.host.firstChild);
		this.host.classList.remove('anyview-csv');
	}

	resize(): void {
		this.scrollTop = this.gridHost.parentElement?.scrollTop ?? 0;
	}
}

function columnLabel(index: number): string {
	let value = index + 1;
	let label = '';
	while (value > 0) {
		const remainder = (value - 1) % 26;
		label = String.fromCharCode(65 + remainder) + label;
		value = Math.floor((value - 1) / 26);
	}
	return label;
}
