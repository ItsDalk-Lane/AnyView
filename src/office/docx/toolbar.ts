/**
 * The Word document's own controls, above the engine's toolbar: what the
 * engine has no button for, and what needs the document's package rather than
 * its commands. They are plain elements beside the editor, so the plugin's
 * styles reach them, and every one of them does its work through the
 * document, never through the engine's pages.
 */
import type { DocxEditorRef } from '@betteroffice/docx-react';
import { isAppError } from '../../core/contracts';
import { endOnEscape, endWithHost } from '../../core/dialog';
import { element, setText } from '../../core/dom';
import { WordDocument, type WordMode } from './word';
import { fontUses } from './fonts';
import { DocxPackage } from './package';

export type WordContext = { word: WordDocument; api: DocxEditorRef; tools: WordTools };

/** What one control does. An error it throws is shown in the document's status line, not thrown on. */
export type WordAction = (context: WordContext) => void | Promise<void>;

export type WordItem = {
	label: string;
	run: WordAction;
	/** Whether the control can be used now; true when it does not say. */
	enabled?(context: WordContext): boolean;
	title?: string;
};

export type WordGroup = { label: string; items: WordItem[] };

const MODE_LABELS: Array<[WordMode, string]> = [['editing', '编辑'], ['suggesting', '修订'], ['viewing', '查看']];

/** A dialog that shows rows, as the fonts a document is shown in. Resolves when it is closed. */
export function showRows(host: HTMLElement, title: string, head: string[], rows: string[][], note?: string): Promise<void> {
	const doc = host.ownerDocument;
	const layer = element(doc, 'div', { cls: 'anyview-dialog-layer', parent: doc.body });
	layer.addEventListener('pointerdown', (event) => event.stopPropagation());
	const card = element(doc, 'div', { cls: 'anyview-dialog anyview-word-rows', attr: { role: 'dialog', 'aria-modal': 'true', 'aria-label': title }, parent: layer });
	setText(element(doc, 'h3', { cls: 'anyview-dialog-title', parent: card }), title);
	if (note) setText(element(doc, 'p', { cls: 'anyview-dialog-message', parent: card }), note);
	const table = element(doc, 'table', { cls: 'anyview-word-table', parent: card });
	const headRow = element(doc, 'tr', { parent: element(doc, 'thead', { parent: table }) });
	for (const name of head) setText(element(doc, 'th', { parent: headRow }), name);
	const body = element(doc, 'tbody', { parent: table });
	for (const row of rows) {
		const line = element(doc, 'tr', { parent: body });
		for (const cell of row) setText(element(doc, 'td', { parent: line }), cell);
	}
	if (rows.length === 0) setText(element(doc, 'p', { cls: 'anyview-dialog-message', parent: card }), '没有要列出的内容。');
	const actions = element(doc, 'div', { cls: 'anyview-dialog-actions', parent: card });
	return new Promise((resolve) => {
		let done = false;
		let withHost = (): void => {};
		let withEscape = (): void => {};
		const close = (): void => {
			if (done) return;
			done = true;
			withEscape();
			withHost();
			layer.remove();
			resolve();
		};
		const button = element(doc, 'button', { text: '关闭', cls: 'anyview-button', attr: { type: 'button' }, parent: actions });
		button.addEventListener('click', close);
		withHost = endWithHost(doc, host, close);
		withEscape = endOnEscape(doc, layer, close);
		window.setTimeout(() => button.focus(), 0);
	});
}

export class WordTools {
	readonly el: HTMLElement;
	/** The editor's own container, under the controls: what stands beside the document goes there. */
	readonly editorHost: HTMLElement;
	private readonly groups: WordGroup[] = [];
	private readonly statusEl: HTMLElement;
	private readonly waitEl: HTMLElement;
	private readonly pageEl: HTMLElement;
	private readonly zoomEl: HTMLElement;
	private readonly searchState: HTMLElement;
	private readonly searchInput: HTMLInputElement;
	private readonly pageInput: HTMLInputElement;
	private readonly modeSelect: HTMLSelectElement;
	private readonly buttons: Array<{ button: HTMLButtonElement; item: WordItem }> = [];
	private readonly timer: number;
	private unwatch: (() => void) | null = null;
	/** What a control said of its work; it stays until the document does something else. */
	private said = '';

	constructor(private readonly options: { host: HTMLElement; editorHost: HTMLElement; word: WordDocument; onReady?(): void }) {
		const { host, word } = options;
		const doc = host.ownerDocument;
		this.editorHost = options.editorHost;
		this.el = element(doc, 'div', { cls: 'anyview-word-tools', attr: { role: 'toolbar', 'aria-label': 'Word 工具' } });
		host.insertBefore(this.el, options.editorHost);
		const row = element(doc, 'div', { cls: 'anyview-word-row', parent: this.el });
		if (!word.readOnly) {
			this.modeSelect = element(doc, 'select', { cls: 'anyview-word-select', attr: { 'aria-label': '模式' }, parent: row });
			for (const [mode, name] of MODE_LABELS) {
				element(doc, 'option', { text: name, attr: { value: mode }, parent: this.modeSelect });
			}
			this.modeSelect.addEventListener('change', () => {
				word.settings.mode = this.modeSelect.value as WordMode;
			});
			} else {
				this.modeSelect = element(doc, 'select', { cls: 'anyview-word-select anyview-hidden' });
			}
		if (!word.readOnly) {
			// The engine's own history ends at the reload an operation needs: these go on across it.
			this.addButton(row, {
				label: '撤销',
				title: '撤销上一步：最后一次输入，或上一项文档操作',
				enabled: ({ word: one }) => one.canUndo(),
				run: async ({ word: one }) => {
					await one.undo();
				},
			});
			this.addButton(row, {
				label: '重做',
				title: '重做一步',
				enabled: ({ word: one }) => one.canRedo(),
				run: async ({ word: one }) => {
					await one.redo();
				},
			});
		}
		this.addButton(row, { label: '适合宽度', title: '缩放到页宽与可用宽度相同', run: ({ word: one }) => void one.fitWidth() });
		this.addButton(row, { label: '实际大小', title: '按打印尺寸显示', run: ({ word: one }) => one.setZoom(1) });
		this.addButton(row, { label: '−', title: '缩小', run: ({ word: one }) => one.setZoom(one.zoom() / 1.2) });
		this.zoomEl = element(doc, 'span', { cls: 'anyview-word-zoom', parent: row, text: '100%' });
		this.addButton(row, { label: '+', title: '放大', run: ({ word: one }) => one.setZoom(one.zoom() * 1.2) });
		element(doc, 'span', { cls: 'anyview-word-sep', parent: row });
		this.pageEl = element(doc, 'span', { cls: 'anyview-word-page', parent: row, text: '第 1 页' });
		this.addButton(row, { label: '◀', title: '上一页', run: ({ word: one }) => one.goToPage(one.currentPage() - 1) });
		this.addButton(row, { label: '▶', title: '下一页', run: ({ word: one }) => one.goToPage(one.currentPage() + 1) });
		this.pageInput = element(doc, 'input', { cls: 'anyview-word-page-input', attr: { type: 'number', min: '1', 'aria-label': '跳到第几页' }, parent: row });
		this.pageInput.addEventListener('keydown', (event) => {
			if (event.key !== 'Enter') return;
			event.preventDefault();
			void this.safe(() => word.goToPage(Number(this.pageInput.value)));
		});
		const searchRow = element(doc, 'div', { cls: 'anyview-word-row', parent: this.el });
		this.searchInput = element(doc, 'input', { cls: 'anyview-word-search', attr: { type: 'search', placeholder: '在文档中查找', 'aria-label': '查找' }, parent: searchRow });
		this.searchInput.addEventListener('keydown', (event) => {
			if (event.key !== 'Enter') return;
			event.preventDefault();
			void this.safe(({ api }) => this.search(api, event.shiftKey ? 'previous' : 'next'));
		});
		this.addButton(searchRow, { label: '上一处', title: '上一个匹配', run: ({ api }) => this.search(api, 'previous') });
		this.addButton(searchRow, { label: '下一处', title: '下一个匹配', run: ({ api }) => this.search(api, 'next') });
		this.searchState = element(doc, 'span', { cls: 'anyview-word-search-state', parent: searchRow });
		this.addButton(searchRow, { label: '清除', title: '清除查找', run: ({ api }) => {
			api.clearSearch();
			this.searchInput.value = '';
			this.refresh();
		} });
		this.addButton(searchRow, { label: '字体…', title: '文档用到的字体和显示时替代的字体', run: () => this.showFonts() });
		this.statusEl = element(doc, 'span', { cls: 'anyview-word-status', attr: { 'aria-live': 'polite' }, parent: this.el });
		this.waitEl = element(doc, 'div', { cls: 'anyview-word-wait anyview-hidden', attr: { 'aria-hidden': 'true' }, parent: options.editorHost });
		host.classList.add('anyview-word-host');
		this.timer = window.setInterval(() => this.refresh(), 400);
	}

	/** Puts another group of controls at the end, with its name for readers. */
	add(group: WordGroup): void {
		this.groups.push(group);
		const row = element(this.el.ownerDocument, 'div', { cls: 'anyview-word-row', attr: { role: 'group', 'aria-label': group.label }, parent: this.el });
		for (const item of group.items) this.addButton(row, item);
		this.el.appendChild(this.statusEl);
	}

	private addButton(parent: HTMLElement, item: WordItem): void {
		const button = element(parent.ownerDocument, 'button', { cls: 'anyview-word-button', text: item.label, attr: { type: 'button', ...(item.title ? { title: item.title } : {}) }, parent });
		button.addEventListener('click', () => void this.safe(item.run));
		this.buttons.push({ button, item });
	}

	/** The engine's API is there: watch what changes the view. */
	ready(): void {
		this.unwatch?.();
		this.unwatch = this.options.word.engine.onSearchChange(() => this.refresh());
		this.refresh();
	}

	private async search(api: DocxEditorRef, direction: 'next' | 'previous'): Promise<void> {
		const query = this.searchInput.value;
		if (!query) return;
		if (api.getSearchState()?.query !== query) await api.search(query);
		else if (direction === 'previous') api.searchPrevious();
		else api.searchNext();
		this.refresh();
	}

	/** What the document is doing, or nothing; the editor is closed to input while it does. */
	report(message: string, tone: 'info' | 'error' = 'info'): void {
		if (message !== '' || tone === 'error') this.said = '';
		setText(this.statusEl, message);
		this.statusEl.setAttribute('data-tone', tone);
		this.waitEl.classList.toggle('anyview-hidden', !(tone === 'info' && message !== '' && this.options.word.busy));
	}

	/** Runs a control; what goes wrong is said, not thrown. */
	async safe(action: WordAction): Promise<void> {
		const word = this.options.word;
		try {
			await action({ word, api: word.engine, tools: this });
			if (!word.busy && !this.said) this.report('');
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

	/** Says what became of an operation, in the status line. */
	say(message: string): void {
		this.report(message);
		this.said = message;
	}

	refresh(): void {
		const word = this.options.word;
		if (!word.engineReady) return;
		try {
			const pages = word.pageCount();
			const page = Math.max(1, word.currentPage());
			setText(this.pageEl, pages > 0 ? `第 ${page} / ${pages} 页` : `第 ${page} 页`);
			// Read on the document the input belongs to: the document of a window apart has an active element of its own.
			if (this.pageInput.ownerDocument.activeElement !== this.pageInput) this.pageInput.value = String(page);
			this.pageInput.max = String(Math.max(1, pages));
			const zoom = `${Math.round(word.zoom() * 100)}%`;
			if (this.zoomEl.textContent !== zoom) setText(this.zoomEl, zoom);
			const search = word.engine.getSearchState();
			setText(this.searchState, search && search.total > 0 ? `${search.current + 1} / ${search.total}` : search ? '没有找到' : '');
			if (!word.readOnly && this.modeSelect.value !== word.settings.mode) this.modeSelect.value = word.settings.mode;
			for (const { button, item } of this.buttons) {
				const enabled = !word.busy && (item.enabled ? item.enabled({ word, api: word.engine, tools: this }) : true);
				if (button.disabled !== !enabled) button.disabled = !enabled;
			}
		} catch {
			// Between a document going and the next one showing there is nothing to read yet.
		}
	}

	private async showFonts(): Promise<void> {
		const bytes = await this.options.word.export().catch(() => null);
		const uses = bytes ? fontUses(await DocxPackage.open(bytes.bytes)) : [];
		const rows = uses.map((one) => [
			one.name,
			one.shown === 'embedded' ? '文档内嵌' : one.shown === 'bundled' ? `内置替代字体：${one.substitute ?? ''}` : `回退字体：${one.substitute ?? '内置基础字体'}`,
		]);
		await showRows(
			this.options.host,
			'文档字体',
			['文档里的字体', '显示时使用'],
			rows,
			uses.length === 0
				? ''
				: uses.some((one) => one.shown !== 'embedded')
					? '替代字体的字宽与原文档的字体不同，换行和分页可能与 Word 中不一样。'
					: '每一种字体都按文档里的名字显示。',
		);
	}

	dispose(): void {
		window.clearInterval(this.timer);
		this.unwatch?.();
		this.el.remove();
		this.waitEl.remove();
		this.options.host.classList.remove('anyview-word-host');
	}
}
