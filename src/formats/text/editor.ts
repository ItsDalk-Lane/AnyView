import type { Candidate, EditSession, EditorMenuItem } from '../../core/contracts';
import { AppError } from '../../core/contracts';
import { sha256Hex } from '../../core/bytes';
import { element, documentOf } from '../../core/dom';
import {
	countNewlines,
	encodeText,
	encodingLabel,
	joinDisplay,
	mapLineEndings,
	type DecodedText,
} from '../../core/text';

const HISTORY_BYTE_LIMIT = 8 * 1024 * 1024;
const COMPOSITION_TIMEOUT_MS = 5_000;
/** What the browser calls an input that is a step of its own and not typing going on: pasted, or dropped into the text. */
const OWN_STEP: ReadonlySet<string> = new Set(['insertFromPaste', 'insertFromDrop']);

type HistoryState = {
	text: string;
	endings: string[];
	start: number;
	end: number;
	time: number;
};

function positionOf(value: string, start: number): { line: number; column: number } {
	const before = value.slice(0, start);
	const line = before.split('\n').length;
	const currentLine = before.slice(before.lastIndexOf('\n') + 1);
	// Columns count characters, not UTF-16 units, so a character outside the basic plane is one.
	return { line, column: Array.from(currentLine).length + 1 };
}

/**
 * Native textarea editor with its own semantic undo history. It keeps the LF
 * display form plus the original line ending markers, so serialization only
 * rewrites the line endings that actually changed.
 */
export class TextEditor implements EditSession {
	private readonly root: HTMLElement;
	private readonly textarea: HTMLTextAreaElement;
	private readonly changed: () => void;
	private readonly decoded: DecodedText;
	private readonly readOnly: boolean;
	private readonly code: boolean;
	private readonly listeners: Array<{ target: EventTarget; type: string; fn: EventListener }> = [];
	private display: string;
	private endings: string[];
	private revisionValue = 0;
	private lastCommitted: HistoryState;
	private history: HistoryState[] = [];
	private redoStack: HistoryState[] = [];
	private historyBytes = 0;
	private composing = false;
	private compositionResolve: (() => void) | null = null;
	private disposed = false;
	private saveRequested: (() => void) | null = null;
	private copyRequested: (() => void) | null = null;
	private statusListener: (() => void) | null = null;
	private readonly searchState = { query: '', caseSensitive: false };
	private readonly findPanel: HTMLElement;
	private readonly findInput: HTMLInputElement;
	private readonly replaceRow: HTMLElement;
	private readonly replaceInput: HTMLInputElement;
	private readonly findCount: HTMLElement;

	constructor(options: {
		host: HTMLElement;
		decoded: DecodedText;
		code: boolean;
		changed: () => void;
		wrap: boolean;
		signal: AbortSignal;
		readOnly?: boolean;
	}) {
		this.root = options.host;
		this.changed = options.changed;
		this.decoded = options.decoded;
		this.readOnly = options.readOnly ?? false;
		this.code = options.code;
		const doc = documentOf(this.root);
		this.display = options.decoded.text.replace(/\r\n|\r/g, '\n');
		this.endings = options.decoded.text.match(/\r\n|\r|\n/g) ?? [];
		this.lastCommitted = {
			text: this.display,
			endings: [...this.endings],
			start: 0,
			end: 0,
			time: 0,
		};

		this.root.classList.add('anyview-text');
		// The text is the whole tab: no toolbar, no title, no bottom status row. Position and encoding
		// are reported to the host's status bar; wrapping and finding live in the ⋯ menu and ⌘F.
		this.textarea = element(doc, 'textarea', { cls: 'anyview-text-area', parent: this.root });
		this.textarea.value = this.display;
		this.textarea.readOnly = this.readOnly;
		this.textarea.spellcheck = !this.code;
		this.textarea.autocapitalize = 'off';
		this.textarea.setAttribute('autocorrect', 'off');
		// Named by a visually hidden label, not an aria-label: the host turns every aria-label into a hover bubble.
		const label = element(doc, 'span', {
			cls: 'anyview-visually-hidden',
			text: '文本内容',
			attr: { id: `anyview-text-label-${Math.random().toString(36).slice(2, 9)}` },
			parent: this.root,
		});
		this.textarea.setAttribute('aria-labelledby', label.id);
		if (this.code) this.textarea.classList.add('anyview-code-font');
		this.setWrap(options.wrap);

		// The find panel floats over the text, in the host's own document-search look; ⌘F opens it,
		// ⌥⌘F opens it with the replace row, Esc closes it.
		this.findPanel = element(doc, 'div', {
			cls: 'anyview-find-panel document-search-container anyview-hidden', parent: this.root,
		});
		const findRow = element(doc, 'div', { cls: 'anyview-find-row document-search', parent: this.findPanel });
		this.findInput = element(doc, 'input', {
			cls: 'document-search-input',
			attr: { type: 'search', placeholder: '查找' }, parent: findRow,
		});
		this.findCount = element(doc, 'span', { cls: 'anyview-find-count', parent: findRow });
		const caseToggle = element(doc, 'button', {
			text: 'Aa', cls: 'anyview-find-case document-search-button', attr: { type: 'button', 'aria-pressed': 'false' }, parent: findRow,
		});
		const findPrev = element(doc, 'button', {
			text: '↑', cls: 'document-search-button', attr: { type: 'button' }, parent: findRow,
		});
		const findNext = element(doc, 'button', {
			text: '↓', cls: 'document-search-button', attr: { type: 'button' }, parent: findRow,
		});
		const closeFind = element(doc, 'button', {
			text: '✕', cls: 'document-search-button anyview-find-close', attr: { type: 'button' }, parent: findRow,
		});
		this.replaceRow = element(doc, 'div', { cls: 'anyview-find-row document-search anyview-hidden', parent: this.findPanel });
		this.replaceInput = element(doc, 'input', {
			cls: 'document-search-input',
			attr: { type: 'text', placeholder: '替换为' }, parent: this.replaceRow,
		});
		const replaceOne = element(doc, 'button', {
			text: '替换当前', cls: 'anyview-button document-search-button', attr: { type: 'button' }, parent: this.replaceRow,
		});
		const replaceAll = element(doc, 'button', {
			text: '全部替换', cls: 'anyview-button document-search-button', attr: { type: 'button' }, parent: this.replaceRow,
		});
		// Finding is reading; replacing is not allowed of what cannot be written back.
		for (const control of [this.replaceInput, replaceOne, replaceAll]) control.disabled = this.readOnly;

		const on = (target: EventTarget, type: string, fn: EventListener, signal: AbortSignal) => {
			target.addEventListener(type, fn, { signal });
			this.listeners.push({ target, type, fn });
		};
		const signal = options.signal;
		on(this.textarea, 'input', (event) => this.handleInput(event as InputEvent), signal);
		on(this.textarea, 'beforeinput', (event) => {
			const input = event as InputEvent;
			if (input.inputType === 'historyUndo') {
				event.preventDefault();
				void this.undo();
			} else if (input.inputType === 'historyRedo') {
				event.preventDefault();
				void this.redo();
			}
		}, signal);
		on(this.textarea, 'compositionstart', () => {
			this.composing = true;
		}, signal);
		on(this.textarea, 'compositionend', () => {
			this.composing = false;
			this.compositionResolve?.();
			this.compositionResolve = null;
			this.commit(true);
		}, signal);
		on(this.textarea, 'keydown', (event) => {
			const keyboard = event as KeyboardEvent;
			if (keyboard.metaKey || keyboard.ctrlKey) {
				const key = keyboard.key.toLowerCase();
				if (!keyboard.altKey) {
					if (key === 'z' && !keyboard.shiftKey) {
						keyboard.preventDefault();
						void this.undo();
					} else if ((key === 'z' && keyboard.shiftKey) || key === 'y') {
						keyboard.preventDefault();
						void this.redo();
					} else if (key === 's') {
						keyboard.preventDefault();
						// What cannot be written back is saved as a copy, as the tab's own “保存” offers.
						(this.readOnly ? this.copyRequested : this.saveRequested)?.();
					} else if (key === 'f') {
						keyboard.preventDefault();
						this.openFind(false);
					}
				} else if (key === 'f') {
					keyboard.preventDefault();
					this.openFind(true);
				}
			}
			if (keyboard.key === 'Escape' && !this.findPanel.classList.contains('anyview-hidden')) {
				keyboard.preventDefault();
				this.closeFind();
			}
			if (this.code && keyboard.key === 'Tab' && !keyboard.ctrlKey && !keyboard.metaKey) {
				keyboard.preventDefault();
				this.insertText('\t');
			}
		}, signal);
		on(this.findPanel, 'keydown', (event) => {
			const keyboard = event as KeyboardEvent;
			if (keyboard.key === 'Escape') {
				keyboard.preventDefault();
				this.closeFind();
			} else if (keyboard.key === 'Enter' && keyboard.target === this.findInput) {
				keyboard.preventDefault();
				this.find(keyboard.shiftKey);
			} else if (keyboard.key === 'Enter' && keyboard.target === this.replaceInput) {
				keyboard.preventDefault();
				this.replaceCurrent();
			} else if ((keyboard.metaKey || keyboard.ctrlKey) && keyboard.altKey && keyboard.key.toLowerCase() === 'f') {
				keyboard.preventDefault();
				this.openFind(true);
			}
		}, signal);
		on(closeFind, 'click', () => this.closeFind(), signal);
		on(this.findInput, 'input', () => {
			this.searchState.query = this.findInput.value;
			this.updateFindCount();
		}, signal);
		on(caseToggle, 'click', () => {
			this.searchState.caseSensitive = !this.searchState.caseSensitive;
			caseToggle.setAttribute('aria-pressed', String(this.searchState.caseSensitive));
			this.updateFindCount();
		}, signal);
		on(findNext, 'click', () => this.find(false), signal);
		on(findPrev, 'click', () => this.find(true), signal);
		on(replaceOne, 'click', () => this.replaceCurrent(), signal);
		on(replaceAll, 'click', () => this.replaceAll(), signal);
		on(this.textarea, 'select', () => this.updateStatus(), signal);
		on(this.textarea, 'click', () => this.updateStatus(), signal);
		on(this.textarea, 'keyup', () => this.updateStatus(), signal);
		on(this.textarea, 'blur', () => {
			void this.flushInput();
		}, signal);
	}

	setSaveRequested(fn: () => void): void {
		this.saveRequested = fn;
	}

	/** Asked for when the user chooses to save the text as a copy: what is shown cannot be written back to its file. */
	setCopyRequested(fn: () => void): void {
		this.copyRequested = fn;
	}

	/** True when the text is in an encoding that can only be read: nothing is edited, and it can only be saved as a copy. */
	copyOnly(): boolean {
		return this.readOnly;
	}

	/** LF-normalized text currently shown; used by HTML previews. */
	getDisplayText(): string {
		return this.textarea.value;
	}

	private setWrap(wrap: boolean): void {
		this.textarea.classList.toggle('anyview-wrap', wrap);
	}

	/** Opens the floating find panel; with replace, the replace row too. What is selected seeds the query. */
	openFind(replace = false): void {
		this.findPanel.classList.remove('anyview-hidden');
		this.replaceRow.classList.toggle('anyview-hidden', !replace);
		const selected = this.textarea.value.slice(this.textarea.selectionStart, this.textarea.selectionEnd);
		if (selected && !selected.includes('\n')) {
			this.findInput.value = selected;
			this.searchState.query = selected;
		}
		this.updateFindCount();
		this.findInput.focus();
		this.findInput.select();
	}

	private closeFind(): void {
		this.findPanel.classList.add('anyview-hidden');
		this.textarea.focus();
	}

	/** What the ⋯ menu offers for this text: wrapping, and the two find panels. */
	menuItems(): EditorMenuItem[] {
		const items: EditorMenuItem[] = [
			{
				title: '自动换行',
				icon: 'wrap-text',
				checked: this.textarea.classList.contains('anyview-wrap'),
				run: () => this.setWrap(!this.textarea.classList.contains('anyview-wrap')),
			},
			{ title: '查找…', icon: 'search', run: () => this.openFind(false) },
			{ title: '替换…', icon: 'replace', run: () => this.openFind(true) },
		];
		if (!this.decoded.canEncode) {
			items.push({ title: '另存为 UTF-8 副本…', icon: 'save', run: () => this.copyRequested?.() });
		}
		return items;
	}

	onStatusChange(fn: () => void): void {
		this.statusListener = fn;
	}

	/** Position, size and encoding, for the host's status bar. */
	statusParts(): string[] {
		const value = this.textarea.value;
		const position = positionOf(value, this.textarea.selectionStart);
		const total = value.length === 0 ? 0 : value.split('\n').length;
		const parts = [
			`第 ${position.line} 行，第 ${position.column} 列`,
			`共 ${total} 行`,
			encodingLabel(this.decoded.encoding),
		];
		if (this.readOnly && this.decoded.canEncode) parts.push('只读');
		return parts;
	}

	/** `ownStep` is true of an input the browser says was pasted or dropped in: a step of its own, not typing going on. */
	private handleInput(event: InputEvent): void {
		if (this.composing) return;
		this.commit(false, OWN_STEP.has(event.inputType));
	}

	private syncModel(value: string): void {
		const previous = this.lastCommitted;
		const endings = mapLineEndings(previous.text, previous.endings, value);
		const next: HistoryState = {
			text: value,
			endings,
			start: this.textarea.selectionStart,
			end: this.textarea.selectionEnd,
			time: Date.now(),
		};
		this.display = value;
		this.endings = endings;
		this.lastCommitted = next;
	}

	/**
	 * `ownStep` is true of a change that is a step of its own however soon it follows the one before it — a replacement made from the
	 * find bar, a paste, a drop — where typing going on is one step with what was typed before it.
	 */
	private commit(fromComposition: boolean, ownStep = false): void {
		if (this.disposed) return;
		if (this.readOnly) {
			// Nothing is typed into what cannot be written back: were the shown text changed all the same, it is the text's again.
			this.textarea.value = this.display;
			return;
		}
		const value = this.textarea.value;
		if (value === this.display) {
			this.updateStatus();
			return;
		}
		const previous = this.lastCommitted;
		const now = Date.now();
		const nearPrevious =
			Math.abs(previous.start - this.textarea.selectionStart) < 40 &&
			now - previous.time < 500;
		if (fromComposition || ownStep || !nearPrevious) {
			this.history.push(previous);
			this.historyBytes += previous.text.length + previous.endings.length * 4;
			this.trimHistory();
		}
		this.redoStack = [];
		this.syncModel(value);
		this.revisionValue++;
		this.changed();
		this.updateStatus();
	}

	private trimHistory(): void {
		while (this.historyBytes > HISTORY_BYTE_LIMIT && this.history.length > 1) {
			const removed = this.history.shift();
			if (removed) this.historyBytes -= removed.text.length + removed.endings.length * 4;
		}
	}

	private restore(state: HistoryState): void {
		this.textarea.value = state.text;
		this.display = state.text;
		this.endings = [...state.endings];
		this.lastCommitted = state;
		try {
			this.textarea.setSelectionRange(state.start, state.end);
		} catch {
			// Selection may exceed the restored text; the browser clamps it.
		}
		this.revisionValue++;
		this.changed();
		this.updateStatus();
	}

	async undo(): Promise<void> {
		if (this.readOnly || this.disposed) return;
		await this.flushInput();
		const previous = this.history.pop();
		if (!previous) return;
		this.historyBytes -= previous.text.length + previous.endings.length * 4;
		this.redoStack.push(this.lastCommitted);
		this.restore(previous);
	}

	async redo(): Promise<void> {
		if (this.readOnly || this.disposed) return;
		await this.flushInput();
		const next = this.redoStack.pop();
		if (!next) return;
		this.history.push(this.lastCommitted);
		this.historyBytes += this.lastCommitted.text.length;
		this.restore(next);
	}

	private searchRange(direction: 'next' | 'previous'): [number, number] | null {
		const query = this.searchState.query;
		if (!query) return null;
		const value = this.textarea.value;
		const haystack = this.searchState.caseSensitive ? value : value.toLowerCase();
		const needle = this.searchState.caseSensitive ? query : query.toLowerCase();
		if (direction === 'next') {
			const index = haystack.indexOf(needle, this.textarea.selectionEnd);
			if (index >= 0) return [index, index + query.length];
			const wrapped = haystack.indexOf(needle);
			return wrapped >= 0 ? [wrapped, wrapped + query.length] : null;
		}
		const index = haystack.lastIndexOf(needle, Math.max(0, this.textarea.selectionStart - 1));
		if (index >= 0) return [index, index + query.length];
		const wrapped = haystack.lastIndexOf(needle);
		return wrapped >= 0 ? [wrapped, wrapped + query.length] : null;
	}

	private find(backwards: boolean): void {
		const range = this.searchRange(backwards ? 'previous' : 'next');
		if (!range) return;
		this.textarea.focus();
		this.textarea.setSelectionRange(range[0], range[1]);
		this.updateStatus();
		this.updateFindCount();
	}

	/** How many places match, and which of them is in view: “2 / 3”, or that nothing matches. */
	private updateFindCount(): void {
		const query = this.searchState.query;
		if (!query) {
			this.findCount.textContent = '';
			return;
		}
		const value = this.textarea.value;
		const haystack = this.searchState.caseSensitive ? value : value.toLowerCase();
		const needle = this.searchState.caseSensitive ? query : query.toLowerCase();
		let total = 0;
		let current = 0;
		let index = haystack.indexOf(needle);
		while (index >= 0) {
			total++;
			if (index <= this.textarea.selectionStart) current = total;
			index = haystack.indexOf(needle, index + needle.length);
		}
		this.findCount.textContent = total === 0 ? '无结果' : `${Math.max(1, current)} / ${total}`;
	}

	private replaceCurrent(): void {
		if (this.readOnly || this.disposed) return;
		const range = this.searchRange('next');
		if (!range || this.searchState.query.length === 0) return;
		const value = this.textarea.value;
		const next = value.slice(0, range[0]) + this.replaceInput.value + value.slice(range[1]);
		this.textarea.value = next;
		// A replacement is one step of its own, whatever was typed just before it.
		this.commit(false, true);
		this.textarea.setSelectionRange(range[0], range[0] + this.replaceInput.value.length);
		this.updateFindCount();
	}

	private replaceAll(): void {
		if (this.readOnly || this.disposed) return;
		const query = this.searchState.query;
		if (!query) return;
		const value = this.textarea.value;
		const source = this.searchState.caseSensitive ? value : value.toLowerCase();
		const needle = this.searchState.caseSensitive ? query : query.toLowerCase();
		let result = '';
		let cursor = 0;
		let index = source.indexOf(needle, cursor);
		if (index < 0) return;
		while (index >= 0) {
			result += value.slice(cursor, index) + this.replaceInput.value;
			cursor = index + query.length;
			index = source.indexOf(needle, cursor);
		}
		result += value.slice(cursor);
		this.textarea.value = result;
		// One step of its own: taking it back brings the text as it was before the whole replacement, not before the typing before that.
		this.commit(false, true);
		this.updateFindCount();
	}

	private insertText(text: string): void {
		if (this.readOnly || this.disposed) return;
		const start = this.textarea.selectionStart;
		const end = this.textarea.selectionEnd;
		const value = this.textarea.value;
		this.textarea.value = value.slice(0, start) + text + value.slice(end);
		this.textarea.setSelectionRange(start + text.length, start + text.length);
		this.commit(false);
	}

	private updateStatus(): void {
		this.statusListener?.();
	}

	async flushInput(): Promise<void> {
		if (this.readOnly) {
			// Nothing is typed into what cannot be written back; were the shown text changed all the same, it is the text's again.
			this.textarea.value = this.display;
			return;
		}
		if (this.composing) {
			await Promise.race([
				new Promise<void>((resolve) => {
					this.compositionResolve = resolve;
				}),
				new Promise<void>((resolve) => setTimeout(resolve, COMPOSITION_TIMEOUT_MS)),
			]);
		}
		if (this.textarea.value !== this.display) {
			const previous = this.lastCommitted;
			this.history.push(previous);
			this.historyBytes += previous.text.length + previous.endings.length * 4;
			this.trimHistory();
			this.syncModel(this.textarea.value);
			this.revisionValue++;
			this.changed();
			this.updateStatus();
		}
	}

	revision(): number {
		return this.revisionValue;
	}

	async serialize(): Promise<Candidate> {
		if (this.composing) throw new AppError('export-failed', '输入法组合尚未结束，暂不能导出');
		if (this.readOnly) throw new AppError('export-failed', '只读会话不能导出');
		if (this.textarea.value !== this.display) {
			this.syncModel(this.textarea.value);
			this.revisionValue++;
		}
		const fileText = joinDisplay(this.display, this.endings);
		const encoded = encodeText(fileText, this.decoded.encoding, this.decoded.bom);
		if (!encoded.ok) throw new AppError('export-failed', encoded.reason);
		const displayHash = sha256Hex(new TextEncoder().encode(this.display));
		return {
			revision: this.revisionValue,
			bytes: encoded.bytes,
			changedParts: ['text'],
			intent: [
				`text-sha256:${displayHash}`,
				`endings:${countNewlines(this.display)}`,
			],
			writeMode: this.decoded.canEncode ? 'in-place' : 'copy-only',
		};
	}

	/**
	 * What "save as" writes: a text that can be written back is copied as it
	 * is, in its own encoding; one in an encoding the runtime can only read is
	 * given as UTF-8, its line endings as they were, and only as a new file.
	 */
	async serializeCopy(): Promise<Candidate> {
		if (this.decoded.canEncode) return this.serialize();
		const bytes = new TextEncoder().encode(joinDisplay(this.display, this.endings));
		return {
			revision: this.revisionValue,
			bytes,
			changedParts: ['text'],
			intent: [
				`text-sha256:${sha256Hex(new TextEncoder().encode(this.display))}`,
				`endings:${countNewlines(this.display)}`,
				'encoding:utf-8',
			],
			writeMode: 'copy-only',
			copyNote: '当前编码只能读取，可另存 UTF-8 副本',
		};
	}

	dispose(): void {
		if (this.disposed) return;
		this.disposed = true;
		for (const { target, type, fn } of this.listeners.splice(0)) {
			target.removeEventListener(type, fn);
		}
		this.compositionResolve?.();
		while (this.root.firstChild) this.root.removeChild(this.root.firstChild);
	}

	resize(): void {
		// Layout is CSS-driven; no cached canvas or pagination to update.
	}
}
