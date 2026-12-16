import type { Candidate, EditSession } from '../../core/contracts';
import { AppError } from '../../core/contracts';
import { sha256Hex } from '../../core/bytes';
import { element, documentOf, setText, toggleClass, hasClass } from '../../core/dom';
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
	private readonly status: HTMLElement;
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
	private readonly searchState = { query: '', caseSensitive: false };
	private readonly findBar: HTMLElement;
	private readonly findInput: HTMLInputElement;
	private readonly replaceInput: HTMLInputElement;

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
		const bar = element(doc, 'div', { cls: 'anyview-text-toolbar', parent: this.root });
		const wrapButton = element(doc, 'button', {
			text: '自动换行', cls: 'anyview-button', parent: bar,
		});
		wrapButton.setAttribute('aria-pressed', String(options.wrap));
		const sizeLabel = element(doc, 'label', { cls: 'anyview-inline', parent: bar });
		element(doc, 'span', { text: '字号', parent: sizeLabel });
		const size = element(doc, 'input', {
			attr: { type: 'range', min: '10', max: '24', step: '1', value: '14' },
			parent: sizeLabel,
		});
		const findButton = element(doc, 'button', {
			text: '查找替换', cls: 'anyview-button', parent: bar,
		});
		element(doc, 'span', {
			text: `${encodingLabel(options.decoded.encoding)}${this.readOnly && options.decoded.canEncode ? ' · 只读' : ''}`,
			cls: 'anyview-muted', parent: bar,
		});
		if (!options.decoded.canEncode) {
			// Said apart from the encoding, with the one way on: the copy, which is a file that can be edited.
			element(doc, 'span', {
				text: '这个编码只能读取，不能修改。可另存为 UTF-8 副本后编辑。',
				cls: 'anyview-text-readonly-note', attr: { role: 'note' }, parent: bar,
			});
			const copyButton = element(doc, 'button', {
				text: '另存为 UTF-8 副本…', cls: 'anyview-button anyview-text-copy', parent: bar,
			});
			copyButton.addEventListener('click', () => this.copyRequested?.(), { signal: options.signal });
		}

		this.findBar = element(doc, 'div', {
			cls: 'anyview-findbar anyview-hidden', parent: this.root,
		});
		this.findInput = element(doc, 'input', {
			attr: { type: 'search', placeholder: '查找' }, parent: this.findBar,
		});
		const caseLabel = element(doc, 'label', { cls: 'anyview-inline', parent: this.findBar });
		const caseBox = element(doc, 'input', {
			attr: { type: 'checkbox' }, parent: caseLabel,
		});
		element(doc, 'span', { text: '区分大小写', parent: caseLabel });
		this.replaceInput = element(doc, 'input', {
			attr: { type: 'text', placeholder: '替换为' }, parent: this.findBar,
		});
		const findPrev = element(doc, 'button', {
			text: '上一个', cls: 'anyview-button', parent: this.findBar,
		});
		const findNext = element(doc, 'button', {
			text: '下一个', cls: 'anyview-button', parent: this.findBar,
		});
		const replaceOne = element(doc, 'button', {
			text: '替换当前', cls: 'anyview-button', parent: this.findBar,
		});
		const replaceAll = element(doc, 'button', {
			text: '全部替换', cls: 'anyview-button', parent: this.findBar,
		});
		const closeFind = element(doc, 'button', {
			text: '关闭', cls: 'anyview-button', parent: this.findBar,
		});
		// Finding is reading; replacing is not allowed of what cannot be written back.
		for (const control of [this.replaceInput, replaceOne, replaceAll]) control.disabled = this.readOnly;

		this.textarea = element(doc, 'textarea', { cls: 'anyview-text-area', parent: this.root });
		this.textarea.value = this.display;
		this.textarea.readOnly = this.readOnly;
		this.textarea.spellcheck = !this.code;
		this.textarea.autocapitalize = 'off';
		this.textarea.setAttribute('autocorrect', 'off');
		this.textarea.setAttribute('aria-label', '文本内容');
		if (this.code) this.textarea.classList.add('anyview-code-font');
		this.setFontSize(14);
		this.setWrap(options.wrap);

		this.status = element(doc, 'div', {
			cls: 'anyview-status anyview-text-status', parent: this.root,
		});
		this.status.setAttribute('aria-live', 'polite');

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
			if ((keyboard.metaKey || keyboard.ctrlKey) && !keyboard.altKey) {
				const key = keyboard.key.toLowerCase();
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
				}
			}
			if (this.code && keyboard.key === 'Tab' && !keyboard.ctrlKey && !keyboard.metaKey) {
				keyboard.preventDefault();
				this.insertText('\t');
			}
		}, signal);
		on(wrapButton, 'click', () => {
			const next = !this.textarea.classList.contains('anyview-wrap');
			this.setWrap(next);
			wrapButton.setAttribute('aria-pressed', String(next));
		}, signal);
		on(size, 'input', () => {
			this.setFontSize(Number(size.value));
		}, signal);
		on(findButton, 'click', () => {
			toggleClass(this.findBar, 'anyview-hidden', !hasClass(this.findBar, 'anyview-hidden'));
			if (!hasClass(this.findBar, 'anyview-hidden')) this.findInput.focus();
		}, signal);
		on(closeFind, 'click', () => this.findBar.classList.add('anyview-hidden'), signal);
		on(this.findInput, 'input', () => {
			this.searchState.query = this.findInput.value;
		}, signal);
		on(caseBox, 'change', () => {
			this.searchState.caseSensitive = caseBox.checked;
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

		this.updateStatus();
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

	private setFontSize(size: number): void {
		this.textarea.style.fontSize = `${size}px`;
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
		const value = this.textarea.value;
		const position = positionOf(value, this.textarea.selectionStart);
		const total = value.length === 0 ? 0 : value.split('\n').length;
		setText(
			this.status,
			`第 ${position.line} 行，第 ${position.column} 列 · 共 ${total} 行 · ${encodingLabel(this.decoded.encoding)}${this.readOnly && this.decoded.canEncode ? ' · 只读' : ''}`,
		);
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
		this.findBar.remove();
		this.textarea.remove();
		this.status.remove();
		while (this.root.firstChild) this.root.removeChild(this.root.firstChild);
	}

	resize(): void {
		// Layout is CSS-driven; no cached canvas or pagination to update.
	}
}
