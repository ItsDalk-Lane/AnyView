import type { Candidate, Context, EditSession, Paging } from '../core/contracts';
import { AppError } from '../core/contracts';
import { element, documentOf, clear, setText } from '../core/dom';
import { mountOffice, type OfficeKind, type OfficeMount, type OfficeWire, type PptxOptions, type WordOptions, type XlsxOptions } from './mount';
import { addWordOperations } from './docx/operations';
import { protectionLabel } from './docx/protection';
import type { WordDocument } from './docx/word';
import type { WorkbookDocument } from './xlsx/workbook';
import type { DeckDocument } from './pptx/deck';

const READY_TIMEOUT_MS = 20_000;

/** What the presentation engine answers about slides; the rest of its API is not needed here. */
type PresentationApi = {
	goToSlide(slide: number): boolean;
	readContent(): Promise<{ ok: true; slides: unknown[] } | { ok: false }>;
};

/**
 * One offline Office editor. The engine owns the document model and export;
 * this class only bridges change/export/save-request to the host session.
 * A read-only one refuses to export, undo or redo: hiding buttons is not what
 * keeps an embedded copy from changing a file.
 */
export class OfficeEditor implements EditSession {
	private readonly kind: OfficeKind;
	private readonly host: HTMLElement;
	private readonly changed: () => void;
	private readonly readOnly: boolean;
	private mount: OfficeMount | null = null;
	private readonly mountPromise: Promise<void>;
	/** Resolves when the engine has the document on screen. */
	private readonly readyPromise: Promise<void>;
	private resolveReady: () => void = () => undefined;
	private readonly statusEl: HTMLElement;
	private revisionValue = 0;
	private ready = false;
	private disposed = false;
	private exporter: (() => Promise<Uint8Array>) | null = null;
	private saveRequested: (() => void) | null = null;
	private lastError: unknown = null;
	private readonly readyTimer: number;
	private slideCount = 0;
	private slide = 1;
	private timedOut = false;
	/** Says what is wrong with the document without stopping the save, as the host shows a warning. */
	private warn: (message: string) => void = () => undefined;

	constructor(options: {
		kind: OfficeKind;
		bytes: Uint8Array;
		host: HTMLElement;
		changed: () => void;
		ctx: Context;
		readOnly?: boolean;
	}) {
		this.kind = options.kind;
		this.host = options.host;
		this.changed = options.changed;
		this.readOnly = options.readOnly ?? false;
		this.readyPromise = new Promise<void>((resolve) => {
			this.resolveReady = resolve;
		});
		const doc = documentOf(this.host);
		this.host.classList.add('anyview-office');
		this.statusEl = element(doc, 'div', { cls: 'anyview-status anyview-office-status', parent: this.host });
		this.statusEl.textContent = '正在装载离线文档引擎…';
		this.statusEl.setAttribute('aria-live', 'polite');
		const mountHost = element(doc, 'div', { cls: 'anyview-office-host', parent: this.host });
		const ctx = options.ctx;
		this.warn = (message) => ctx.warn(message);
		const wire: OfficeWire = {
			ready: () => {
				this.ready = true;
				this.statusEl.removeAttribute('data-tone');
				// A document Word protects from editing is shown as read-only, and says so; the host that did not ask for read-only is told.
				const protection = this.mount?.protection ?? null;
				if (protection) {
					setText(this.statusEl, `文档已设置编辑保护（${protectionLabel(protection)}），按只读打开`);
					if (!this.readOnly) this.warn('文档已设置编辑保护，按只读打开；要编辑请先在 Word 里解除保护');
				} else this.statusEl.textContent = '文档引擎已就绪';
				// A presentation counts as ready once its pages are counted, so the first reader sees them all.
				const done = (): void => this.resolveReady();
				if (this.kind === 'pptx') void this.countSlides().then(done, done);
				else done();
			},
			changed: () => {
				if (!this.ready || this.disposed) return;
				this.revisionValue++;
				this.changed();
			},
			save: async () => {
				this.saveRequested?.();
			},
			setExporter: (fn) => {
				this.exporter = fn;
			},
			error: (error) => {
				this.lastError = error;
				setText(this.statusEl, `文档引擎错误：${error instanceof Error ? error.message : String(error)}`);
				this.statusEl.setAttribute('data-tone', 'error');
			},
			expired: () => this.disposed,
		};
		// A Word document is told about the host it is shown in; a workbook has what the host adds on top of its own controls; a deck picks pictures from the host's files.
		const wordOptions: WordOptions | undefined = this.kind === 'docx' ? { signal: ctx.signal, author: ctx.author ?? '本地用户', extend: ({ word, tools }) => addWordOperations({ word, tools, ctx }) } : undefined;
		const xlsxOptions: XlsxOptions | undefined = this.kind === 'xlsx' ? {} : undefined;
		const pptxOptions: PptxOptions | undefined = this.kind === 'pptx' ? { pickFile: ctx.pickFile?.bind(ctx) } : undefined;
		this.mountPromise = mountOffice(options.kind, options.bytes, mountHost, this.readOnly, wire, wordOptions, xlsxOptions, pptxOptions).then((mount) => {
			this.mount = mount;
			if (this.disposed) mount.dispose();
		}).catch((error: unknown) => {
			this.lastError = error;
			setText(this.statusEl, `离线文档引擎装载失败：${error instanceof Error ? error.message : String(error)}`);
			this.statusEl.setAttribute('data-tone', 'error');
		});
		// Saving before the engine is ready must fail explicitly, never write
		// partial bytes. The view still shows the loading state.
		ctx.signal.addEventListener('abort', () => this.dispose(), { once: true });
		this.readyTimer = window.setTimeout(() => {
			if (!this.ready && !this.disposed) {
				this.timedOut = true;
				setText(this.statusEl, '文档引擎在预算内未就绪；可重试或另存恢复稿');
				this.statusEl.setAttribute('data-tone', 'error');
			}
		}, READY_TIMEOUT_MS);
	}

	/** The Word document with its operations and history, once it is mounted; nothing for the other kinds. */
	get word(): WordDocument | null {
		return this.mount?.word ?? null;
	}

	/** The workbook with its operations and history, once it is mounted; nothing for the other kinds. */
	get book(): WorkbookDocument | null {
		return this.mount?.book ?? null;
	}

	/** The deck with its operations and history, once it is mounted; nothing for the other kinds. */
	get deck(): DeckDocument | null {
		return this.mount?.deck ?? null;
	}

	/** Why nothing can be shown, once that is known; null while the engine may still come up. */
	problem(): string | null {
		if (this.ready || this.disposed) return null;
		const error = this.lastError;
		if (!error) return this.timedOut ? '文档引擎在预算内未就绪' : null;
		return error instanceof Error ? error.message : typeof error === 'string' ? error : '文档引擎出现未知错误';
	}

	setSaveRequested(fn: () => void): void {
		this.saveRequested = fn;
	}

	/**
	 * Resolves when the engine has the document on screen, or when loading
	 * failed. A disposed editor resolves too, so no caller waits forever.
	 */
	whenReady(): Promise<void> {
		return this.readyPromise;
	}

	/** The pages a reader can step through: a presentation's slides, a Word document's pages; nothing for a workbook. */
	get paging(): Paging | null {
		if (this.kind === 'pptx') {
			const count = (): number => this.slideCount;
			const current = (): number => this.slide;
			return {
				get pageCount() {
					return count();
				},
				get page() {
					return current();
				},
				goTo: (page: number) => this.goToSlide(page),
			};
		}
		if (this.kind === 'docx') {
			const word = (): WordDocument | null => this.mount?.word ?? null;
			return {
				get pageCount() {
					return word()?.pageCount() ?? 0;
				},
				get page() {
					return word()?.currentPage() ?? 0;
				},
				goTo: async (page: number) => {
					const one = word();
					if (!one) throw new AppError('engine-unavailable', '文档引擎尚未就绪');
					await one.goToPage(page);
				},
			};
		}
		return null;
	}

	private async presentation(): Promise<PresentationApi | null> {
		await this.mountPromise;
		return this.disposed || !this.mount ? null : (this.mount.api() as PresentationApi | null);
	}

	private async countSlides(): Promise<void> {
		const api = await this.presentation();
		if (!api) return;
		try {
			const content = await api.readContent();
			if (content.ok) this.slideCount = content.slides.length;
		} catch {
			// Without a count the reader simply has no page controls.
		}
	}

	private async goToSlide(page: number): Promise<void> {
		const api = await this.presentation();
		if (!api) throw new AppError('engine-unavailable', '文档引擎尚未就绪');
		if (this.slideCount === 0) await this.countSlides();
		const target = Math.max(1, Math.min(this.slideCount || 1, Math.round(page)));
		if (api.goToSlide(target)) this.slide = target;
	}

	/**
	 * Settles input under way for a save someone asked for: a workbook's open cell takes what was typed, as a spreadsheet's own save has it.
	 * A save made on its own leaves the typing as it is, and waits. The exporters of the other kinds flush the engine before serializing.
	 */
	async flushInput(settle?: boolean): Promise<void> {
		if (!settle) return;
		await this.mountPromise;
		await this.mount?.book?.settleInput();
	}

	/** True while a cell of the workbook is open to the user's typing; false for the other kinds, which have no such thing to wait for. */
	inputPending(): boolean {
		return this.mount?.inputPending?.() ?? false;
	}

	revision(): number {
		return this.revisionValue;
	}

	/**
	 * A read-only copy has nothing to save: there is no exporter to reach,
	 * whatever asks. A Word document under protection is such a copy: it is
	 * shown as read-only, and the engine would otherwise still write it back.
	 */
	private refuseReadOnly(): void {
		if (this.readOnly) throw new AppError('permission', '只读显示不能导出、撤销或重做；请在标签页中打开后编辑');
		if (this.mount?.protection) throw new AppError('permission', '文档已设置编辑保护，按只读打开，不能保存；要编辑请先在 Word 里解除保护');
	}

	async serialize(): Promise<Candidate> {
		this.refuseReadOnly();
		if (!this.ready || !this.exporter || this.disposed) {
			throw new AppError(
				'engine-unavailable',
				this.lastError instanceof Error ? `文档引擎错误：${this.lastError.message}` : '文档引擎尚未就绪',
			);
		}
			// A Word document goes out as the document makes it: paragraph ids, dates in Word's form, and what was kept for the saves.
			// What it says of its changes is one declaration with the other Office editors': the engine edited the document, and
			// the document layer rewrote the parts it names. Those parts alone are not what differs from the file — the engine's
			// own edit is not among them — so they cannot stand for the whole of it.
			if (this.kind === 'docx' && this.mount?.word) {
				const exported = await this.mount.word.export();
				if (exported.bytes.length === 0) throw new AppError('export-failed', '引擎导出了空文件');
				// What is wrong with the document is said, not mended: a table whose grid does not stand is the user's to fix.
				for (const note of exported.notes) this.warn(note);
				return {
					revision: this.revisionValue,
					bytes: new Uint8Array(exported.bytes),
					changedParts: ['document', ...exported.parts],
					writeMode: 'in-place',
				};
			}
		// A workbook goes out as the document makes it: a hidden sheet is not where it opens.
		const book = this.mount?.book ?? null;
		if (this.kind === 'xlsx' && book) {
			const bytes = await book.export();
			if (bytes.length === 0) throw new AppError('export-failed', '引擎导出了空文件');
			return { revision: this.revisionValue, bytes: new Uint8Array(bytes), changedParts: ['document'], writeMode: 'in-place' };
		}
		const bytes = await this.exporter();
		if (bytes.length === 0) throw new AppError('export-failed', '引擎导出了空文件');
		return {
			revision: this.revisionValue,
			bytes: new Uint8Array(bytes),
			changedParts: ['document'],
			writeMode: 'in-place',
		};
	}

	async undo(): Promise<void> {
		this.refuseReadOnly();
		await this.mountPromise;
		if (!this.mount) throw new AppError('engine-unavailable', '文档引擎尚未就绪');
		const before = this.revisionValue;
		await this.mount.undo();
		this.countStep(before);
	}

	async redo(): Promise<void> {
		this.refuseReadOnly();
		await this.mountPromise;
		if (!this.mount) throw new AppError('engine-unavailable', '文档引擎尚未就绪');
		const before = this.revisionValue;
		await this.mount.redo();
		this.countStep(before);
	}

	/** A step the engine reported itself already counted; the other engines report nothing, so their step is counted here. A workbook counts its own, as a document does. */
	private countStep(before: number): void {
		if (this.kind !== 'pptx') return;
		if (this.revisionValue === before) {
			this.revisionValue++;
			this.changed();
		}
	}

	dispose(): void {
		if (this.disposed) return;
		this.disposed = true;
		this.resolveReady();
		window.clearTimeout(this.readyTimer);
		void this.mountPromise.then(() => {
			this.mount?.dispose();
			this.mount = null;
		});
		clear(this.host);
		this.host.classList.remove('anyview-office');
	}

	resize(): void {}
}
