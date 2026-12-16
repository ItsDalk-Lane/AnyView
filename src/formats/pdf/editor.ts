/**
 * One PDF editing session. The document lives in the shared high-level engine;
 * the viewer and its layers are built here, and this class bridges change,
 * export, undo and redo to the host's document session. Saving itself is
 * never done here: the host's coordinator asks for a candidate and verifies it.
 *
 * An encrypted file asks for its opening password when the view opens. The
 * password is handed to the document session, which keeps it in memory for
 * this view only; it is not stored, logged or put into a candidate.
 */
import type { Candidate, Context, EditSession, Paging } from '../../core/contracts';
import { AppError } from '../../core/contracts';
import { clear, documentOf, element, setText } from '../../core/dom';
import { attachPdfCandidateContext } from './candidate-context';
import { createPdfContentBackend, type PdfContentBackend } from './content-editor';
import { installContent, type ContentLayer } from './content';
import { PdfDocumentSession } from './document';
import { bootFailure, pdfEngine } from './engine';
import { installForms, type FormLayer } from './forms';
import { installAnnotations, type AnnotationLayer } from './annotations';
import { installPages, type PageLayer } from './pages';
import { askDialog, confirmDialog } from './dialog';
import type { PdfViewerServices } from './viewer';
import { PdfViewer } from './viewer';

const INTENT_LABELS: Record<string, string> = {
	annotate: '批注',
	forms: '表单',
	pages: '页面整理',
	content: '原内容修改',
};
/** Wrong passwords are asked again this many times before the view gives up. */
const SECRET_ATTEMPTS = 3;

export type PdfEditorOptions = {
	bytes: Uint8Array;
	/** The file's path in the vault. */
	path: string;
	host: HTMLElement;
	ctx: Context;
	changed: () => void;
	readOnly?: boolean;
	/** Replaces the dialogs and file services; a test supplies automatic answers. */
	services?: Partial<PdfViewerServices>;
	/** The low-level page-content backend; a test may run it in this thread. */
	backend?: PdfContentBackend;
};

export class PdfEditor implements EditSession {
	private readonly host: HTMLElement;
	private readonly ctx: Context;
	private readonly changedCallback: () => void;
	private readonly readOnly: boolean;
	private readonly abort = new AbortController();
	private readonly statusEl: HTMLElement;
	private readonly readyPromise: Promise<void>;
	private session: PdfDocumentSession | null = null;
	private viewer: PdfViewer | null = null;
	private forms: FormLayer | null = null;
	private annotations: AnnotationLayer | null = null;
	private pages: PageLayer | null = null;
	private content: ContentLayer | null = null;
	private backend: PdfContentBackend | null = null;
	private revisionValue = 0;
	private ready = false;
	private disposed = false;
	private failure: unknown = null;

	constructor(private readonly options: PdfEditorOptions) {
		this.host = options.host;
		this.ctx = options.ctx;
		this.changedCallback = options.changed;
		this.readOnly = options.readOnly ?? false;
		const doc = documentOf(this.host);
		this.host.classList.add('anyview-pdf-editor');
		this.statusEl = element(doc, 'div', { cls: 'anyview-status anyview-pdf-status', attr: { 'aria-live': 'polite' }, parent: this.host });
		setText(this.statusEl, '正在装载 PDF 引擎…');
		this.statusEl.setAttribute('data-tone', 'busy');
		options.ctx.signal.addEventListener('abort', () => this.dispose(), { once: true });
		this.readyPromise = this.open().catch((error: unknown) => {
			this.failure = error;
			if (this.disposed) return;
			const message = error instanceof Error ? error.message : String(error);
			// An engine that did not come up is said apart from a file that did not open: the first is not this file's doing.
			const said = error instanceof AppError && error.code === 'engine-unavailable' ? `PDF 引擎启动失败：${message}` : `这份 PDF 无法打开：${message}`;
			setText(this.statusEl, said);
			this.statusEl.setAttribute('data-tone', 'error');
		});
	}

	/** Resolves when the document is on screen or has failed to open. */
	whenReady(): Promise<void> {
		return this.readyPromise;
	}

	failureOf(): unknown {
		return this.failure;
	}

	/** The document's pages, which a reader can step through; there are none until the document is open. */
	get paging(): Paging | null {
		const viewer = this.viewer;
		if (!viewer) return null;
		return {
			get pageCount() {
				return viewer.pages.length;
			},
			get page() {
				return viewer.currentPage + 1;
			},
			goTo: async (page: number) => {
				viewer.goToPage(page - 1);
			},
		};
	}

	problem(): string | null {
		const failure = this.failure;
		if (!failure) return null;
		return failure instanceof Error ? failure.message : typeof failure === 'string' ? failure : '打开文档时出现未知错误';
	}

	/** The reading surface, once the document is on screen. */
	viewerOf(): PdfViewer | null {
		return this.viewer;
	}

	private async open(): Promise<void> {
		let engine;
		try {
			engine = await pdfEngine();
		} catch (error) {
			// Nothing of this file is at stake, and the next file would fail the same way: said as what it is.
			throw bootFailure(error);
		}
		const bytes = this.options.bytes;
		let session: PdfDocumentSession;
		try {
			session = await PdfDocumentSession.open(engine, bytes);
		} catch (error) {
			throw error instanceof AppError
				? error
				: new AppError('format-mismatch', `这份 PDF 无法打开（文件损坏或格式不符）：${error instanceof Error ? error.message : String(error)}`, error);
		}
		this.session = session;
		if (session.capabilities.requiresPassword) {
			let opened = false;
			for (let attempt = 0; attempt < SECRET_ATTEMPTS && !opened; attempt++) {
				const secret = await this.askSecret(attempt > 0);
				if (secret === null) break;
				opened = await session.unlock(secret);
			}
			if (!opened) {
				await session.close();
				this.session = null;
				throw new AppError('encrypted', '这份 PDF 需要打开密码，没有密码无法查看');
			}
		}
		if (this.disposed || this.abort.signal.aborted) {
			await session.close();
			return;
		}
		if (session.capabilities.signed) {
			this.ctx.warn('这份 PDF 带有数字签名。编辑后只能另存副本：覆盖保存会使签名失效。');
		}
		// What the file's permissions do not allow is said, not only had its controls quietly disabled.
		const caps = session.capabilities;
		const denied = [
			[!caps.canAnnotate, '批注与修改内容'],
			[!caps.canFillForms, '填写表单'],
			[!caps.canAssemble, '整理页面'],
		]
			.filter(([no]) => no)
			.map(([, what]) => what as string);
		if (denied.length > 0) this.ctx.warn(`这份 PDF 带权限限制，不允许${denied.join('、')}：相应操作不可用，原件不会被改动。`);
		const services: PdfViewerServices = {
			ask: (request) => askDialog(this.host, request),
			confirm: (request) => confirmDialog(this.host, request),
			...(this.ctx.pickFile ? { pickFile: (extensions, title) => this.ctx.pickFile!({ extensions, title }) } : {}),
			...(this.ctx.createFile ? { createFile: (path, data) => this.ctx.createFile!(path, data) } : {}),
			...this.options.services,
		};
		this.backend = this.options.backend ?? createPdfContentBackend();
		const viewer = new PdfViewer({
			host: this.host,
			session,
			readOnly: this.readOnly,
			mobile: this.ctx.resourceHost?.mobile ?? false,
			signal: this.abort.signal,
			services,
			filePath: this.options.path,
			changed: (intent) => this.noteChange(intent),
			warn: (message) => {
				setText(this.statusEl, message);
				this.statusEl.setAttribute('data-tone', 'warning');
			},
		});
		this.viewer = viewer;
		this.annotations = installAnnotations(viewer);
		this.pages = installPages(viewer);
		this.forms = installForms(viewer);
		this.content = installContent(viewer, {
			backend: this.backend,
			prepare: async () => {
				await viewer.whenIdle();
				await this.forms?.flush();
			},
		});
		// The document counts as open once its pages are known and the first of them is on screen.
		await this.settled(viewer);
		this.ready = true;
		// What was said of the loading is taken back: the line is for what is wrong, and nothing is.
		setText(this.statusEl, '');
		this.statusEl.removeAttribute('data-tone');
	}

	/** Resolves when the viewer has nothing in hand, or earlier if the editor is disposed while it waits. */
	private async settled(viewer: PdfViewer): Promise<void> {
		const signal = this.abort.signal;
		if (signal.aborted) return;
		let endWait: () => void = () => undefined;
		const aborted = new Promise<void>((resolve) => {
			endWait = () => resolve();
			signal.addEventListener('abort', endWait, { once: true });
		});
		try {
			await Promise.race([viewer.whenIdle(), aborted]);
		} finally {
			signal.removeEventListener('abort', endWait);
		}
	}

	/** Asks for the file's opening password; null when the user gives up. */
	private askSecret(retry: boolean): Promise<string | null> {
		const doc = documentOf(this.host);
		this.host.querySelector('.anyview-pdf-lock')?.remove();
		const panel = element(doc, 'form', { cls: 'anyview-pdf-lock', parent: this.host });
		setText(element(doc, 'label', { cls: 'anyview-pdf-lock-label', parent: panel }), retry ? '密码不正确，请重新输入打开密码：' : '这份 PDF 需要打开密码：');
		const input = element(doc, 'input', {
			cls: 'anyview-pdf-lock-input',
			attr: { type: 'password', autocomplete: 'off', 'aria-label': '打开密码' },
			parent: panel,
		});
		return new Promise((resolve) => {
			let done = false;
			const finish = (secret: string | null): void => {
				if (done) return;
				done = true;
				input.value = '';
				panel.remove();
				resolve(secret);
			};
			panel.addEventListener('submit', (event) => {
				event.preventDefault();
				finish(input.value);
			});
			const cancel = element(doc, 'button', { text: '取消', cls: 'anyview-button', attr: { type: 'button' }, parent: panel });
			cancel.addEventListener('click', () => finish(null));
			this.abort.signal.addEventListener('abort', () => finish(null), { once: true });
			window.setTimeout(() => input.focus(), 0);
		});
	}

	private noteChange(_intent: string): void {
		this.revisionValue++;
		this.changedCallback();
	}

	flushInput(): Promise<void> {
		const viewer = this.viewer;
		if (!viewer) return Promise.resolve();
		// Whatever is still being typed is written before anything is exported.
		return (async () => {
			await viewer.whenIdle();
			await this.forms?.flush();
			await viewer.whenIdle();
		})();
	}

	revision(): number {
		return this.session?.revision() ?? this.revisionValue;
	}

	async serialize(): Promise<Candidate> {
		const session = this.session;
		if (!this.ready || !session || this.disposed) {
			throw new AppError(
				'engine-unavailable',
				this.failure instanceof Error ? `PDF 引擎错误：${this.failure.message}` : 'PDF 引擎尚未就绪',
			);
		}
		await this.flushInput();
		const missing = this.forms?.emptyRequired() ?? [];
		if (missing.length > 0) this.ctx.warn(`必填字段尚未填写：${missing.join('、')}`);
		const intents = session.intent();
		const parts = [...intents];
		if (intents.includes('content')) parts.push(`content:${session.contentPages().join(',')}`);
		const bytes = await session.download();
		if (bytes.length === 0) throw new AppError('export-failed', '引擎导出了空文件');
		const candidate: Candidate = {
			revision: this.revision(),
			bytes,
		changedParts: parts,
		// A signed original says first why what was made of it can only be a copy, then what was done to it.
		intent: [
			...(session.capabilities.signed ? ['原件带数字签名，覆盖保存会使签名失效'] : []),
			...intents.map((intent) => INTENT_LABELS[intent] ?? intent),
		],
		writeMode: session.capabilities.signed ? 'copy-only' : 'in-place',
		};
		attachPdfCandidateContext(candidate, { secret: session.openingSecret() });
		return candidate;
	}

	async undo(): Promise<void> {
		await this.readyPromise;
		if (!this.session) throw new AppError('engine-unavailable', 'PDF 文档尚未就绪');
		if (await this.session.undo()) this.noteChange('undo');
	}

	async redo(): Promise<void> {
		await this.readyPromise;
		if (!this.session) throw new AppError('engine-unavailable', 'PDF 文档尚未就绪');
		if (await this.session.redo()) this.noteChange('redo');
	}

	resize(): void {
		// The viewer follows its own size.
	}

	dispose(): void {
		if (this.disposed) return;
		this.disposed = true;
		this.ready = false;
		this.abort.abort();
		const session = this.session;
		const backend = this.backend;
		this.session = null;
		this.backend = null;
		this.content?.dispose();
		this.forms?.dispose();
		this.pages?.dispose();
		this.annotations?.dispose();
		this.viewer?.dispose();
		this.viewer = null;
		backend?.dispose();
		clear(this.host);
		this.host.classList.remove('anyview-pdf-editor');
		if (session) void session.close().catch(() => undefined);
	}
}
