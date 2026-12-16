/**
 * One read-only embedding of a file at one place in a note. The container
 * owns the shell (title, page controls, the way into a tab, loading and
 * failure states) and the lifetime of the display it asks an engine for. It
 * has no way to write: the engine gets a context without file picking or
 * creation, and the only action offered is opening the file in its own tab.
 */
import type { Context, Display, Format, Handler, ResourceHost } from '../core/contracts';
import { isReadOnlyFormat } from '../core/formats';
import { AppError } from '../core/contracts';
import { clear, element, setText } from '../core/dom';
import type { EmbedSize, EmbedTarget } from './links';

/** A file as last saved. Its bytes are never changed, so embeds may share them. */
export type EmbedFile = { path: string; bytes: Uint8Array; hash: string };

/** Where a display was when it was released, so it opens there again. */
export type EmbedPosition = { page: number; scrollTop: number[] };

/** What an embedding needs from the application. None of it can write a file. */
export type EmbedServices = {
	/** The newest saved bytes of a vault file, or null when there is no such file. */
	read(path: string): Promise<EmbedFile | null>;
	/** The engine that shows a format read-only. */
	handler(format: Format): Handler;
	/** Opens the file in a tab of its own, at a page when it has one. */
	open(path: string, page?: number): void;
	/** What an HTML page may load: local static assets, and remote ones only when the user allows. */
	resourceHost?: ResourceHost;
	mobile: boolean;
	/** The height of an embedding whose note gives none; the user's setting, 420 when there is none. */
	defaultHeight?: number;
};

/** Runs heavy work a few at a time; a task waits for its turn. */
export type EmbedScheduler = { run<T>(task: () => Promise<T>): Promise<T> };

export type EmbedState = 'idle' | 'loading' | 'ready' | 'failed' | 'missing';

/** Heights of an embedding when its note gives none, in CSS pixels. */
export const EMBED_HEIGHT = { desktop: 420, mobile: 300 } as const;
/** How many heavy files are opened at once; the rest wait their turn. */
export const EMBED_PARALLEL = { desktop: 2, mobile: 1 } as const;
/** A size the note asks for is brought inside these ranges. */
const HEIGHT_RANGE: readonly [number, number] = [120, 1200];
const WIDTH_RANGE: readonly [number, number] = [240, 1600];
/** How long a display may take to become ready before the embedding says it failed. */
const READY_BUDGET_MS = 30_000;

/** Formats whose opening does real decoding work; the others start at once. */
export function isHeavy(format: Format): boolean {
	return format === 'html' || format === 'docx' || format === 'xlsx' || format === 'pptx' || format === 'pdf';
}

/** A size for display: inside the allowed ranges, with the default where the note asked for none. */
export function displaySize(
	size: EmbedSize | undefined,
	mobile: boolean,
	defaults: { height?: number; mobileHeight?: number } = {},
): { width?: number; height: number } {
	const within = (value: number | undefined, range: readonly [number, number], fallback: number): number =>
		value === undefined ? fallback : Math.min(range[1], Math.max(range[0], value));
	const asked = defaults.height ?? EMBED_HEIGHT.desktop;
	return {
		width: size?.width === undefined ? undefined : within(size.width, WIDTH_RANGE, WIDTH_RANGE[1]),
		height: within(
			size?.height,
			HEIGHT_RANGE,
			mobile ? (defaults.mobileHeight ?? EMBED_HEIGHT.mobile) : (within(asked, HEIGHT_RANGE, EMBED_HEIGHT.desktop)),
		),
	};
}

function messageOf(error: unknown): string {
	return error instanceof Error ? error.message : String(error);
}

/** Waits for a display to be ready, but not past the budget: a display that never comes up is reported, not waited for. */
function settled(view: Window | null, display: Display): Promise<void> {
	if (!display.whenReady) return Promise.resolve();
	return new Promise((resolve) => {
		let timer: number | undefined;
		const finish = (): void => {
			if (timer !== undefined) view?.clearTimeout(timer);
			resolve();
		};
		timer = view?.setTimeout(finish, READY_BUDGET_MS);
		display.whenReady!().then(finish, finish);
	});
}

/** What can scroll inside the display, the body first, in page order. */
function scrollables(root: HTMLElement): HTMLElement[] {
	return [root, ...Array.from(root.querySelectorAll<HTMLElement>('*'))]
		.filter((node) => node.scrollHeight > node.clientHeight + 1);
}

export class EmbedContainer {
	readonly el: HTMLElement;
	private readonly view: Window | null;
	private readonly titleEl: HTMLElement;
	private readonly pager: HTMLElement;
	private readonly pageLabel: HTMLElement;
	private readonly previous: HTMLButtonElement;
	private readonly next: HTMLButtonElement;
	private readonly play: HTMLButtonElement;
	private readonly body: HTMLElement;
	private readonly statusEl: HTMLElement;
	private readonly messageEl: HTMLElement;
	private readonly retry: HTMLButtonElement;
	private display: Display | null = null;
	/** The signal of the display now shown; aborting it ends whatever the engine is still doing. */
	private abort: AbortController | null = null;
	/** Raised by every start, so a result that arrives late is recognised as old. */
	private generation = 0;
	private near = false;
	private state: EmbedState = 'idle';
	private failure = '';
	/** The saved version on screen; a refresh that brings the same one changes nothing. */
	private shownHash: string | null = null;
	private readonly warnings: string[] = [];
	private position: EmbedPosition = { page: 1, scrollTop: [] };
	private playing = false;
	private disposed = false;
	private target: EmbedTarget;
	private readonly services: EmbedServices;
	private readonly scheduler: EmbedScheduler;

	constructor(options: {
		target: EmbedTarget;
		services: EmbedServices;
		scheduler: EmbedScheduler;
		doc: Document;
		lifetime: AbortSignal;
	}) {
		this.target = options.target;
		this.services = options.services;
		this.scheduler = options.scheduler;
		const { doc } = options;
		this.view = doc.defaultView;
		this.el = element(doc, 'div', {
			cls: 'anyview-embed',
			attr: {
				role: 'figure',
				'aria-label': options.target.title,
				'data-anyview-format': options.target.format,
				'data-anyview-path': options.target.path,
				'data-anyview-state': 'idle',
			},
		});
		const bar = element(doc, 'div', { cls: 'anyview-embed-bar', parent: this.el });
		this.titleEl = element(doc, 'span', { cls: 'anyview-embed-title', text: options.target.title, parent: bar });
		this.titleEl.title = options.target.path;
		this.pager = element(doc, 'span', { cls: 'anyview-embed-pager', parent: bar });
		this.pager.hidden = true;
		this.previous = this.button(this.pager, '‹', '上一页');
		this.pageLabel = element(doc, 'span', { cls: 'anyview-embed-page', parent: this.pager });
		this.next = this.button(this.pager, '›', '下一页');
		this.play = this.button(bar, '播放', '只读播放：用左右方向键翻页，Esc 退出');
		this.play.hidden = true;
		const open = element(doc, 'button', {
			text: isReadOnlyFormat(options.target.format) ? '在标签页打开' : '在标签页编辑',
			cls: 'anyview-embed-open',
			attr: { type: 'button' },
			parent: bar,
		});
		this.body = element(doc, 'div', { cls: 'anyview-embed-body', parent: this.el });
		this.statusEl = element(doc, 'div', { cls: 'anyview-embed-status', attr: { 'aria-live': 'polite' }, parent: this.el });
		this.statusEl.hidden = true;
		// The message has an element of its own, so writing it never takes the retry button with it.
		this.messageEl = element(doc, 'span', { cls: 'anyview-embed-message', parent: this.statusEl });
		this.retry = element(doc, 'button', {
			text: '重试',
			cls: 'anyview-embed-retry',
			attr: { type: 'button' },
			parent: this.statusEl,
		});
		this.applySize(options.target.size, options.services.mobile, options.services.defaultHeight);

		// Everything the shell listens to ends with the note section that owns the embedding.
		const signal = options.lifetime;
		this.previous.addEventListener('click', () => void this.step(-1), { signal });
		this.next.addEventListener('click', () => void this.step(1), { signal });
		this.play.addEventListener('click', () => this.togglePlay(), { signal });
		this.retry.addEventListener('click', () => void this.show(), { signal });
		open.addEventListener('click', () => options.services.open(this.target.path, this.where().page), { signal });
		this.el.addEventListener('keydown', (event) => {
			if (!this.playing) return;
			if (event.key === 'ArrowRight') void this.step(1);
			else if (event.key === 'ArrowLeft') void this.step(-1);
			else if (event.key === 'Escape') this.togglePlay();
			else return;
			event.preventDefault();
			event.stopPropagation();
		}, { signal });
		signal.addEventListener('abort', () => this.dispose(), { once: true });
	}

	private button(parent: HTMLElement, text: string, hint: string): HTMLButtonElement {
		return element(this.el.ownerDocument, 'button', {
			text,
			cls: 'anyview-embed-page-button',
			attr: { type: 'button', 'aria-label': hint, title: hint },
			parent,
		});
	}

	/** The size the note asks for, kept as variables so the stylesheet does the layout. */
	private applySize(size: EmbedSize | undefined, mobile: boolean, defaultHeight?: number): void {
		const shown = displaySize(size, mobile, { height: defaultHeight });
		this.el.style.setProperty('--anyview-embed-height', `${shown.height}px`);
		this.el.classList.toggle('is-sized', shown.width !== undefined);
		if (shown.width === undefined) this.el.style.removeProperty('--anyview-embed-width');
		else this.el.style.setProperty('--anyview-embed-width', `${shown.width}px`);
	}

	/** The name assistive technology announces the embedding by. */
	setLabel(label: string): void {
		this.el.setAttribute('aria-label', label);
	}

	get current(): EmbedState {
		return this.state;
	}

	get path(): string {
		return this.target.path;
	}

	get pageCount(): number {
		return this.display?.paging?.pageCount ?? 0;
	}

	/** Where the display is now; each embedding keeps its own. */
	where(): EmbedPosition {
		const paging = this.display?.paging;
		return {
			page: paging && paging.page > 0 ? paging.page : this.position.page,
			scrollTop: this.display ? scrollables(this.body).map((node) => node.scrollTop) : [...this.position.scrollTop],
		};
	}

	/**
	 * Brings the file on screen, unless the embedding is out of view or already
	 * shown. A file that was missing is asked for again each time; a display
	 * that failed waits for the reader to ask again.
	 */
	enter(): Promise<void> {
		this.near = true;
		if (this.state === 'ready' || this.state === 'loading' || this.state === 'failed') return Promise.resolve();
		return this.show();
	}

	/** The embedding went out of view: its heavy resources go, where it was stays. */
	leave(): void {
		this.near = false;
		if (this.state === 'idle') return;
		this.remember();
		this.retire();
		this.setState('idle');
	}

	/** Shows the newest saved version of the file. */
	refresh(): Promise<void> {
		if (!this.near || this.disposed) return Promise.resolve();
		return this.show();
	}

	/** The file now lives at another path; the embedding follows it. */
	relocate(path: string): void {
		const title = path.slice(path.lastIndexOf('/') + 1);
		// A title that was the file's own name follows the file; a title the note gave stays.
		const wasName = this.target.title === this.target.path.slice(this.target.path.lastIndexOf('/') + 1);
		this.target = { ...this.target, path, title: wasName ? title : this.target.title };
		this.shownHash = null;
		setText(this.titleEl, this.target.title);
		this.titleEl.title = path;
		this.el.setAttribute('data-anyview-path', path);
		if (this.near) void this.show();
	}

	/** The file is gone. */
	gone(message: string): void {
		this.shownHash = null;
		this.remember();
		this.retire();
		this.fail('missing', message);
	}

	resize(): void {
		this.display?.resize();
	}

	/** Read-only playback: the arrow keys turn pages until Esc ends it. */
	togglePlay(): void {
		if (!this.display?.paging) return;
		this.playing = !this.playing;
		this.el.classList.toggle('is-playing', this.playing);
		setText(this.play, this.playing ? '退出播放' : '播放');
		if (this.playing) {
			this.el.setAttribute('tabindex', '0');
			this.el.focus();
		} else {
			this.el.removeAttribute('tabindex');
		}
	}

	dispose(): void {
		if (this.disposed) return;
		this.disposed = true;
		this.generation++;
		this.retire();
		this.el.remove();
	}

	private async show(): Promise<void> {
		if (this.disposed) return;
		const generation = ++this.generation;
		this.remember();
		const title = this.target.title;
		const path = this.target.path;
		let abort: AbortController | null = null;
		try {
			// While the file is read the last display stays on screen, so a refresh that changes nothing does not flicker.
			if (!this.display) {
				this.retry.hidden = true;
				this.setState('loading');
				setText(this.messageEl, `正在读取 ${title}…`);
				this.statusEl.hidden = false;
				this.statusEl.removeAttribute('data-tone');
			}
			const file = await this.services.read(path);
			if (generation !== this.generation) return;
			if (!file) {
				this.retire();
				this.fail('missing', `找不到文件：${path}`);
				return;
			}
			// The same saved version needs no new display: the reader keeps their page and their place.
			if (file.hash === this.shownHash && this.display) return;
			abort = new AbortController();
			this.retire();
			this.abort = abort;
			this.warnings.length = 0;
			this.retry.hidden = true;
			this.statusEl.removeAttribute('data-tone');
			setText(this.messageEl, `正在显示 ${title}…`);
			this.statusEl.hidden = false;
			const display = await this.mount(file, abort.signal, generation);
			if (generation !== this.generation) {
				display.dispose();
				return;
			}
			this.display = display;
			this.setState('loading');
			await settled(this.view, display);
			if (generation !== this.generation || this.display !== display) return;
			const problem = display.problem?.() ?? null;
			if (problem) {
				this.retire();
				this.fail('failed', `无法显示 ${title}：${problem}`);
				return;
			}
			this.shownHash = file.hash;
			this.updatePager();
			await this.resume(display);
			if (generation !== this.generation || this.display !== display) return;
			this.statusEl.hidden = this.warnings.length === 0;
			this.setState('ready');
		} catch (error) {
			// A failure of a turn that was replaced on the way is not this embedding's news.
			if (generation !== this.generation || abort?.signal.aborted) return;
			this.retire();
			this.fail('failed', `无法显示 ${title}：${messageOf(error)}`);
		}
	}

	/** Asks the engine for a read-only display; heavy formats wait for their turn. */
	private mount(file: EmbedFile, signal: AbortSignal, generation: number): Promise<Display> {
		const handler = this.services.handler(this.target.format);
		const services = this.services;
		const context: Context = {
			host: this.body,
			signal,
			warn: (message) => this.warn(message),
			...(services.resourceHost ? { resourceHost: services.resourceHost } : {}),
		};
		const snapshot = { id: `embed:${file.hash}`, path: file.path, format: this.target.format, bytes: file.bytes, hash: file.hash };
		const open = async (): Promise<Display> => {
			// An embedding that moved on while it waited takes nothing from this turn.
			if (generation !== this.generation || signal.aborted) throw new AppError('cancelled', '显示已取消');
			const display = await handler.preview(snapshot, context, 'embed');
			if (generation !== this.generation || signal.aborted) {
				display.dispose();
				throw new AppError('cancelled', '显示已取消');
			}
			return display;
		};
		return isHeavy(this.target.format) ? this.scheduler.run(open) : open();
	}

	/** Puts a new display where the last one was; a page past the end lands on the last page. */
	private async resume(display: Display): Promise<void> {
		const paging = display.paging;
		if (paging && paging.pageCount > 0) {
			const page = Math.max(1, Math.min(this.position.page, paging.pageCount));
			this.position.page = page;
		if (page !== paging.page) await paging.goTo(page).catch((error: unknown) => this.warn(messageOf(error)));
		// The label and the buttons tell of the page the display came to, not the one it opened on.
		this.position.page = paging.page;
		this.updatePager();
	}
		// A display may not have its size yet, so the offsets are applied again once it has.
		const offsets = this.position.scrollTop;
		this.restore(offsets);
		this.view?.requestAnimationFrame(() => {
			if (this.display === display) this.restore(offsets);
		});
	}

	private restore(offsets: readonly number[]): void {
		for (const [index, node] of scrollables(this.body).entries()) {
			const offset = offsets[index];
			if (offset !== undefined) node.scrollTop = offset;
		}
	}

	/** Keeps where the display is before it goes. */
	private remember(): void {
		if (!this.display) return;
		const paging = this.display.paging;
		if (paging && paging.page > 0) this.position.page = paging.page;
		this.position.scrollTop = scrollables(this.body).map((node) => node.scrollTop);
	}

	/** Ends the engine's work and takes the display off screen. */
	private retire(): void {
		this.abort?.abort();
		this.abort = null;
		this.release();
	}

	private release(): void {
		const display = this.display;
		this.display = null;
		if (this.playing) this.togglePlay();
		this.pager.hidden = true;
		this.play.hidden = true;
		if (display) display.dispose();
		clear(this.body);
	}

	private updatePager(): void {
		const paging = this.display?.paging;
		if (!paging || paging.pageCount <= 0) {
			this.pager.hidden = true;
			this.play.hidden = true;
			return;
		}
		this.pager.hidden = false;
		this.play.hidden = false;
		setText(this.pageLabel, `${paging.page} / ${paging.pageCount}`);
		this.previous.disabled = paging.page <= 1;
		this.next.disabled = paging.page >= paging.pageCount;
	}

	private async step(delta: number): Promise<void> {
		const paging = this.display?.paging;
		if (!paging) return;
		await paging.goTo(paging.page + delta).catch((error: unknown) => this.warn(messageOf(error)));
		this.position.page = paging.page;
		this.updatePager();
	}

	private warn(message: string): void {
		if (this.warnings.includes(message)) return;
		this.warnings.push(message);
		this.statusEl.hidden = false;
		this.statusEl.setAttribute('data-tone', 'warning');
		const more = this.warnings.length > 1 ? `（另有 ${this.warnings.length - 1} 条提示）` : '';
		setText(this.messageEl, `${message}${more}`);
	}

	private fail(state: 'missing' | 'failed', message: string): void {
		this.failure = message;
		this.statusEl.hidden = false;
		this.retry.hidden = false;
		this.statusEl.setAttribute('data-tone', state === 'missing' ? 'warning' : 'error');
		setText(this.messageEl, state === 'missing' ? `${message}。文件出现后可重试。` : message);
		this.setState(state);
	}

	private setState(state: EmbedState): void {
		this.state = state;
		this.el.setAttribute('data-anyview-state', state);
	}
}
