/**
 * The PDF reading surface: pages, scrolling, zoom, view rotation, search and
 * text selection. Annotation tools, form fields, page management and original
 * content editing plug into it from their own modules.
 *
 * Page pictures are drawn with annotations but without form fields: the form
 * layer paints the fields itself, so nothing is ever drawn twice. Marks made
 * in the picture are only overlaid with transparent hit areas.
 *
 * Every position the modules exchange is in the engine's page space: points
 * from the visible page's top-left, y down, 1/72 inch, whatever the page's
 * own turn or the view's turn. The conversion to and from the picture's
 * pixels goes through one transform per page, so a turned page needs no
 * special cases anywhere else.
 */
import type {
	Annotation,
	DocumentOutline,
	PageRef,
	PageRenderTransform,
	PdfRotation,
	PdfTextSegment,
	SearchMatch,
	TextLayout,
	TextRange,
} from '@embedpdf/engine/portable';
import { pageTransform } from '@embedpdf/engine/portable';
import { AppError } from '../../core/contracts';
import { clear, documentOf, element, setText } from '../../core/dom';
import type { DialogRequest, DialogValues } from './dialog';
import type { PdfDocumentSession, PdfPageEntry } from './document';
import type { PageBox, PagePoint, PageQuad, PdfAnnotationList, PdfChangeOp, PdfFormSnapshot } from './types';

export type PdfTool =
	| 'select'
	| 'highlight'
	| 'underline'
	| 'strikeout'
	| 'squiggly'
	| 'note'
	| 'freetext'
	| 'ink'
	| 'square'
	| 'line'
	| 'field'
	| 'content';
export type PdfZoomMode = 'fit-width' | 'fit-page' | 'custom';
export type PdfPanel = 'outline' | 'pages' | 'forms' | 'annotations' | 'content';
export type CssRect = { left: number; top: number; width: number; height: number };

/** A pointer position resolved to a page and to page space. */
export type PointerContext = {
	ref: PageRef;
	point: PagePoint;
	event: PointerEvent;
};

export type ToolHandlers = {
	down?(context: PointerContext): void | Promise<void>;
	move?(context: PointerContext): void | Promise<void>;
	up?(context: PointerContext): void | Promise<void>;
	/** The gesture ended without a pointer up (cancel, tool change, reload). */
	cancel?(): void;
};

/** What the host supplies for user interaction; the editor wires real dialogs in. */
export type PdfViewerServices = {
	ask(request: DialogRequest): Promise<DialogValues | null>;
	confirm(request: DialogRequest): Promise<boolean>;
	/** Picks a file inside the vault whose extension is one of `extensions`. */
	pickFile?: (extensions: string[], title: string) => Promise<{ path: string; bytes: Uint8Array } | null>;
	/** Creates a new vault file; it must not overwrite an existing one. */
	createFile?: (path: string, bytes: Uint8Array) => Promise<string>;
};

export type PdfViewerOptions = {
	host: HTMLElement;
	session: PdfDocumentSession;
	readOnly: boolean;
	mobile: boolean;
	signal: AbortSignal;
	services: PdfViewerServices;
	/** Reports a document change so the host session marks itself dirty. */
	changed(intent: string): void;
	warn(message: string): void;
	/** The file's path in the vault; new files made from it are named and placed from it. */
	filePath?: string;
};

export type Layers = {
	annots: HTMLElement;
	marks: SVGElement;
	search: HTMLElement;
	selection: HTMLElement;
	widgets: HTMLElement;
	objects: HTMLElement;
};

export type PageView = {
	entry: PdfPageEntry;
	el: HTMLElement;
	box: HTMLElement;
	img: HTMLImageElement;
	layers: Layers;
	cssWidth: number;
	cssHeight: number;
	/** Page space to picture pixels for the page's current size and turn. */
	transform: PageRenderTransform | null;
	/** Frees the picture currently shown, if any. */
	release: (() => void) | null;
	/** The picture shown and the one being fetched, as `generation:size:turn` keys. */
	shownKey: string | null;
	pendingKey: string | null;
};

const POINTS_TO_CSS = 96 / 72;
const MAX_PICTURE_WIDTH = 2600;
const SEARCH_BATCH_LIMIT = 60;
const PAGE_GAP = 16;
const PANEL_TITLES: Array<[PdfPanel, string]> = [
	['outline', '目录'],
	['pages', '页面'],
	['forms', '表单'],
	['annotations', '批注'],
	['content', '原内容'],
];
const TOOL_LABELS: Array<[PdfTool, string]> = [
	['select', '选择'],
	['highlight', '高亮'],
	['underline', '下划线'],
	['strikeout', '删除线'],
	['squiggly', '波浪线'],
	['note', '便签'],
	['freetext', '自由文本'],
	['ink', '手绘'],
	['square', '矩形'],
	['line', '箭头'],
	['field', '表单域'],
	['content', '编辑原内容'],
];

export function refKey(ref: PageRef): string {
	return String(ref.objectNumber);
}

export function sameRef(a: PageRef | undefined, b: PageRef | undefined): boolean {
	return !!a && !!b && refKey(a) === refKey(b);
}

export function quarterTurn(degrees: number): PdfRotation {
	return ((((Math.round(degrees / 90) % 4) + 4) % 4) * 90) as PdfRotation;
}

function samePages(a: PdfPageEntry[], b: PdfPageEntry[]): boolean {
	return a.length === b.length && a.every((page, index) => sameRef(page.ref, b[index]?.ref));
}

export class PdfViewer {
	readonly session: PdfDocumentSession;
	readonly options: PdfViewerOptions;
	readonly services: PdfViewerServices;
	readonly root: HTMLElement;
	readonly toolbar: HTMLElement;
	readonly nav: HTMLElement;
	readonly panelHost: HTMLElement;
	readonly scroll: HTMLElement;
	readonly statusEl: HTMLElement;

	pages: PdfPageEntry[] = [];
	annotations: Annotation[] = [];
	forms: PdfFormSnapshot | null = null;
	outline: DocumentOutline | null = null;
	tool: PdfTool = 'select';
	zoomMode: PdfZoomMode = 'fit-width';
	zoom = 1;
	viewRotation: PdfRotation = 0;
	panel: PdfPanel | 'none' = 'none';
	currentPage = 0;
	searchText = '';
	hits: SearchMatch[] = [];
	currentHit = -1;
	/** The text selected on a page, in the page's character numbering. */
	selection: { ref: PageRef; range: TextRange } | null = null;

	private readonly views = new Map<string, PageView>();
	private readonly tools = new Map<PdfTool, ToolHandlers>();
	private readonly layouts = new Map<string, TextLayout>();
	private readonly panelBuilders = new Map<PdfPanel, (body: HTMLElement) => void | Promise<void>>();
	private readonly toolButtons = new Map<PdfTool, HTMLButtonElement>();
	private readonly panelButtons = new Map<PdfPanel, HTMLButtonElement>();
	private readonly pictureListeners = new Set<(ref: PageRef) => void>();
	private readonly reloadListeners = new Set<() => void>();
	private readonly toolListeners = new Set<(tool: PdfTool) => void>();
	private readonly panelTitle: HTMLElement;
	private readonly panelBody: HTMLElement;
	private readonly pageInput: HTMLInputElement;
	private readonly pageCountEl: HTMLElement;
	private readonly zoomLabel: HTMLElement;
	private readonly searchInput: HTMLInputElement;
	private readonly searchCount: HTMLElement;
	private drag: { ref: PageRef; start: PagePoint; last: PagePoint } | null = null;
	private generation = 0;
	private readonly pendingRenders = new Set<Promise<void>>();
	private readonly gestures = new Set<Promise<void>>();
	private reloadScheduled: Promise<void> | null = null;
	private reloadAgain = false;
	private scrollFrame = 0;
	private roomFrame = 0;
	private roomWidth = 160;
	private roomHeight = 160;
	private statusPrimed = false;
	private announcedTool: PdfTool | null = null;
	private disposed = false;
	private readonly observer: ResizeObserver | null;

	constructor(options: PdfViewerOptions) {
		this.session = options.session;
		this.options = options;
		this.services = options.services;
		const doc = documentOf(options.host);
		options.host.classList.add('anyview-pdf');
		this.root = element(doc, 'div', { cls: 'anyview-pdf-root tool-select', parent: options.host });
		this.toolbar = element(doc, 'div', { cls: 'anyview-pdf-toolbar anyview-pdf-tools', parent: this.root });
		this.nav = element(doc, 'div', { cls: 'anyview-pdf-toolbar anyview-pdf-nav', parent: this.root });
		const body = element(doc, 'div', { cls: 'anyview-pdf-body', parent: this.root });
		const side = element(doc, 'aside', { cls: 'anyview-pdf-side anyview-hidden', attr: { 'data-panel': 'none' }, parent: body });
		const sideHead = element(doc, 'div', { cls: 'anyview-pdf-side-head', parent: side });
		this.panelTitle = element(doc, 'strong', { parent: sideHead });
		const close = element(doc, 'button', { text: '关闭', cls: 'anyview-button', attr: { type: 'button' }, parent: sideHead });
		close.addEventListener('click', () => this.openPanel('none'), { signal: options.signal });
		this.panelHost = side;
		this.panelBody = element(doc, 'div', { cls: 'anyview-pdf-side-body', parent: side });
		this.scroll = element(doc, 'div', { cls: 'anyview-pdf-scroll', attr: { tabindex: '0', 'aria-label': 'PDF 页面' }, parent: body });
		this.statusEl = element(doc, 'div', { cls: 'anyview-pdf-status', attr: { 'aria-live': 'polite' }, parent: this.root });

		for (const [tool, label] of TOOL_LABELS) {
			const button = this.navButton(label, label, () => this.setTool(this.tool === tool ? 'select' : tool));
			button.setAttribute('data-tool', tool);
			button.classList.add('anyview-pdf-tool');
			this.toolButtons.set(tool, button);
		}

		this.navButton('‹', '上一页', () => this.goToPage(this.currentPage - 1)).setAttribute('data-action', 'prev-page');
		this.pageInput = element(doc, 'input', { cls: 'anyview-pdf-page-input', attr: { type: 'number', min: '1', 'aria-label': '页码' }, parent: this.nav });
		this.pageInput.addEventListener('change', () => {
			const target = Number(this.pageInput.value) - 1;
			if (Number.isFinite(target)) this.goToPage(target);
		}, { signal: options.signal });
		this.pageCountEl = element(doc, 'span', { cls: 'anyview-pdf-page-count', parent: this.nav });
		this.navButton('›', '下一页', () => this.goToPage(this.currentPage + 1)).setAttribute('data-action', 'next-page');

		this.navButton('−', '缩小', () => this.setZoom(this.zoom / 1.25)).setAttribute('data-action', 'zoom-out');
		this.zoomLabel = element(doc, 'span', { cls: 'anyview-pdf-zoom-label', parent: this.nav });
		this.navButton('＋', '放大', () => this.setZoom(this.zoom / 1.25)).setAttribute('data-action', 'zoom-in');
		this.navButton('适宽', '适合宽度', () => this.setZoom('fit-width')).setAttribute('data-action', 'fit-width');
		this.navButton('适页', '适合页面', () => this.setZoom('fit-page')).setAttribute('data-action', 'fit-page');
		this.navButton('旋转视图', '只旋转屏幕上的视图，不改变文件里的页面方向', () => this.rotateView()).setAttribute('data-action', 'rotate-view');

		this.searchInput = element(doc, 'input', {
			cls: 'anyview-pdf-search',
			attr: { type: 'search', placeholder: '查找文本', 'aria-label': '查找文本' },
			parent: this.nav,
		});
		let searchTimer = 0;
		this.searchInput.addEventListener('input', () => {
			window.clearTimeout(searchTimer);
			searchTimer = window.setTimeout(() => void this.search(this.searchInput.value), 250);
		}, { signal: options.signal });
		this.searchInput.addEventListener('keydown', (event) => {
			if (event.key === 'Enter') {
				event.preventDefault();
				void this.stepHit(event.shiftKey ? -1 : 1);
			}
		}, { signal: options.signal });
		this.navButton('上一个', '上一个匹配', () => void this.stepHit(-1)).setAttribute('data-action', 'hit-prev');
		this.navButton('下一个', '下一个匹配', () => void this.stepHit(1)).setAttribute('data-action', 'hit-next');
		this.searchCount = element(doc, 'span', { cls: 'anyview-pdf-search-count', parent: this.nav });
		this.navButton('高亮命中', '把当前匹配做成高亮批注', () => void this.highlightCurrentHit()).setAttribute('data-action', 'hit-highlight');

		for (const [panel, title] of PANEL_TITLES) {
			const button = this.navButton(title, title, () => this.openPanel(this.panel === panel ? 'none' : panel));
			button.classList.add('anyview-pdf-panel-button');
			button.dataset.title = title;
			this.panelButtons.set(panel, button);
		}

		this.scroll.addEventListener('scroll', () => this.scheduleScrollUpdate(), { signal: options.signal, passive: true });
		options.signal.addEventListener('abort', () => this.dispose(), { once: true });
		this.session.subscribe(() => {
			// Undo, redo and content rewrites replace or change the document.
			void this.reload();
		});
		// Laying out inside the observer's own delivery would trigger it again;
		// the relayout waits for the next frame instead.
		this.observer = typeof ResizeObserver === 'undefined' ? null : new ResizeObserver(() => {
			if (this.roomFrame || this.disposed) return;
			this.roomFrame = window.requestAnimationFrame(() => {
				this.roomFrame = 0;
				this.roomChanged();
			});
		});
		this.observer?.observe(this.scroll);
		this.updateToolbar();
		void this.reload();
	}

	doc() {
		return this.session.doc();
	}

	get readOnly(): boolean {
		return this.options.readOnly;
	}

	get capabilities() {
		return this.session.capabilities;
	}

	/** Registers what a tool does when the pointer acts on a page. */
	registerTool(tool: PdfTool, handlers: ToolHandlers): void {
		this.tools.set(tool, handlers);
	}

	/** Registers the builder that fills a side panel whenever it opens or the document changes. */
	registerPanel(panel: PdfPanel, build: (body: HTMLElement) => void | Promise<void>): void {
		this.panelBuilders.set(panel, build);
	}

	/** Observes finished reloads and relayouts; layers that draw over the pages re-sync here. */
	onReload(listener: () => void): () => void {
		this.reloadListeners.add(listener);
		return () => this.reloadListeners.delete(listener);
	}

	/** Observes tool changes; a layer that shows different controls per tool re-syncs here. */
	onTool(listener: (tool: PdfTool) => void): () => void {
		this.toolListeners.add(listener);
		return () => this.toolListeners.delete(listener);
	}

	private navButton(label: string, title: string, action: () => void): HTMLButtonElement {
		const button = element(documentOf(this.root), 'button', {
			text: label,
			cls: 'anyview-button anyview-pdf-button',
			attr: { type: 'button', title },
			parent: this.nav,
		});
		button.addEventListener('click', action, { signal: this.options.signal });
		return button;
	}

	setTool(tool: PdfTool): void {
		if (this.disposed || tool === this.tool) return;
		if (tool !== 'select' && (this.readOnly || !this.canUse(tool))) return;
		this.tools.get(this.tool)?.cancel?.();
		this.cancelGesture();
		this.tool = tool;
		for (const view of this.views.values()) clear(view.layers.marks);
		this.updateToolbar();
	}

	private canUse(tool: PdfTool): boolean {
		// Rewriting page content goes through the low-level engine, which has no
		// way to write back a password-protected file; such files stay as they are.
		if (tool === 'content') return this.session.capabilities.canCopy && !this.session.capabilities.encrypted;
		if (tool === 'field') return this.session.capabilities.canModifyForms;
		return this.session.capabilities.canAnnotate;
	}

	/** Reflects tool availability and the active tool. */
	private updateToolbar(): void {
		for (const [tool, button] of this.toolButtons) {
			button.classList.toggle('is-active', this.tool === tool);
			button.setAttribute('aria-pressed', String(this.tool === tool));
			button.disabled = this.readOnly || (tool !== 'select' && !this.canUse(tool));
		}
		for (const [panel, button] of this.panelButtons) button.classList.toggle('is-active', this.panel === panel);
		this.root.classList.toggle('tool-select', this.tool === 'select');
		this.root.dataset.tool = this.tool;
		// Layers are told when the tool changes, not every time the buttons refresh.
		if (this.announcedTool !== this.tool) {
			this.announcedTool = this.tool;
			for (const listener of this.toolListeners) listener(this.tool);
		}
	}

	/** Leaves a tool the file no longer allows, or that a read-only view never offered. */
	private reconcileTool(): void {
		if (this.tool !== 'select' && (this.readOnly || !this.canUse(this.tool))) {
			this.tools.get(this.tool)?.cancel?.();
			this.cancelGesture();
			this.tool = 'select';
		}
		this.updateToolbar();
	}

	setStatus(text: string, tone: 'muted' | 'busy' | 'warning' | 'error' | 'success' = 'muted'): void {
		setText(this.statusEl, text);
		if (tone === 'muted') this.statusEl.removeAttribute('data-tone');
		else this.statusEl.setAttribute('data-tone', tone);
	}

	/** Runs an editing action with one place for failure reporting. */
	async run<T>(label: string, action: () => Promise<T>): Promise<T | undefined> {
		try {
			return await action();
		} catch (error) {
			if (error instanceof AppError && error.code === 'cancelled') return undefined;
			const message = error instanceof Error ? error.message : String(error);
			this.setStatus(`${label}失败：${message}`, 'error');
			this.options.warn(`${label}失败：${message}`);
			return undefined;
		}
	}

	/** Applies one engine transaction and records it in the session history. */
	async apply(label: string, intent: string, ops: readonly PdfChangeOp[]): Promise<boolean> {
		const result = await this.run(label, async () => {
			if (this.readOnly) throw new AppError('permission', '当前为只读预览');
			await this.session.apply({ ops }, intent);
			this.options.changed(intent);
			return true;
		});
		return result === true;
	}

	// ---- geometry -----------------------------------------------------------------

	pageIndexOf(ref: PageRef): number {
		return this.pages.findIndex((page) => sameRef(page.ref, ref));
	}

	view(ref: PageRef): PageView | undefined {
		return this.views.get(refKey(ref));
	}

	/** Every page currently laid out, in display order. */
	pageViews(): PageView[] {
		return [...this.views.values()];
	}

	entryOf(ref: PageRef): PdfPageEntry | undefined {
		return this.pages[this.pageIndexOf(ref)];
	}

	/** The size the page is shown at: its points turned by both rotations. */
	displaySize(entry: PdfPageEntry): { width: number; height: number } {
		const turn = quarterTurn(entry.rotation + this.viewRotation);
		return turn === 90 || turn === 270
			? { width: entry.height, height: entry.width }
			: { width: entry.width, height: entry.height };
	}

	displayRotation(entry: PdfPageEntry): PdfRotation {
		return quarterTurn(entry.rotation + this.viewRotation);
	}

	private sizeCss(entry: PdfPageEntry): { width: number; height: number } {
		const size = this.displaySize(entry);
		if (this.zoomMode === 'fit-width') {
			return { width: this.roomWidth, height: (this.roomWidth * size.height) / size.width };
		}
		if (this.zoomMode === 'fit-page') {
			const scale = Math.min(this.roomWidth / size.width, this.roomHeight / size.height);
			return { width: size.width * scale, height: size.height * scale };
		}
		return { width: size.width * POINTS_TO_CSS * this.zoom, height: size.height * POINTS_TO_CSS * this.zoom };
	}

	/** The zoom a fit mode implies for a page; for display only. */
	effectiveZoom(entry: PdfPageEntry): number {
		return this.sizeCss(entry).width / (this.displaySize(entry).width * POINTS_TO_CSS);
	}

	/** The mapping of the page's picture at its current size; null until the page is laid out. */
	transformOf(ref: PageRef): PageRenderTransform | null {
		return this.view(ref)?.transform ?? null;
	}

	/** CSS pixels per picture pixel of a page. */
	scaleOf(ref: PageRef): number {
		const view = this.view(ref);
		if (!view?.transform || view.transform.width === 0) return 0;
		return view.cssWidth / view.transform.width;
	}

	pagePointFromClient(ref: PageRef, clientX: number, clientY: number): PagePoint | null {
		const view = this.view(ref);
		if (!view?.transform) return null;
		const rect = view.box.getBoundingClientRect();
		// The transform speaks in the picture's pixels, which are finer than CSS pixels
		// on a high-density screen.
		if (!(rect.width > 0) || !(view.transform.width > 0)) return null;
		const ratio = view.transform.width / rect.width;
		return view.transform.pixelsToPage({ x: (clientX - rect.left) * ratio, y: (clientY - rect.top) * ratio });
	}

	/** A page-space point as CSS pixels inside its page element. */
	pointToCss(ref: PageRef, point: PagePoint): PagePoint | null {
		const view = this.view(ref);
		if (!view?.transform) return null;
		const scale = view.cssWidth / view.transform.width;
		const pixel = view.transform.pageToPixels(point);
		return { x: pixel.x * scale, y: pixel.y * scale };
	}

	/** A page-space box as CSS pixels inside its page element. */
	boxToCss(ref: PageRef, box: PageBox): CssRect | null {
		const view = this.view(ref);
		if (!view?.transform) return null;
		const scale = view.cssWidth / view.transform.width;
		const pixel = view.transform.pageToPixels(box);
		return { left: pixel.x * scale, top: pixel.y * scale, width: pixel.width * scale, height: pixel.height * scale };
	}

	/** The axis-aligned bounds of a page-space quad, in CSS pixels inside its page element. */
	quadBounds(ref: PageRef, quad: PageQuad): CssRect | null {
		const points = [quad.upperLeft, quad.upperRight, quad.lowerLeft, quad.lowerRight]
			.map((point) => this.pointToCss(ref, point));
		if (points.some((point) => !point)) return null;
		const xs = points.map((point) => point?.x ?? 0);
		const ys = points.map((point) => point?.y ?? 0);
		const left = Math.min(...xs);
		const top = Math.min(...ys);
		return { left, top, width: Math.max(...xs) - left, height: Math.max(...ys) - top };
	}

	place(node: HTMLElement, rect: CssRect): void {
		node.style.left = `${rect.left}px`;
		node.style.top = `${rect.top}px`;
		node.style.width = `${Math.max(0, rect.width)}px`;
		node.style.height = `${Math.max(0, rect.height)}px`;
		// Without a turn the box is upright; the stylesheet decides where a turn pivots.
		node.style.removeProperty('transform');
		node.style.removeProperty('transform-origin');
	}

	/**
	 * Places a node over an oriented quad: a box of the quad's own width and
	 * height, turned about its upper-left corner (set in the stylesheet), so it
	 * hugs the text line.
	 */
	placeQuad(node: HTMLElement, ref: PageRef, quad: PageQuad): boolean {
		const a = this.pointToCss(ref, quad.upperLeft);
		const b = this.pointToCss(ref, quad.upperRight);
		const d = this.pointToCss(ref, quad.lowerLeft);
		if (!a || !b || !d) return false;
		node.style.left = `${a.x}px`;
		node.style.top = `${a.y}px`;
		node.style.width = `${Math.hypot(b.x - a.x, b.y - a.y)}px`;
		node.style.height = `${Math.hypot(d.x - a.x, d.y - a.y)}px`;
		node.style.transform = `rotate(${Math.atan2(b.y - a.y, b.x - a.x)}rad)`;
		return true;
	}

	layout(ref: PageRef): Promise<TextLayout> {
		const key = refKey(ref);
		const cached = this.layouts.get(key);
		if (cached) return Promise.resolve(cached);
		return this.session.doc().page(ref).text.layout().then((layout) => {
			this.layouts.set(key, layout);
			return layout;
		});
	}

	/** The range of characters between two page points, or null where there is no text. */
	async rangeBetween(ref: PageRef, a: PagePoint, b: PagePoint): Promise<TextRange | null> {
		const layout = await this.layout(ref);
		const start = layout.charAt(a);
		const end = layout.charAt(b) ?? start;
		if (start === null || end === null) return null;
		return { start: Math.min(start, end), count: Math.abs(end - start) + 1 };
	}

	/** One segment per visual line the range covers: what a markup annotation stores. */
	async segmentsFor(ref: PageRef, range: TextRange): Promise<PdfTextSegment[]> {
		return (await this.layout(ref)).segments(range);
	}

	/** Shows a character range as the current selection. */
	selectRange(ref: PageRef, range: TextRange | null): void {
		this.selection = range ? { ref, range } : null;
		this.drawSelection();
	}

	// ---- document state -----------------------------------------------------------

	/** Reloads pages, annotations, forms and the outline after any document change. */
	reload(): Promise<void> {
		if (this.disposed) return Promise.resolve();
		if (this.reloadScheduled) {
			this.reloadAgain = true;
			return this.reloadScheduled;
		}
		this.reloadScheduled = (async () => {
			try {
				do {
					this.reloadAgain = false;
					await this.doReload();
				} while (this.reloadAgain && !this.disposed);
			} catch (error) {
				if (!(error instanceof AppError && error.code === 'encrypted')) {
					this.setStatus(`刷新失败：${error instanceof Error ? error.message : String(error)}`, 'error');
				}
			} finally {
				this.reloadScheduled = null;
			}
		})();
		return this.reloadScheduled;
	}

	private async doReload(): Promise<void> {
		const session = this.session;
		if (session.isClosed()) return;
		if (session.capabilities.requiresPassword) {
			this.setStatus('这份 PDF 需要打开密码', 'warning');
			return;
		}
		const doc = session.doc();
		const empty: PdfAnnotationList = { annotations: [], pages: [] };
		const [pages, annotations, forms, outline] = await Promise.all([
			session.pages(),
			doc.annotations.list().catch(() => empty),
			doc.forms.list().catch(() => null),
			doc.outline.get().catch(() => null),
		]);
		if (this.disposed) return;
		const structureChanged = !samePages(this.pages, pages);
		this.pages = pages;
		this.annotations = annotations.annotations;
		this.forms = forms;
		this.outline = outline;
		this.layouts.clear();
		if (structureChanged) this.buildPageElements();
		// Pictures carry the annotations, so every change redraws them; the one
		// on screen stays until its replacement has arrived.
		this.generation++;
		setText(this.pageCountEl, `/ ${pages.length || '?'}`);
		this.pageInput.max = String(Math.max(1, pages.length));
		this.reconcileTool();
		this.relayout();
		await this.rebuildPanel();
		this.drawSearchHits();
		// Later reloads leave the status alone: a message from the edit that caused
		// the reload is still being read.
		if (!this.statusPrimed) {
			this.statusPrimed = true;
			this.setStatus(`${pages.length} 页`, 'muted');
		}
	}

	private buildPageElements(): void {
		const doc = documentOf(this.root);
		for (const view of this.views.values()) this.releasePicture(view);
		this.views.clear();
		clear(this.scroll);
		const stack = element(doc, 'div', { cls: 'anyview-pdf-pages', parent: this.scroll });
		for (const entry of this.pages) {
			const el = element(doc, 'div', { cls: 'anyview-pdf-page', attr: { 'data-page-index': entry.index }, parent: stack });
			const box = element(doc, 'div', { cls: 'anyview-pdf-page-box', parent: el });
			const img = element(doc, 'img', { cls: 'anyview-pdf-page-image', attr: { alt: '', draggable: 'false' }, parent: box });
			const marks = doc.createElementNS('http://www.w3.org/2000/svg', 'svg');
			marks.setAttribute('class', 'anyview-pdf-marks');
			box.appendChild(marks);
			const layer = (name: string): HTMLElement => element(doc, 'div', { cls: `anyview-pdf-layer anyview-pdf-${name}`, parent: box });
			const view: PageView = {
				entry,
				el,
				box,
				img,
				layers: {
					annots: layer('annots'),
					marks,
					search: layer('search'),
					selection: layer('selection'),
					widgets: layer('widgets'),
					objects: layer('objects'),
				},
				cssWidth: 0,
				cssHeight: 0,
				transform: null,
				release: null,
				shownKey: null,
				pendingKey: null,
			};
			this.views.set(refKey(entry.ref), view);
			box.addEventListener('pointerdown', (event) => this.onPointerDown(view, event), { signal: this.options.signal });
			box.addEventListener('pointermove', (event) => this.onPointerMove(view, event), { signal: this.options.signal });
			box.addEventListener('pointerup', (event) => this.onPointerUp(view, event), { signal: this.options.signal });
			box.addEventListener('pointercancel', () => this.cancelGesture(), { signal: this.options.signal });
		}
		this.currentPage = Math.min(this.currentPage, Math.max(0, this.pages.length - 1));
		this.pageInput.value = String(this.currentPage + 1);
	}

	/** Records the room beside the panel; true when it changed by more than rounding. */
	private measureRoom(): boolean {
		const width = Math.max(160, this.scroll.clientWidth - PAGE_GAP * 2);
		const height = Math.max(160, this.scroll.clientHeight - PAGE_GAP * 2);
		const changed = Math.abs(width - this.roomWidth) > 0.5 || Math.abs(height - this.roomHeight) > 0.5;
		this.roomWidth = width;
		this.roomHeight = height;
		return changed;
	}

	private roomChanged(): void {
		if (!this.disposed && this.measureRoom()) this.relayout();
	}

	private relayout(): void {
		this.measureRoom();
		for (const view of this.views.values()) {
			const size = this.sizeCss(view.entry);
			view.cssWidth = size.width;
			view.cssHeight = size.height;
			view.box.style.width = `${size.width}px`;
			view.box.style.height = `${size.height}px`;
			const entry = view.entry;
			view.el.dataset.rotation = String(this.displayRotation(entry));
			// Known before the picture arrives: a render's mapping can be had without rendering.
			view.transform = pageTransform({ size: { width: entry.width, height: entry.height } }, {
				viewport: { kind: 'width', width: this.pictureWidth(size.width) },
				rotation: this.displayRotation(entry),
			});
		}
		const current = this.pages[this.currentPage];
		if (current) setText(this.zoomLabel, `${Math.round(this.effectiveZoom(current) * 100)}%`);
		for (const listener of this.reloadListeners) listener();
		this.updateMounted();
	}

	private pictureWidth(cssWidth: number): number {
		const ratio = Math.min(window.devicePixelRatio || 1, 2);
		return Math.max(64, Math.min(MAX_PICTURE_WIDTH, Math.round(cssWidth * ratio)));
	}

	/** Pages to keep: what is visible plus one on either side; on a phone, the current page and its neighbours. */
	private mountedRange(): Set<number> {
		const count = this.pages.length;
		if (count === 0) return new Set();
		let first = count - 1;
		let last = 0;
		if (this.options.mobile) {
			first = last = this.currentPage;
		} else {
			const top = this.scroll.scrollTop;
			const bottom = top + this.scroll.clientHeight;
			for (const view of this.views.values()) {
				const start = view.el.offsetTop;
				if (start + view.el.offsetHeight >= top && start <= bottom) {
					first = Math.min(first, view.entry.index);
					last = Math.max(last, view.entry.index);
				}
			}
		}
		const range = new Set<number>();
		for (let index = Math.max(0, first - 1); index <= Math.min(count - 1, last + 1); index++) range.add(index);
		return range;
	}

	private pictureKey(view: PageView): string {
		return `${this.generation}:${Math.round(view.cssWidth)}:${this.displayRotation(view.entry)}`;
	}

	private updateMounted(): void {
		if (this.disposed) return;
		const keep = this.mountedRange();
		for (const view of this.views.values()) {
			if (!keep.has(view.entry.index)) {
				// Out of the window: the large picture is released at once.
				this.releasePicture(view);
				continue;
			}
			const key = this.pictureKey(view);
			if (view.shownKey === key || view.pendingKey === key) continue;
			if (view.shownKey === null && view.pendingKey === null) {
				// The page came back into the window: its layers were cleared with
				// its picture, so they are rebuilt now and not when the picture arrives.
				for (const listener of this.pictureListeners) listener(view.entry.ref);
			}
			view.pendingKey = key;
			const pending = this.renderPicture(view, key).finally(() => this.pendingRenders.delete(pending));
			this.pendingRenders.add(pending);
		}
	}

	private releasePicture(view: PageView): void {
		view.release?.();
		view.release = null;
		view.shownKey = null;
		view.pendingKey = null;
		view.img.removeAttribute('src');
		for (const layer of Object.values(view.layers)) clear(layer);
	}

	/** Draws one page at its current size; a newer reload, layout or release wins over a stale answer. */
	private async renderPicture(view: PageView, key: string): Promise<void> {
		const generation = this.generation;
		const entry = view.entry;
		const pixelWidth = view.transform?.width ?? 0;
		const stale = (): boolean => this.disposed || generation !== this.generation || view.pendingKey !== key;
		try {
			const image = await this.session.doc().page(entry.ref).render.image({
				viewport: { kind: 'width', width: pixelWidth },
				rotation: this.displayRotation(entry),
				includeFormFields: false,
			});
			if (stale()) {
				void image.objectUrl().then((url) => url.revoke()).catch(() => undefined);
				return;
			}
			const object = await image.objectUrl();
			if (stale()) {
				object.revoke();
				return;
			}
			view.release?.();
			view.release = () => object.revoke();
			view.img.src = object.url;
			await view.img.decode().catch(() => undefined);
			if (stale()) return;
			view.shownKey = key;
			view.pendingKey = null;
			for (const listener of this.pictureListeners) listener(entry.ref);
		} catch (error) {
			if (view.pendingKey === key) view.pendingKey = null;
			if (this.disposed || generation !== this.generation) return;
			this.setStatus(`第 ${entry.index + 1} 页绘制失败：${error instanceof Error ? error.message : String(error)}`, 'error');
		}
	}

	/** Observes finished page pictures. */
	onPicture(listener: (ref: PageRef) => void): () => void {
		this.pictureListeners.add(listener);
		return () => this.pictureListeners.delete(listener);
	}

	/** Resolves when every reload, picture and selection gesture asked for has finished. */
	async whenIdle(): Promise<void> {
		while (this.reloadScheduled || this.pendingRenders.size > 0 || this.gestures.size > 0) {
			const waiting = [...this.pendingRenders, ...this.gestures, this.reloadScheduled].filter((item): item is Promise<void> => !!item);
			await Promise.all(waiting);
		}
	}

	/** Makes a layer's asynchronous work (a value being written) part of what `whenIdle` waits for. */
	track(work: Promise<unknown>): void {
		const tracked = work.catch(() => undefined).then(() => undefined).finally(() => this.gestures.delete(tracked));
		this.gestures.add(tracked);
	}

	/** Keeps a gesture's work so that saving waits for it. */
	private watch(work: Promise<void>): void {
		const tracked = work.catch(() => undefined).finally(() => this.gestures.delete(tracked));
		this.gestures.add(tracked);
	}

	// ---- navigation ---------------------------------------------------------------

	goToPage(index: number): void {
		if (!Number.isFinite(index) || this.pages.length === 0) return;
		const target = Math.max(0, Math.min(this.pages.length - 1, Math.trunc(index)));
		const entry = this.pages[target];
		const view = entry ? this.views.get(refKey(entry.ref)) : undefined;
		if (!entry || !view) return;
		this.currentPage = target;
		this.scroll.scrollTo({ top: Math.max(0, view.el.offsetTop - PAGE_GAP) });
		this.pageInput.value = String(target + 1);
		this.updateMounted();
	}

	goToRef(ref: PageRef): void {
		const index = this.pageIndexOf(ref);
		if (index >= 0) this.goToPage(index);
	}

	private scheduleScrollUpdate(): void {
		if (this.scrollFrame || this.disposed) return;
		this.scrollFrame = window.requestAnimationFrame(() => {
			this.scrollFrame = 0;
			if (this.disposed) return;
			// The current page is the last one whose top has passed a third of the window.
			const probe = this.scroll.scrollTop + this.scroll.clientHeight / 3;
			let current = 0;
			for (const view of this.views.values()) {
				if (view.el.offsetTop <= probe) current = Math.max(current, view.entry.index);
			}
			if (current !== this.currentPage) {
				this.currentPage = current;
				this.pageInput.value = String(current + 1);
			}
			this.updateMounted();
		});
	}

	setZoom(mode: PdfZoomMode | number): void {
		if (typeof mode === 'number') {
			if (!Number.isFinite(mode) || mode < 0.25 || mode > 6) return;
			this.zoom = mode;
			this.zoomMode = 'custom';
		} else this.zoomMode = mode;
		this.relayout();
	}

	/** Turns the view a quarter turn clockwise; the file's own page rotation is untouched. */
	rotateView(): void {
		this.viewRotation = quarterTurn(this.viewRotation + 90);
		this.relayout();
	}

	openPanel(panel: PdfPanel | 'none'): void {
		this.panel = panel;
		this.panelHost.classList.toggle('anyview-hidden', panel === 'none');
		this.panelHost.dataset.panel = panel;
		for (const [name, button] of this.panelButtons) button.classList.toggle('is-active', name === panel);
		if (panel !== 'none') setText(this.panelTitle, this.panelButtons.get(panel)?.dataset.title ?? '');
		// The room beside the panel changed shape.
		this.relayout();
		void this.rebuildPanel();
	}

	async rebuildPanel(): Promise<void> {
		if (this.panel === 'none') return;
		const build = this.panelBuilders.get(this.panel);
		clear(this.panelBody);
		if (!build) return;
		// A panel that reads the document (the object list) is part of what a save waits for.
		const work = (async () => {
			try {
				await build(this.panelBody);
			} catch (error) {
				if (error instanceof AppError && error.code === 'cancelled') return;
				setText(this.panelBody, `面板加载失败：${error instanceof Error ? error.message : String(error)}`);
			}
		})();
		this.track(work);
		await work;
	}

	// ---- search -------------------------------------------------------------------

	async search(text: string): Promise<void> {
		const needle = text.trim();
		this.searchText = needle;
		this.hits = [];
		this.currentHit = -1;
		if (!needle) {
			this.drawSearchHits();
			return;
		}
		await this.run('查找', async () => {
			let cursor: string | null = null;
			for (let batch = 0; batch < SEARCH_BATCH_LIMIT; batch++) {
				const slice = await this.session.doc().search.query(cursor ? { text: needle, cursor } : { text: needle });
				this.hits.push(...slice.matches);
				cursor = slice.nextCursor;
				if (!cursor) break;
			}
			if (this.hits.length > 0) this.currentHit = 0;
			this.drawSearchHits();
		});
	}

	async stepHit(direction: 1 | -1): Promise<void> {
		if (this.hits.length === 0) return;
		this.currentHit = (this.currentHit + direction + this.hits.length) % this.hits.length;
		const hit = this.hits[this.currentHit];
		if (hit) this.goToRef(hit.page);
		this.drawSearchHits();
	}

	private drawSearchHits(): void {
		for (const view of this.views.values()) clear(view.layers.search);
		setText(this.searchCount, this.hits.length > 0 ? `${this.currentHit + 1}/${this.hits.length}` : this.searchText ? '0' : '');
		this.hits.forEach((hit, index) => {
			const view = this.view(hit.page);
			if (!view) return;
			for (const segment of hit.segments) {
				const box = element(documentOf(this.root), 'div', {
					cls: `anyview-pdf-hit${index === this.currentHit ? ' is-current' : ''}`,
					attr: { 'data-hit': index },
					parent: view.layers.search,
				});
				this.placeQuad(box, hit.page, segment.quad);
			}
		});
	}

	/** Turns the current search hit into a native highlight annotation. */
	async highlightCurrentHit(): Promise<void> {
		const hit = this.hits[this.currentHit];
		if (!hit) return;
		const quadPoints: PageQuad[] = [];
		for (const segment of hit.segments) quadPoints.push(segment.quad);
		await this.apply('高亮', 'annotate', [{ type: 'annotations.create', page: hit.page, data: { subtype: 'highlight', quadPoints } }]);
	}

	// ---- pointer ------------------------------------------------------------------

	private onPointerDown(view: PageView, event: PointerEvent): void {
		if (event.pointerType === 'mouse' && event.button !== 0) return;
		const target = event.target as HTMLElement | null;
		// Controls and hit areas in the layers handle their own pointers.
		if (target?.closest('[data-interactive]')) return;
		const point = this.pagePointFromClient(view.entry.ref, event.clientX, event.clientY);
		if (!point) return;
		const handlers = this.tools.get(this.tool);
		this.drag = { ref: view.entry.ref, start: point, last: point };
		try {
			view.box.setPointerCapture(event.pointerId);
		} catch {
			// Synthetic events carry pointer ids the browser does not know.
		}
		event.preventDefault();
		if (handlers?.down) void handlers.down({ ref: view.entry.ref, point, event });
		else if (this.tool === 'select') this.selectRange(view.entry.ref, null);
	}

	private onPointerMove(view: PageView, event: PointerEvent): void {
		if (!this.drag || !sameRef(this.drag.ref, view.entry.ref)) return;
		const point = this.pagePointFromClient(view.entry.ref, event.clientX, event.clientY);
		if (!point) return;
		this.drag.last = point;
		const handlers = this.tools.get(this.tool);
		if (handlers?.move) void handlers.move({ ref: view.entry.ref, point, event });
		else if (this.tool === 'select') this.watch(this.extendSelection(view.entry.ref, point));
	}

	private onPointerUp(view: PageView, event: PointerEvent): void {
		if (!this.drag || !sameRef(this.drag.ref, view.entry.ref)) return;
		const point = this.pagePointFromClient(view.entry.ref, event.clientX, event.clientY) ?? this.drag.last;
		this.drag = null;
		const handlers = this.tools.get(this.tool);
		if (handlers?.up) void handlers.up({ ref: view.entry.ref, point, event });
	}

	/** Ends the gesture in progress without committing it. */
	cancelGesture(): void {
		if (!this.drag) return;
		this.drag = null;
		this.tools.get(this.tool)?.cancel?.();
	}

	// ---- text selection -----------------------------------------------------------

	/** The gesture's own start anchors the selection, so it holds even while the
	 * page's text layout is still being read. */
	private async extendSelection(ref: PageRef, point: PagePoint): Promise<void> {
		const gesture = this.drag;
		if (!gesture || !sameRef(gesture.ref, ref)) return;
		const layout = await this.layout(ref);
		const start = layout.charAt(gesture.start);
		const at = layout.charAt(point) ?? layout.charAt(gesture.last);
		if (start === null || at === null) return;
		this.selection = { ref, range: { start: Math.min(start, at), count: Math.abs(at - start) + 1 } };
		this.drawSelection();
	}

	/** Draws the selected characters, one oriented box per visual line. */
	drawSelection(): void {
		for (const view of this.views.values()) clear(view.layers.selection);
		const selection = this.selection;
		if (!selection || selection.range.count === 0) return;
		const view = this.view(selection.ref);
		const layout = this.layouts.get(refKey(selection.ref));
		if (!view || !layout) return;
		for (const segment of layout.segments(selection.range)) {
			const box = element(documentOf(this.root), 'div', { cls: 'anyview-pdf-selection-box', parent: view.layers.selection });
			this.placeQuad(box, selection.ref, segment.quad);
		}
	}

	/** The selected text, or '' when nothing is selected or the file forbids copying it. */
	async selectedText(): Promise<string> {
		const selection = this.selection;
		if (!selection || selection.range.count === 0) return '';
		if (!this.session.capabilities.canCopy) {
			this.options.warn('这份文件不允许复制文字');
			return '';
		}
		const text = await this.run('复制', () => this.session.doc().page(selection.ref).text.slice(selection.range));
		return text ?? '';
	}

	dispose(): void {
		if (this.disposed) return;
		this.disposed = true;
		if (this.scrollFrame) window.cancelAnimationFrame(this.scrollFrame);
		if (this.roomFrame) window.cancelAnimationFrame(this.roomFrame);
		this.observer?.disconnect();
		for (const view of this.views.values()) this.releasePicture(view);
		this.views.clear();
		this.tools.clear();
		this.pictureListeners.clear();
		this.reloadListeners.clear();
		this.toolListeners.clear();
		clear(this.root);
		this.options.host.classList.remove('anyview-pdf');
	}
}
