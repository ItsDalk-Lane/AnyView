import type { Candidate, Context, EditSession, EditorMenuItem } from '../../core/contracts';
import { element, documentOf } from '../../core/dom';
import { TextEditor } from '../text/editor';
import type { DecodedText } from '../../core/text';
import { HtmlPreview } from './preview';

type ViewMode = 'source' | 'preview' | 'split';

/**
 * HTML editor with one text model shared by source and preview. The preview is
 * a static rendering of the source, refreshed after a pause in typing; saving
 * never waits for it.
 */
export class HtmlEditor implements EditSession {
	private readonly host: HTMLElement;
	private readonly sourceHost: HTMLElement;
	private readonly divider: HTMLElement;
	private readonly panes: HTMLElement;
	private readonly previewHost: HTMLElement;
	private readonly sourceEditor: TextEditor;
	private readonly preview: HtmlPreview;
	private mode: ViewMode = 'source';
	/** How much of the width the source takes in the split view, in percent. */
	private sourceShare = 50;
	private timer: number | null = null;
	private disposed = false;
	private diagnosticsBanner: HTMLElement | null = null;
	private readonly ctx: Context;
	private statusListener: (() => void) | null = null;

	constructor(options: {
		host: HTMLElement;
		decoded: DecodedText;
		ctx: Context;
		changed: () => void;
		basePath: string;
		mobile: boolean;
	}) {
		this.host = options.host;
		this.ctx = options.ctx;
		this.host.classList.add('anyview-html');
		const doc = documentOf(this.host);
		// The panes are the whole tab: source ⇄ preview is the header icon, split is in the ⋯ menu,
		// and what the preview reports appears only when it needs a decision.
		const panes = element(doc, 'div', { cls: 'anyview-html-panes', parent: this.host });
		this.panes = panes;
		this.sourceHost = element(doc, 'div', { cls: 'anyview-html-source', parent: panes });
		this.divider = element(doc, 'div', {
			cls: 'anyview-html-divider',
			attr: {
				role: 'separator',
				'aria-orientation': 'vertical',
				'aria-label': '调整源码与预览各占的宽度',
				tabindex: '0',
				'aria-valuemin': '15',
				'aria-valuemax': '85',
				'aria-valuenow': '50',
			},
			parent: panes,
		});
		this.previewHost = element(doc, 'div', { cls: 'anyview-html-preview-host', parent: panes });
		this.installDivider(options.ctx.signal);
		const sourceChanged = () => {
			options.changed();
			this.schedulePreview();
		};
		this.sourceEditor = new TextEditor({
			host: this.sourceHost,
			decoded: options.decoded,
			// What cannot be written back is not edited either: the page is shown as it is, and can be saved as a copy.
			readOnly: !options.decoded.canEncode,
			code: false,
			changed: sourceChanged,
			wrap: options.ctx.textWrap ?? true,
			signal: options.ctx.signal,
		});
		this.preview = new HtmlPreview(this.previewHost, {
			ctx: options.ctx,
			basePath: options.basePath,
			mobile: options.mobile,
			onDiagnostics: (lines) => this.showDiagnosticsBanner(lines),
		});
		this.setMode(options.mobile ? 'preview' : 'source');
	}

	/** Blocked or missing resources are a decision waiting: a thin banner above the panes, with the details one click away. */
	private showDiagnosticsBanner(lines: string[]): void {
		this.diagnosticsBanner?.remove();
		this.diagnosticsBanner = null;
		if (lines.length === 0) return;
		const doc = documentOf(this.host);
		const box = element(doc, 'div', { cls: 'anyview-banner anyview-html-diag-banner' });
		this.host.insertBefore(box, this.panes);
		const first = lines[0] ?? '';
		element(doc, 'span', {
			text: lines.length === 1 ? first : `${first}（另有 ${lines.length - 1} 条诊断）`,
			parent: box,
		});
		const view = element(doc, 'button', { text: '查看诊断', cls: 'anyview-button', parent: box });
		view.addEventListener('click', () => this.showDiagnostics(), { signal: this.ctx.signal });
		this.diagnosticsBanner = box;
	}

	/** The diagnostics as they are now, said where a warning is said. */
	private showDiagnostics(): void {
		const lines = this.preview.diagnostics();
		this.ctx.warn(lines.length > 0 ? lines.join('\n') : '没有诊断信息');
	}

	/** Source ⇄ preview, asked for from the header icon. */
	toggleMode(): void {
		this.setMode(this.mode === 'source' ? 'preview' : 'source');
	}

	/** Which pane is shown, for the header icon. */
	currentMode(): ViewMode {
		return this.mode;
	}

	menuItems(): EditorMenuItem[] {
		return [
			{ title: '源码视图', icon: 'code', checked: this.mode === 'source', run: () => this.setMode('source') },
			{ title: '预览', icon: 'eye', checked: this.mode === 'preview', run: () => this.setMode('preview') },
			{ title: '并排', icon: 'columns-2', checked: this.mode === 'split', run: () => this.setMode('split') },
			{ title: '查找…', icon: 'search', run: () => this.sourceEditor.openFind(false) },
			{ title: '替换…', icon: 'replace', run: () => this.sourceEditor.openFind(true) },
			{ title: '重新渲染预览', icon: 'refresh-cw', run: () => { void this.runPreview(); } },
			{ title: '查看诊断', icon: 'info', run: () => this.showDiagnostics() },
		];
	}

	openFind(replace = false): void {
		if (this.mode === 'preview') this.setMode('source');
		this.sourceEditor.openFind(replace);
	}

	diagnostics(): string[] {
		return this.preview.diagnostics();
	}

	onStatusChange(fn: () => void): void {
		this.statusListener = fn;
		this.sourceEditor.onStatusChange(fn);
	}

	statusParts(): string[] {
		const parts = this.sourceEditor.statusParts();
		parts.push(this.mode === 'source' ? '源码' : this.mode === 'preview' ? '预览' : '并排');
		return parts;
	}

	/**
	 * The divider is dragged, or moved with the left and right arrow keys, to
	 * change how the width is shared. The share is kept as a CSS variable, so
	 * the layout itself stays in the stylesheet.
	 */
	private installDivider(signal: AbortSignal): void {
		const apply = (percent: number): void => {
			this.sourceShare = Math.min(85, Math.max(15, percent));
			this.host.style.setProperty('--anyview-html-source-share', `${this.sourceShare}%`);
			this.divider.setAttribute('aria-valuenow', String(Math.round(this.sourceShare)));
		};
		let drag: { pointerId: number; left: number; width: number; half: number } | null = null;
		this.divider.addEventListener('pointerdown', (event) => {
			if (event.button !== 0) return;
			const rect = this.panes.getBoundingClientRect();
			drag = { pointerId: event.pointerId, left: rect.left, width: rect.width, half: this.divider.offsetWidth / 2 };
			// The pointer is captured so that the preview's frame cannot swallow the movement.
			try {
				this.divider.setPointerCapture(event.pointerId);
			} catch {
				// A pointer that is already gone ends the drag below.
			}
			this.divider.classList.add('is-dragging');
			event.preventDefault();
		}, { signal });
		this.divider.addEventListener('pointermove', (event) => {
			if (!drag || event.pointerId !== drag.pointerId || drag.width <= 0) return;
			apply(((event.clientX - drag.left - drag.half) / drag.width) * 100);
		}, { signal });
		const end = (event: PointerEvent): void => {
			if (!drag || event.pointerId !== drag.pointerId) return;
			drag = null;
			this.divider.classList.remove('is-dragging');
			if (this.divider.hasPointerCapture(event.pointerId)) this.divider.releasePointerCapture(event.pointerId);
		};
		this.divider.addEventListener('pointerup', end, { signal });
		this.divider.addEventListener('pointercancel', end, { signal });
		this.divider.addEventListener('keydown', (event) => {
			const step = event.key === 'ArrowLeft' ? -5 : event.key === 'ArrowRight' ? 5 : 0;
			if (step === 0) return;
			// A right-to-left layout shows the source on the right.
			const sign = this.host.ownerDocument.documentElement.dir === 'rtl' ? -1 : 1;
			apply(this.sourceShare + step * sign);
			event.preventDefault();
		}, { signal });
	}

	private setMode(mode: ViewMode): void {
		this.mode = mode;
		this.host.classList.toggle('anyview-html-source-only', mode === 'source');
		this.host.classList.toggle('anyview-html-preview-only', mode === 'preview');
		this.host.classList.toggle('anyview-html-split', mode === 'split');
		if (mode === 'source') {
			this.clearTimer();
			// The preview keeps its page but is hidden; nothing in it runs that would need pausing.
		} else {
			void this.runPreview();
		}
		this.statusListener?.();
	}

	private schedulePreview(): void {
		if (this.mode === 'source' || this.disposed) return;
		this.clearTimer();
		this.timer = window.setTimeout(() => {
			this.timer = null;
			void this.runPreview();
		}, 300);
	}

	private clearTimer(): void {
		if (this.timer !== null) {
			window.clearTimeout(this.timer);
			this.timer = null;
		}
	}

	private async runPreview(): Promise<void> {
		if (this.mode === 'source' || this.disposed) return;
		this.clearTimer();
		await this.preview.update(this.sourceEditor.getDisplayText());
	}

	flushInput(): Promise<void> {
		return this.sourceEditor.flushInput();
	}

	revision(): number {
		return this.sourceEditor.revision();
	}

	serialize(): Promise<Candidate> {
		return this.sourceEditor.serialize();
	}

	/** The tab's ⌘S: the source editor's own save wire. */
	setSaveRequested(fn: () => void): void {
		this.sourceEditor.setSaveRequested(fn);
	}

	/** Asked for when the user chooses to save the page as a copy, as the source editor's own control does. */
	setCopyRequested(fn: () => void): void {
		this.sourceEditor.setCopyRequested(fn);
	}

	copyOnly(): boolean {
		return this.sourceEditor.copyOnly();
	}

	serializeCopy(): Promise<Candidate> {
		return this.sourceEditor.serializeCopy();
	}

	undo(): Promise<void> {
		return this.sourceEditor.undo();
	}

	redo(): Promise<void> {
		return this.sourceEditor.redo();
	}

	dispose(): void {
		if (this.disposed) return;
		this.disposed = true;
		this.clearTimer();
		this.preview.dispose();
		this.sourceEditor.dispose();
		while (this.host.firstChild) this.host.removeChild(this.host.firstChild);
		this.host.classList.remove('anyview-html', 'anyview-html-source-only', 'anyview-html-preview-only', 'anyview-html-split');
	}

	resize(): void {
		this.preview.resize();
	}
}
