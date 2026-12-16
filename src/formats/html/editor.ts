import type { Candidate, Context, EditSession } from '../../core/contracts';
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
	private readonly statusEl: HTMLElement;
	private readonly modeButtons: Record<ViewMode, HTMLButtonElement>;
	private mode: ViewMode = 'split';
	/** How much of the width the source takes in the split view, in percent. */
	private sourceShare = 50;
	private timer: number | null = null;
	private disposed = false;

	constructor(options: {
		host: HTMLElement;
		decoded: DecodedText;
		ctx: Context;
		changed: () => void;
		basePath: string;
		mobile: boolean;
	}) {
		this.host = options.host;
		this.host.classList.add('anyview-html');
		const doc = documentOf(this.host);
		const bar = element(doc, 'div', { cls: 'anyview-html-toolbar', parent: this.host });
		this.modeButtons = {
			source: element(doc, 'button', { text: '源码', cls: 'anyview-button', parent: bar }),
			preview: element(doc, 'button', { text: '预览', cls: 'anyview-button', parent: bar }),
			split: element(doc, 'button', { text: '并排', cls: 'anyview-button', parent: bar }),
		};
		for (const mode of ['source', 'preview', 'split'] as ViewMode[]) {
			this.modeButtons[mode].addEventListener('click', () => this.setMode(mode), {
				signal: options.ctx.signal,
			});
		}
		this.statusEl = element(doc, 'div', { cls: 'anyview-status anyview-html-status', parent: this.host });
		this.statusEl.setAttribute('aria-live', 'polite');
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
			wrap: true,
			signal: options.ctx.signal,
		});
		this.preview = new HtmlPreview(this.previewHost, {
			ctx: options.ctx,
			basePath: options.basePath,
			mobile: options.mobile,
			onStatus: (message, tone) => {
				this.statusEl.textContent = message;
				if (tone === 'muted') this.statusEl.removeAttribute('data-tone');
				else this.statusEl.setAttribute('data-tone', tone);
			},
		});
		this.setMode(options.mobile ? 'preview' : 'split');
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
		for (const [key, button] of Object.entries(this.modeButtons)) {
			button.setAttribute('aria-pressed', String(key === mode));
		}
		if (mode === 'source') {
			this.clearTimer();
			// The preview keeps its page but is hidden; nothing in it runs that would need pausing.
			this.statusEl.textContent = '源码模式：预览已隐藏';
		} else {
			void this.runPreview();
		}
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
