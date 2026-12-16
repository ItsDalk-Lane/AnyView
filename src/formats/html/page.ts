import { AppError } from '../../core/contracts';
import { createSafeDomNode, type SafeNode } from './sanitizer';

export const IFRAME_CSP =
	"default-src 'none'; script-src 'none'; connect-src 'none'; object-src 'none'; " +
	"frame-src 'none'; base-uri 'none'; form-action 'none'; style-src 'unsafe-inline'; " +
	"img-src blob: data:; font-src blob:; media-src blob:";

const SHELL = `<!doctype html><html><head><meta charset="utf-8">
<meta http-equiv="Content-Security-Policy" content="${IFRAME_CSP}">
</head><body></body></html>`;

const BASE_CSS = `
:root { color-scheme: light dark; }
html, body { margin: 0; padding: 0; }
body {
  min-height: 100%;
  padding: 12px;
  box-sizing: border-box;
  font: 16px/1.5 system-ui, -apple-system, "Segoe UI", sans-serif;
  color: CanvasText;
  background: Canvas;
  overflow-wrap: anywhere;
}
img { max-width: 100%; height: auto; }
img[data-anyview-missing] {
  min-width: 48px; min-height: 24px;
  border: 1px dashed currentColor;
  opacity: .55;
}
table { border-collapse: collapse; max-width: 100%; }
`;

type Resolver = (key: string) => string | null;

/**
 * A sandboxed, script-disabled display page: the frame has no script
 * permission, its policy allows no script source, and the tree it is given
 * has already had its scripts and event handlers removed. The host builds
 * every node itself through the DOM, so nothing of the file is ever parsed as
 * markup by the page, let alone run.
 */
export class SandboxPage {
	readonly iframe: HTMLIFrameElement;
	private doc: Document | null = null;
	private disposed = false;
	private baseStyle: HTMLStyleElement | null = null;
	private readonly sourceStyles: HTMLStyleElement[] = [];

	constructor(host: HTMLElement, height?: number) {
		const doc = host.ownerDocument;
		this.iframe = doc.createElement('iframe');
		this.iframe.setAttribute('sandbox', 'allow-same-origin');
		this.iframe.setAttribute('referrerpolicy', 'no-referrer');
		this.iframe.setAttribute('title', 'HTML 预览');
		this.iframe.setAttribute('srcdoc', SHELL);
		this.iframe.className = 'anyview-html-frame';
		if (height) this.iframe.style.height = `${height}px`;
		host.appendChild(this.iframe);
	}

	async mount(): Promise<void> {
		if (this.doc) return;
		await new Promise<void>((resolve, reject) => {
			const timer = window.setTimeout(() => reject(new AppError('engine-unavailable', '沙箱页面未完成加载')), 5000);
			this.iframe.addEventListener('load', () => {
				window.clearTimeout(timer);
				resolve();
			}, { once: true });
		});
		if (this.disposed) return;
		const doc = this.iframe.contentDocument;
		if (!doc) throw new AppError('engine-unavailable', '无法访问沙箱页面：设备可能不支持同源沙箱');
		this.doc = doc;
		this.doc.addEventListener('submit', (event) => {
			// Forms stay local; nothing may be sent.
			event.preventDefault();
		}, true);
	}

	/** Shows `nodes` as the whole page under `cssTexts`; a page shown before is replaced. */
	render(nodes: readonly SafeNode[], cssTexts: readonly string[], resolve: Resolver): void {
		const doc = this.doc;
		if (!doc) return;
		this.renderStyles(cssTexts);
		while (doc.body.firstChild) doc.body.removeChild(doc.body.firstChild);
		for (const node of nodes) doc.body.appendChild(createSafeDomNode(doc, node, resolve));
	}

	/** Keeps the page's styles, replacing only a style sheet whose text changed. */
	private renderStyles(cssTexts: readonly string[]): void {
		const doc = this.doc;
		if (!doc) return;
		const head = doc.head;
		if (!this.baseStyle) {
			const base = doc.createElement('style');
			base.setAttribute('data-anyview', 'base');
			base.textContent = BASE_CSS;
			head.appendChild(base);
			this.baseStyle = base;
		}
		for (const [index, text] of cssTexts.entries()) {
			let style = this.sourceStyles[index];
			if (!style) {
				style = doc.createElement('style');
				style.setAttribute('data-anyview', 'source');
				head.appendChild(style);
				this.sourceStyles[index] = style;
			}
			if (style.textContent !== text) style.textContent = text;
		}
		for (const extra of this.sourceStyles.splice(cssTexts.length)) extra.remove();
	}

	dispose(): void {
		if (this.disposed) return;
		this.disposed = true;
		this.doc = null;
		this.baseStyle = null;
		this.sourceStyles.length = 0;
		this.iframe.remove();
	}
}
