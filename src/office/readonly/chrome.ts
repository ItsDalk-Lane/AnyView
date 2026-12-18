import type { Display } from '../../core/contracts';
import { clear, documentOf, element } from '../../core/dom';

export type ReadonlyChrome = {
	root: HTMLElement;
	body: HTMLElement;
};

/**
 * Shell shared by the read-only Office displays: the content alone. That it is read-only is said by
 * the tab's header lock and its status bar; warnings appear only when there are some.
 */
export function createReadonlyChrome(host: HTMLElement): ReadonlyChrome {
	const doc = documentOf(host);
	const root = element(doc, 'div', {
		cls: 'anyview-office-readonly',
		attr: { 'data-readonly': 'true' },
		parent: host,
	});
	const body = element(doc, 'div', { cls: 'anyview-office-readonly-body', parent: root });
	return { root, body };
}

/** Applies inline styles through setProperty, keeping dynamic values out of markup strings. */
export function css(node: HTMLElement, styles: Record<string, string | null | undefined>): void {
	for (const [property, value] of Object.entries(styles)) {
		if (value === null || value === undefined) continue;
		node.style.setProperty(property, value);
	}
}

/** A thin banner at the top of the content, only when the document has something to say; nothing otherwise. */
export function showWarnings(root: HTMLElement, warnings: readonly string[]): void {
	if (warnings.length === 0) return;
	const doc = documentOf(root);
	const banner = element(doc, 'div', { cls: 'anyview-banner anyview-office-warnings' });
	root.insertBefore(banner, root.firstChild);
	const lines = warnings.slice(0, 6).map((warning) => `⚠ ${warning}`);
	if (warnings.length > 6) lines.push(`另有 ${warnings.length - 6} 条提示`);
	element(doc, 'span', { text: lines.join('　'), parent: banner });
}

export class SimpleReadonlyDisplay implements Display {
	private disposed = false;

	constructor(
		private readonly root: HTMLElement,
		private readonly onDispose: () => void,
		private readonly onResize: () => void = () => undefined,
	) {}

	dispose(): void {
		if (this.disposed) return;
		this.disposed = true;
		this.onDispose();
		clear(this.root);
		this.root.remove();
	}

	resize(): void {
		if (!this.disposed) this.onResize();
	}
}
