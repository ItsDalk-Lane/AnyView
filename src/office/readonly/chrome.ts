import type { Display } from '../../core/contracts';
import { clear, documentOf, element } from '../../core/dom';

export type ReadonlyChrome = {
	root: HTMLElement;
	bar: HTMLElement;
	body: HTMLElement;
	footer: HTMLElement;
};

/** Shell shared by the read-only Office displays: a badge and a content area, with no editing controls. */
export function createReadonlyChrome(host: HTMLElement, label: string): ReadonlyChrome {
	const doc = documentOf(host);
	const root = element(doc, 'div', {
		cls: 'anyview-office-readonly',
		attr: { 'data-readonly': 'true' },
		parent: host,
	});
	const bar = element(doc, 'div', { cls: 'anyview-office-readonly-bar', parent: root });
	element(doc, 'span', { cls: 'anyview-readonly-badge', text: '只读预览', parent: bar });
	element(doc, 'span', { cls: 'anyview-office-readonly-title', text: label, parent: bar });
	const body = element(doc, 'div', { cls: 'anyview-office-readonly-body', parent: root });
	const footer = element(doc, 'div', { cls: 'anyview-office-readonly-footer', parent: root });
	return { root, bar, body, footer };
}

/** Applies inline styles through setProperty, keeping dynamic values out of markup strings. */
export function css(node: HTMLElement, styles: Record<string, string | null | undefined>): void {
	for (const [property, value] of Object.entries(styles)) {
		if (value === null || value === undefined) continue;
		node.style.setProperty(property, value);
	}
}

export function showWarnings(footer: HTMLElement, warnings: readonly string[]): void {
	if (warnings.length === 0) return;
	const doc = documentOf(footer);
	clear(footer);
	for (const warning of warnings.slice(0, 6)) {
		element(doc, 'p', { cls: 'anyview-warning', text: warning, parent: footer });
	}
	if (warnings.length > 6) {
		element(doc, 'p', { cls: 'anyview-muted', text: `另有 ${warnings.length - 6} 条提示`, parent: footer });
	}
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
