/**
 * Small DOM helpers so format code works both inside Obsidian and in a plain
 * browser test page. The owner document is always explicit to support pop-out
 * windows on desktop.
 */

export type ElementOptions = {
	cls?: string;
	text?: string;
	attr?: Record<string, string | number | boolean>;
	parent?: HTMLElement;
};

export function element<K extends keyof HTMLElementTagNameMap>(
	doc: Document,
	tag: K,
	options: ElementOptions = {},
): HTMLElementTagNameMap[K] {
	const node = doc.createElement(tag);
	if (options.cls) node.className = options.cls;
	if (options.text !== undefined) node.textContent = options.text;
	if (options.attr) {
		for (const [name, value] of Object.entries(options.attr)) {
			node.setAttribute(name, String(value));
		}
	}
	if (options.parent) options.parent.appendChild(node);
	return node;
}

export function setText(node: HTMLElement, text: string): void {
	node.textContent = text;
}

export function clear(node: Element): void {
	while (node.firstChild) node.removeChild(node.firstChild);
}

export function addClass(node: HTMLElement, name: string): void {
	node.classList.add(name);
}

export function removeClass(node: HTMLElement, name: string): void {
	node.classList.remove(name);
}

export function hasClass(node: HTMLElement, name: string): boolean {
	return node.classList.contains(name);
}

export function toggleClass(node: HTMLElement, name: string, force?: boolean): boolean {
	if (force === undefined) return node.classList.toggle(name);
	node.classList.toggle(name, force);
	return force;
}

export function documentOf(host: HTMLElement): Document {
	return host.ownerDocument;
}

/**
 * Whether a node is an element — one with a tag, when a tag is given — whichever window the node belongs to. An element of a window
 * apart, as a pop-out's, is no instance of this window's `Element` or `HTMLInputElement`, and an `instanceof` against them says no
 * there; the node's kind and tag are read instead, which is the same in every window.
 */
export function isElement<K extends keyof HTMLElementTagNameMap>(node: unknown, tag: K): node is HTMLElementTagNameMap[K];
export function isElement(node: unknown): node is Element;
export function isElement(node: unknown, tag?: string): boolean {
	if (typeof node !== 'object' || node === null || (node as { nodeType?: unknown }).nodeType !== 1) return false;
	return tag === undefined || (node as Element).tagName === tag.toUpperCase();
}
