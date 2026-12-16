import { parse, DefaultTreeAdapterTypes } from 'parse5';
import { AppError } from '../../core/contracts';
import { sanitizeInlineStyle, type StyleSource } from './css';
import { ResourceLoader } from './resource';

type P5Node = DefaultTreeAdapterTypes.Node;
type P5Element = DefaultTreeAdapterTypes.Element;
type P5Text = DefaultTreeAdapterTypes.TextNode;

const HTML_NAMESPACE = 'http://www.w3.org/1999/xhtml';

export type SafeText = { kind: 'text'; text: string };
export type SafeElement = {
	kind: 'element';
	id: number;
	tag: string;
	attrs: Record<string, string>;
	children: SafeNode[];
	/** Runtime form state that is not persisted in attributes. */
	value?: string;
	checked?: boolean;
};
export type SafeNode = SafeText | SafeElement;

export type ScriptSource = {
	id: number;
	kind: 'classic' | 'module';
	code: string;
	/** Last emitted element id before this script; 0 means before any node. */
	position: number;
};

export type EventBinding = { element: number; type: string; code: string };

export type SafeDocument = {
	nodes: SafeNode[];
	scripts: ScriptSource[];
	handlers: EventBinding[];
	styles: StyleSource[];
	warnings: string[];
	/** Number of elements assigned stable ids. */
	elementCount: number;
};

export const BLOCK_TAGS = new Set([
	'html', 'body', 'div', 'span', 'p', 'a', 'br', 'hr', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6',
	'ul', 'ol', 'li', 'table', 'thead', 'tbody', 'tfoot', 'tr', 'td', 'th', 'caption',
	'colgroup', 'col', 'section', 'article', 'aside', 'header', 'footer', 'main', 'nav',
	'figure', 'figcaption', 'blockquote', 'pre', 'code', 'strong', 'b', 'em', 'i', 'u',
	'font', 'article', 'abbr', 'address', 'kbd', 'mark', 'q', 's', 'small', 'sub', 'sup',
	'var', 'del', 'ins', 'dl', 'dt', 'dd', 'details', 'summary', 'label', 'button',
	'input', 'textarea', 'select', 'option', 'optgroup', 'fieldset', 'legend', 'form',
	'img', 'audio', 'video', 'source', 'track', 'picture', 'time', 'wbr', 'center',
	'strike', 'pre', 'ruby', 'rt', 'rp',
	// What a page's script shows as its result. It is kept as the element it is — unwrapped, the script would find nothing to write into.
	'output',
]);

const REPLACEMENT_TAGS: Record<string, string> = {
	svg: '[SVG 图形已省略：未验证的外来图形不进入显示页]',
	math: '[数学公式已省略]',
	iframe: '[嵌套网页已省略]',
	object: '[嵌入对象已省略]',
	embed: '[嵌入对象已省略]',
	frame: '[嵌套网页已省略]',
	canvas: '[画布对象已省略]',
};

const RESOURCE_ATTRS: Record<string, { attr: string; kind: 'image' | 'media' }[]> = {
	img: [{ attr: 'src', kind: 'image' }],
	video: [{ attr: 'src', kind: 'media' }, { attr: 'poster', kind: 'image' }],
	audio: [{ attr: 'src', kind: 'media' }],
	source: [{ attr: 'src', kind: 'media' }],
	track: [{ attr: 'src', kind: 'media' }],
	input: [],
};

const GENERAL_ATTRS = new Set([
	'class', 'id', 'title', 'dir', 'lang', 'role', 'style', 'hidden', 'translate',
]);

const TAG_ATTRS: Record<string, Set<string>> = {
	a: new Set([]),
	img: new Set(['alt', 'width', 'height', 'loading']),
	audio: new Set(['controls', 'loop', 'muted', 'preload']),
	video: new Set(['controls', 'loop', 'muted', 'preload', 'width', 'height']),
	source: new Set(['type', 'media']),
	track: new Set(['kind', 'srclang', 'label', 'default']),
	input: new Set([
		'type', 'value', 'checked', 'disabled', 'placeholder', 'readonly', 'required',
		'name', 'min', 'max', 'step', 'multiple', 'pattern', 'size', 'maxlength',
	]),
	button: new Set(['type', 'disabled', 'value', 'name']),
	textarea: new Set(['rows', 'cols', 'placeholder', 'readonly', 'disabled', 'required', 'maxlength', 'name']),
	select: new Set(['multiple', 'size', 'disabled', 'required', 'name']),
	option: new Set(['value', 'selected', 'disabled', 'label']),
	optgroup: new Set(['label', 'disabled']),
	table: new Set(['width', 'height', 'border', 'cellpadding', 'cellspacing']),
	td: new Set(['colspan', 'rowspan', 'width', 'height', 'align', 'valign']),
	th: new Set(['colspan', 'rowspan', 'width', 'height', 'align', 'valign', 'scope']),
	tr: new Set(['align', 'valign']),
	col: new Set(['span', 'width']),
	colgroup: new Set(['span', 'width']),
	form: new Set([]),
	fieldset: new Set(['disabled']),
	// What says which controls an output is the result of, and its name; nothing in it loads or goes anywhere.
	output: new Set(['for', 'name', 'form']),
};

export const EVENT_TYPES = new Set([
	'click', 'dblclick', 'input', 'change', 'submit', 'keydown', 'keyup', 'keypress',
	'focus', 'blur', 'mousedown', 'mouseup', 'mousemove', 'mouseover', 'mouseout',
	'mouseenter', 'mouseleave', 'pointerdown', 'pointerup', 'pointermove',
	'touchstart', 'touchend', 'touchmove', 'reset', 'load', 'error', 'scroll',
]);

const MAX_SCRIPT_BYTES = 512 * 1024;
const MAX_TOTAL_SCRIPT_BYTES = 2 * 1024 * 1024;
const MAX_HANDLER_BYTES = 32 * 1024;
const MAX_SCRIPT_COUNT = 100;

let nextSafeId = 1;

function attrOf(element: P5Element, name: string): string | null {
	const attr = element.attrs.find((item) => item.name.toLowerCase() === name);
	return attr?.value ?? null;
}

function childrenOf(node: P5Node): P5Node[] {
	const withChildren = node as P5Node & { childNodes?: P5Node[]; content?: { childNodes?: P5Node[] } };
	if (withChildren.content?.childNodes) return withChildren.content.childNodes;
	return withChildren.childNodes ?? [];
}

function isText(node: P5Node): node is P5Text {
	return node.nodeName === '#text';
}

function isElement(node: P5Node): node is P5Element {
	return 'tagName' in node && typeof node.tagName === 'string';
}

function textContent(node: P5Node): string {
	if (isText(node)) return node.value;
	let result = '';
	for (const child of childrenOf(node)) result += textContent(child);
	return result;
}

function scriptKind(type: string | null): 'classic' | 'module' | null {
	if (!type) return 'classic';
	const normalized = type.trim().toLowerCase();
	if (normalized === 'module') return 'module';
	if (/^(text|application)\/(x-)?(javascript|ecmascript)$/.test(normalized)) return 'classic';
	return null;
}

/**
 * Converts an untrusted HTML tree into a whitelisted plain tree. Scripts are
 * separated from display nodes; external scripts are never read.
 */
export function sanitizeHtml(
	source: string,
	basePath: string,
	loader: ResourceLoader,
): SafeDocument {
	let root: P5Node;
	try {
		root = parse(source, { sourceCodeLocationInfo: false });
	} catch (error) {
		throw new AppError('format-mismatch', 'HTML 无法解析', error);
	}
	nextSafeId = 1;
	const document: SafeDocument = {
		nodes: [],
		scripts: [],
		handlers: [],
		styles: [],
		warnings: [],
		elementCount: 0,
	};
	let scriptBytes = 0;
	// Sequence counts element open/close events so the virtual machine can run
	// classic scripts immediately at their parse position.
	let sequence = 0;

	const addWarning = (message: string) => {
		if (document.warnings.length < 40) document.warnings.push(message);
	};

	const visitText = (node: P5Text, target: SafeNode[]): void => {
		if (node.value.length === 0) return;
		target.push({ kind: 'text', text: node.value });
	};

	const sanitizeElement = (element: P5Element, target: SafeNode[], head: StyleSource[]): void => {
		const tag = element.tagName.toLowerCase();
		if (tag === 'script') {
			const src = attrOf(element, 'src');
			if (src) {
				addWarning('外部脚本已跳过（始终不加载）');
				return;
			}
			const kind = scriptKind(attrOf(element, 'type'));
			if (!kind) {
				addWarning('非 JavaScript 类型的脚本作为数据忽略');
				return;
			}
			const code = textContent(element);
			const size = new TextEncoder().encode(code).length;
			scriptBytes += size;
			if (size > MAX_SCRIPT_BYTES || scriptBytes > MAX_TOTAL_SCRIPT_BYTES || document.scripts.length >= MAX_SCRIPT_COUNT) {
				addWarning('内联脚本超过预算，已跳过该段');
				return;
			}
			document.scripts.push({ id: nextSafeId, kind, code, position: sequence });
			return;
		}
		if (tag === 'style') {
			head.push({
				kind: 'inline',
				css: textContent(element),
				basePath,
				origin: 'style',
			});
			return;
		}
		if (tag === 'link') {
			const rel = (attrOf(element, 'rel') ?? '').toLowerCase();
			const href = attrOf(element, 'href');
			if (rel.split(/\s+/).includes('stylesheet') && href) {
				head.push({ kind: 'link', spec: href, basePath, origin: 'link' });
			} else if (rel) {
				addWarning(`链接类型 ${rel} 不会加载`);
			}
			return;
		}
		if (tag === 'base' || tag === 'meta' || tag === 'title') {
			if (tag === 'base') addWarning('base 标签已忽略');
			return;
		}
		if (tag === 'template') {
			addWarning('模板内容不会激活');
			return;
		}
		if (tag === 'noscript') {
			// Without script this branch is normally unwrapped by the parser; keep
			// its text content as a paragraph for predictable display.
			const text = textContent(element).trim();
			if (text) {
				const id = nextSafeId++;
				document.elementCount++;
				sequence += 2;
				target.push({
					kind: 'element',
					id,
					tag: 'p',
					attrs: {},
					children: [{ kind: 'text', text }],
				});
			}
			return;
		}
		if (REPLACEMENT_TAGS[tag]) {
			addWarning(`${tag} 已替换为替代文字`);
			const id = nextSafeId++;
			document.elementCount++;
			sequence += 2;
			target.push({
				kind: 'element',
				id,
				tag: 'span',
				attrs: { class: 'anyview-unsupported' },
				children: [{ kind: 'text', text: REPLACEMENT_TAGS[tag] }],
			});
			return;
		}
		if (!BLOCK_TAGS.has(tag)) {
			// Unknown elements are unwrapped so their text is not lost.
			addWarning(`未知元素 ${tag} 已按内容展开`);
			for (const child of childrenOf(element)) sanitizeNode(child, target, head);
			return;
		}
		const id = nextSafeId++;
		document.elementCount++;
		const safe: SafeElement = { kind: 'element', id, tag, attrs: {}, children: [] };
		const allow = TAG_ATTRS[tag] ?? new Set<string>();
		for (const attr of element.attrs) {
			const name = attr.name.toLowerCase();
		 const value = attr.value;
			if (name.startsWith('on')) {
				const type = name.slice(2);
				const code = value.trim();
				if (type && EVENT_TYPES.has(type) && code.length <= MAX_HANDLER_BYTES) {
					document.handlers.push({ element: id, type, code });
				} else if (code) {
					addWarning(`内联事件 ${name} 已移除`);
				}
				continue;
			}
			if (name.includes(':') || name.startsWith('xmlns')) continue;
			if (name === 'autofocus' || name === 'autoplay' || name === 'download' || name === 'srcdoc' || name === 'ping') continue;
			// A page's own data attributes are plain text; the host's prefix stays its own.
			if (name.startsWith('aria-') || (name.startsWith('data-') && !name.startsWith('data-anyview'))) {
				safe.attrs[name] = value;
				continue;
			}
			if (GENERAL_ATTRS.has(name)) {
				if (name === 'style') continue;
				safe.attrs[name] = value;
				continue;
			}
			if (name === 'style') continue;
			if (tag === 'a' && name === 'href') {
				if (value.startsWith('#')) safe.attrs.href = value;
				else {
					safe.attrs['data-anyview-link'] = value;
					addWarning('外部或相对链接只显示文字，不会触发跳转');
				}
				continue;
			}
			if (tag === 'form' && (name === 'action' || name === 'method' || name === 'enctype' || name === 'target')) continue;
			if ((tag === 'button' || tag === 'input') && (name === 'formaction' || name === 'formmethod' || name === 'formtarget' || name === 'formnovalidate' || name === 'form' || name === 'formmethod')) continue;
		 if ((tag === 'input' || tag === 'select' || tag === 'textarea') && name === 'form') continue;
			if (tag === 'input' && name === 'src') continue;
			if (tag === 'input' && name === 'type' && (value.toLowerCase() === 'file' || value.toLowerCase() === 'password')) {
				addWarning('文件或密码输入已移除');
				return;
			}
			if (name === 'srcset') {
				addWarning('srcset 暂不加载，使用 src');
				continue;
			}
			if (allow.has(name)) safe.attrs[name] = value;
		}
		const styleText = attrOf(element, 'style');
		if (styleText) {
			const processed = sanitizeInlineStyle(styleText, basePath, loader, `element-${id}`);
			if (processed.trim()) safe.attrs.style = processed;
		}
		const resourceAttrs = RESOURCE_ATTRS[tag] ?? [];
		for (const resource of resourceAttrs) {
			const value = attrOf(element, resource.attr);
			if (!value) continue;
			const key = loader.register(resource.kind, value, basePath, `element-${id}`);
			safe.attrs[resource.attr] = `res:${key}`;
		}
		if (tag === 'input' && (attrOf(element, 'type') ?? '').toLowerCase() === 'file') {
			addWarning('文件输入已移除');
			return;
		}
		sequence += 1;
		target.push(safe);
		for (const child of childrenOf(element)) sanitizeNode(child, safe.children, head);
		sequence += 1;
	};

	const sanitizeNode = (node: P5Node, target: SafeNode[], head: StyleSource[]): void => {
		if (isText(node)) {
			visitText(node, target);
			return;
		}
		if (!isElement(node)) {
			// Comments, doctypes and processing instructions are dropped.
			if (node.nodeName === '#comment') return;
			for (const child of childrenOf(node)) sanitizeNode(child, target, head);
			return;
		}
		if (node.namespaceURI && String(node.namespaceURI) !== HTML_NAMESPACE) {
			const tag = node.tagName.toLowerCase();
			const label = REPLACEMENT_TAGS[tag] ?? '[非 HTML 图形元素已省略]';
			addWarning(`${tag} 已替换为替代文字`);
			const id = nextSafeId++;
			document.elementCount++;
			sequence += 2;
			target.push({
				kind: 'element',
				id,
				tag: 'span',
				attrs: { class: 'anyview-unsupported' },
				children: [{ kind: 'text', text: label }],
			});
			return;
		}
		sanitizeElement(node, target, head);
	};

	for (const child of childrenOf(root)) {
		if (isElement(child) && child.tagName.toLowerCase() === 'html') {
			for (const inner of childrenOf(child)) {
				if (!isElement(inner)) continue;
				const tag = inner.tagName.toLowerCase();
				if (tag === 'head') {
					for (const headChild of childrenOf(inner)) sanitizeNode(headChild, [], document.styles);
				} else if (tag === 'body') {
					for (const bodyChild of childrenOf(inner)) sanitizeNode(bodyChild, document.nodes, document.styles);
				} else {
					sanitizeNode(inner, document.nodes, document.styles);
				}
			}
		} else {
			sanitizeNode(child, document.nodes, document.styles);
		}
	}
	return document;
}

/** The address an attribute shows as: a resource key becomes the plugin's temporary address, or none when missing. */
export function displayAddress(value: string, resolve: (key: string) => string | null): string | null {
	return value.startsWith('res:') ? resolve(value.slice(4)) : value;
}

/** Renders plain safe nodes into a page with textContent, never innerHTML. */
export function createSafeDomNode(
	doc: Document,
	node: SafeNode,
	resolve: (key: string) => string | null,
): Node {
	if (node.kind === 'text') return doc.createTextNode(node.text);
	const element = doc.createElement(node.tag);
	applyAttrs(element, node, resolve, false);
	setControlState(element, node);
	element.setAttribute('data-av-id', String(node.id));
	for (const child of node.children) {
		element.appendChild(createSafeDomNode(doc, child, resolve));
	}
	return element;
}

/**
 * Gives an element exactly the attributes of a safe node, changing only
 * those that differ. `live` marks a control already on the page that a user
 * may be typing into.
 */
export function applyAttrs(element: HTMLElement, node: SafeElement, resolve: (key: string) => string | null, live: boolean): void {
	for (const { name } of Array.from(element.attributes)) {
		if (name !== 'data-av-id' && !(name in node.attrs)) element.removeAttribute(name);
	}
	for (const [name, value] of Object.entries(node.attrs)) {
		// A live text control's value is its state, not its attribute: rewriting
		// the attribute would send the caret to the end. The value arrives as state below.
		if (live && node.tag === 'input' && name === 'value') continue;
		const address = displayAddress(value, resolve);
		if (address === null) {
			if (node.tag === 'img' && name === 'src') element.setAttribute('data-anyview-missing', '1');
			element.removeAttribute(name);
			continue;
		}
		// An unchanged attribute is left alone: resetting one can undo what the user is typing.
		if (element.getAttribute(name) !== address) element.setAttribute(name, address);
	}
}

/** Gives a new control the value and checked state the script's page holds. */
export function setControlState(element: HTMLElement, node: SafeElement): void {
	const control = element as HTMLInputElement;
	if (node.value !== undefined && isFormControl(node.tag)) control.value = node.value;
	if (node.checked !== undefined && node.tag === 'input') control.checked = node.checked;
}

/** The value and checked state in which a control on the page differs from the script's page. */
export function controlChanges(element: HTMLElement, node: SafeElement): { value?: string; checked?: boolean } {
	const control = element as HTMLInputElement;
	const changes: { value?: string; checked?: boolean } = {};
	if (node.value !== undefined && isFormControl(node.tag) && control.value !== node.value) changes.value = node.value;
	if (node.checked !== undefined && node.tag === 'input' && control.checked !== node.checked) changes.checked = node.checked;
	return changes;
}

export function isFormControl(tag: string): boolean {
	return tag === 'input' || tag === 'textarea' || tag === 'select';
}

export function allowedAttrsFor(tag: string, name: string): boolean {
	if (name.startsWith('on') || name.includes(':')) return false;
	if (name.startsWith('aria-')) return true;
	// The same rule as for source: a page's own data attributes pass, the host's prefix does not.
	if (name.startsWith('data-')) return !name.startsWith('data-anyview');
	if (GENERAL_ATTRS.has(name)) return name !== 'style';
	if (RESOURCE_ATTRS[tag]?.some((item) => item.attr === name)) return true;
	return TAG_ATTRS[tag]?.has(name) ?? false;
}

export function resourceKindFor(tag: string, attr: string): 'image' | 'media' | null {
	return RESOURCE_ATTRS[tag]?.find((item) => item.attr === attr)?.kind ?? null;
}
