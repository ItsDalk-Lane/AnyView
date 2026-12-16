import { sanitizeRuntimeStyle } from './css';
import {
	BLOCK_TAGS,
	allowedAttrsFor,
	isFormControl,
	resourceKindFor,
	type SafeElement,
	type SafeNode,
} from './sanitizer';
import type { ResourceLoader } from './resource';

export type RuntimeNode =
	| { kind: 'text'; text?: string }
	| {
			kind: 'element';
			id?: number;
			tag?: string;
			attrs?: Record<string, string>;
			value?: string;
			checked?: boolean;
			children?: RuntimeNode[];
	  };

const MAX_NODES = 5000;
const MAX_DEPTH = 64;
const MAX_TEXT_BYTES = 1024 * 1024;
const MAX_ATTRS = 60;
const MAX_ATTR_LENGTH = 4096;
const MAX_STYLE_LENGTH = 64 * 1024;

/**
 * Re-validates the plain tree returned by the QuickJS worker. Everything the
 * worker sends is untrusted input; no new URL may be introduced here.
 */
export function sanitizeRuntimeTree(
	root: RuntimeNode[],
	loader: ResourceLoader,
): { nodes: SafeNode[]; warnings: string[] } {
	const warnings: string[] = [];
	let nodes = 0;
	let textBytes = 0;
	let maxDepth = 0;

	const visit = (input: RuntimeNode, depth: number): SafeNode[] => {
		if (!input || typeof input !== 'object') return [];
		if (depth > MAX_DEPTH || nodes >= MAX_NODES) {
			if (warnings.length < 20) warnings.push('脚本输出超过结构深度或节点数量限制');
			return [];
		}
		maxDepth = Math.max(maxDepth, depth);
		if (input.kind === 'text') {
			const text = typeof input.text === 'string' ? input.text : '';
			textBytes += text.length;
			if (textBytes > MAX_TEXT_BYTES) {
				if (warnings.length < 20) warnings.push('脚本输出文本超过限制');
				return [];
			}
			return text.length > 0 ? [{ kind: 'text', text }] : [];
		}
		if (input.kind !== 'element') return [];
		nodes++;
		const rawTag = typeof input.tag === 'string' ? input.tag.toLowerCase() : '';
		if (rawTag === 'script' || rawTag === 'style' || rawTag === 'link' || rawTag === 'meta' || rawTag === 'base') {
			return [];
		}
		if (!BLOCK_TAGS.has(rawTag)) {
			// Unwrap unknown runtime elements so their safe text survives.
			const children = Array.isArray(input.children)
				? input.children.flatMap((child) => visit(child, depth + 1))
				: [];
			return children;
		}
		const attrs: Record<string, string> = {};
		const rawAttrs = input.attrs && typeof input.attrs === 'object' ? input.attrs : {};
		let attrCount = 0;
		for (const [name, value] of Object.entries(rawAttrs)) {
			if (typeof value !== 'string' || attrCount++ > MAX_ATTRS) continue;
			const lower = name.toLowerCase();
		 if (value.length > MAX_ATTR_LENGTH) continue;
			if (lower.startsWith('on') || lower.includes(':')) continue;
			if (lower === 'style') {
				const safe = sanitizeRuntimeStyle(value, (key) => Boolean(loader.url(key)));
				if (safe.trim()) attrs.style = safe;
				continue;
			}
			if (lower === 'href') {
				if (value.startsWith('#')) attrs.href = value;
				continue;
			}
		 if (lower === 'srcset' || lower === 'autofocus' || lower === 'autoplay' || lower === 'download') continue;
			const resourceKind = resourceKindFor(rawTag, lower);
			if (resourceKind) {
				if (!value.startsWith('res:') || !loader.url(value.slice(4))) continue;
				attrs[lower] = value;
				continue;
			}
			if (!allowedAttrsFor(rawTag, lower)) continue;
			attrs[lower] = value;
		}
		const children = Array.isArray(input.children)
			? input.children.flatMap((child) => visit(child, depth + 1))
			: [];
		const safe: SafeElement = {
			kind: 'element',
			id: typeof input.id === 'number' && input.id > 0 ? input.id : -1,
			tag: rawTag,
			attrs,
			children,
		};
		if (isFormControl(rawTag) && typeof input.value === 'string' && input.value.length <= MAX_ATTR_LENGTH) {
			safe.value = input.value;
		}
		if (rawTag === 'input' && typeof input.checked === 'boolean') safe.checked = input.checked;
		return [safe];
	};

	if (maxDepth > MAX_DEPTH) warnings.push('脚本输出层级超过限制');
	return { nodes: root.flatMap((node) => visit(node, 0)), warnings };
}

export const RUNTIME_TREE_LIMITS = {
	MAX_NODES,
	MAX_DEPTH,
	MAX_TEXT_BYTES,
	MAX_ATTR_LENGTH,
	MAX_STYLE_LENGTH,
};
