/**
 * Scribe S13: the `output` element a page's script writes its result into is kept as the element it is, with the attributes
 * that are allowed of it, in the page read from the source and in the tree the script's page shows afterwards.
 */
import { describe, expect, it } from 'vitest';
import { ResourceLoader } from '../../src/formats/html/resource';
import { sanitizeHtml, type SafeElement, type SafeNode } from '../../src/formats/html/sanitizer';
import { sanitizeRuntimeTree } from '../../src/formats/html/runtime';

function loader(): ResourceLoader {
	return new ResourceLoader({ allowRemote: false, readLocal: async () => null });
}

function findElement(nodes: SafeNode[], tag: string, id?: string): SafeElement | null {
	for (const node of nodes) {
		if (node.kind !== 'element') continue;
		if (node.tag === tag && (id === undefined || node.attrs.id === id)) return node;
		const found = findElement(node.children, tag, id);
		if (found) return found;
	}
	return null;
}

describe('the output element of a page (Scribe S13)', () => {
	it('S13.1 is kept as an element with what it is allowed to carry, and its handler is bound to it', () => {
		const doc = sanitizeHtml(
			`<!doctype html><p>试一试交互</p><button id="add">点我计数</button><output id="count" for="add" name="n" class="c" data-x="1" aria-live="polite" onclick="this.textContent='x'">0</output>
<input id="name"><script src="https://evil.example/x.js"></script><script>const c=document.getElementById('count');</script>`,
			'网页/01.html',
			loader(),
		);
		const output = findElement(doc.nodes, 'output', 'count');
		expect(output).not.toBeNull();
		if (!output) return;
		expect(output.tag).toBe('output');
		expect(output.attrs).toEqual({ id: 'count', for: 'add', name: 'n', class: 'c', 'data-x': '1', 'aria-live': 'polite' });
		expect(output.children).toEqual([{ kind: 'text', text: '0' }]);
		// The click it was given in the source is one of the bound handlers, on that element; no attribute carries code.
		expect(doc.handlers).toEqual([{ element: output.id, type: 'click', code: "this.textContent='x'" }]);
		expect(doc.warnings).toEqual(['外部脚本已跳过（始终不加载）']);
		expect(doc.warnings.some((one) => one.includes('未知元素 output'))).toBe(false);
		expect(doc.scripts).toHaveLength(1);
		expect(doc.scripts[0]!.code).toContain("getElementById('count')");
	});

	it('S13.2 carries nothing that loads or goes anywhere, and what it is not allowed stays off it', () => {
		const doc = sanitizeHtml(
			'<output id="o" formaction="https://evil.example/" src="https://evil.example/x" style="color:red" data-anyview-link="x">1</output>',
			'网页/o.html',
			loader(),
		);
		const output = findElement(doc.nodes, 'output', 'o');
		expect(output?.attrs).toEqual({ id: 'o', style: 'color:red' });
	});

	it('S13.4 an element that is not on the list is still shown by its content only, and said so', () => {
		const doc = sanitizeHtml('<p>前</p><custom-tag id="x" onclick="alert(1)">里面的字</custom-tag><p>后</p>', '网页/c.html', loader());
		expect(findElement(doc.nodes, 'custom-tag')).toBeNull();
		expect(doc.handlers).toEqual([]);
		expect(doc.warnings).toEqual(['未知元素 custom-tag 已按内容展开']);
		const texts: string[] = [];
		const walk = (nodes: SafeNode[]): void => {
			for (const node of nodes) {
				if (node.kind === 'text') texts.push(node.text);
				else walk(node.children);
			}
		};
		walk(doc.nodes);
		expect(texts.join('')).toBe('前里面的字后');
	});

	it('S13.3 stays an element in the tree the script shows afterwards, with the text the script put in it', () => {
		const tree: SafeNode[] = [
			{ kind: 'element', id: 7, tag: 'output', attrs: { id: 'count', for: 'add', 'data-anyview-link': 'no', formaction: '/x' }, children: [{ kind: 'text', text: '3' }] },
		];
		const { nodes: kept, warnings } = sanitizeRuntimeTree(tree, loader());
		const output = findElement(kept, 'output');
		expect(output?.tag).toBe('output');
		// Its own id stays, so that the page keeps showing the same element as the script's page holds.
		expect(output?.id).toBe(7);
		expect(output?.attrs).toEqual({ id: 'count', for: 'add' });
		expect(output?.children).toEqual([{ kind: 'text', text: '3' }]);
		expect(warnings).toEqual([]);
	});
});
