/**
 * The clean tab: the view never shadows the host's own header title, the tab shows the name without
 * its extension, a name with a repeated extension is repaired to one, and the text editor is the
 * content alone — no toolbar, no status row, a floating find panel and a status-bar report.
 */
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { parseHTML } from 'linkedom';
import { duplicateExtensionFix } from '../../src/core/vault';
import { TextEditor } from '../../src/formats/text/editor';
import type { DecodedText } from '../../src/core/text';

const root = join(import.meta.dirname, '../..');
const read = (path: string): string => readFileSync(join(root, path), 'utf8');

function makeHost(): HTMLElement {
	const { document } = parseHTML('<!doctype html><html><body><div id="host"></div></body></html>');
	return document.getElementById('host') as unknown as HTMLElement;
}

const decoded = (text: string, canEncode = true): DecodedText => ({
	text,
	encoding: canEncode ? 'utf-8' : 'gb18030',
	bom: new Uint8Array(0),
	canEncode,
	ambiguous: false,
});

function makeEditor(text: string, options: { readOnly?: boolean } = {}): { editor: TextEditor; host: HTMLElement } {
	const host = makeHost();
	const editor = new TextEditor({
		host,
		decoded: decoded(text, !options.readOnly),
		code: false,
		changed: () => undefined,
		wrap: true,
		signal: new AbortController().signal,
		readOnly: options.readOnly,
	});
	return { editor, host };
}

describe('the view keeps the host’s own header', () => {
	it('never declares a titleEl of its own, and shows the basename on the tab', () => {
		const source = read('src/host/view.ts');
		expect(source).not.toMatch(/private\s+titleEl/);
		expect(source).not.toMatch(/this\.titleEl\s*=/);
		expect(source).toMatch(/getDisplayText\(\): string \{\s*\/\/[^\n]*\n\s*\/\/[^\n]*\n\s*return this\.file\?\.basename/);
	});

	it('hides the tab icon only in the main area, keeping it for the sidebar and stacked tabs', () => {
		const css = read('styles.css');
		expect(css).toContain('.mod-root .workspace-tab-header[data-type="anyview-file"] .workspace-tab-header-inner-icon');
	});
});

describe('repairing a name with a repeated extension', () => {
	it('takes away every repeat but one, and keeps the folder', () => {
		expect(duplicateExtensionFix('文档/01-普通文章.txt.txt.txt')).toEqual({
			from: '文档/01-普通文章.txt.txt.txt',
			to: '文档/01-普通文章.txt',
		});
		expect(duplicateExtensionFix('a.csv.csv')).toEqual({ from: 'a.csv.csv', to: 'a.csv' });
	});

	it('leaves a name with one extension, none, or different extensions alone', () => {
		expect(duplicateExtensionFix('a.txt')).toBeNull();
		expect(duplicateExtensionFix('README')).toBeNull();
		expect(duplicateExtensionFix('a.txt.csv')).toBeNull();
		expect(duplicateExtensionFix('.txt.txt')).toBeNull();
		expect(duplicateExtensionFix('a.min.js.js')).toEqual({ from: 'a.min.js.js', to: 'a.min.js' });
	});
});

describe('the text editor is the content alone', () => {
	it('has no toolbar and no status row; the textarea is named without an aria-label bubble', () => {
		const { editor, host } = makeEditor('甲\n乙');
		expect(host.querySelector('.anyview-text-toolbar')).toBeNull();
		expect(host.querySelector('.anyview-text-status')).toBeNull();
		const area = host.querySelector('textarea')!;
		expect(area.getAttribute('aria-label')).toBeNull();
		const labelId = area.getAttribute('aria-labelledby');
		expect(labelId).toBeTruthy();
		expect(host.querySelector(`#${labelId}`)?.textContent).toBe('文本内容');
		editor.dispose();
		expect(host.childNodes.length).toBe(0);
	});

	it('reports position, size and encoding for the status bar, and tells when they change', () => {
		const { editor, host } = makeEditor('甲\n乙\n丙');
		let told = 0;
		editor.onStatusChange(() => told++);
		const area = host.querySelector('textarea') as unknown as HTMLTextAreaElement;
		// linkedom puts an unset caret at the end; a real textarea starts at 0.
		area.selectionStart = 0;
		area.selectionEnd = 0;
		expect(editor.statusParts()).toEqual(['第 1 行，第 1 列', '共 3 行', 'UTF-8']);
		area.selectionStart = 2;
		area.dispatchEvent(new host.ownerDocument.defaultView!.Event('click'));
		expect(told).toBeGreaterThan(0);
		expect(editor.statusParts()[0]).toBe('第 2 行，第 1 列');
		editor.dispose();
	});

	it('opens the find panel with ⌘F and the replace row with ⌥⌘F; Esc closes it and the count says which match', () => {
		const { editor, host } = makeEditor('甲\n乙\n甲');
		const panel = host.querySelector('.anyview-find-panel') as HTMLElement;
		expect(panel.classList.contains('anyview-hidden')).toBe(true);
		// linkedom's input has no select(); the browser's own does.
		(host.querySelector('input[type="search"]') as unknown as { select?: () => void }).select = () => undefined;
		editor.openFind(false);
		expect(panel.classList.contains('anyview-hidden')).toBe(false);
		expect((host.querySelector('.anyview-find-row:nth-child(2)') as HTMLElement).classList.contains('anyview-hidden')).toBe(true);
		const input = host.querySelector('input[type="search"]') as unknown as HTMLInputElement;
		input.value = '甲';
		input.dispatchEvent(new host.ownerDocument.defaultView!.Event('input'));
		expect(host.querySelector('.anyview-find-count')?.textContent).toBe('1 / 2');
		editor.openFind(true);
		expect((host.querySelector('.anyview-find-row:nth-child(2)') as HTMLElement).classList.contains('anyview-hidden')).toBe(false);
		const win = host.ownerDocument.defaultView!;
		// linkedom has no KeyboardEvent of its own; the event's key is what the handler reads.
		const escape = new win.Event('keydown', { bubbles: true }) as Event & { key: string };
		escape.key = 'Escape';
		panel.dispatchEvent(escape);
		expect(panel.classList.contains('anyview-hidden')).toBe(true);
		editor.dispose();
	});

	it('offers wrapping and finding in the menu; a read-only encoding adds the UTF-8 copy', () => {
		const { editor } = makeEditor('甲');
		expect(editor.menuItems().map((item) => item.title)).toEqual(['自动换行', '查找…', '替换…']);
		editor.dispose();
		const readOnly = makeEditor('甲', { readOnly: true });
		expect(readOnly.editor.menuItems().map((item) => item.title)).toContain('另存为 UTF-8 副本…');
		expect(readOnly.editor.statusParts()).toContain('GB18030（只读）');
		readOnly.editor.dispose();
	});
});
