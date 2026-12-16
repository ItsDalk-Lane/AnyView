import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { parseHTML } from 'linkedom';
import { IFRAME_CSP, SandboxPage } from '../../src/formats/html/page';
import { scriptNotice } from '../../src/formats/html/preview';
import { sanitizeHtml } from '../../src/formats/html/sanitizer';
import { ResourceLoader } from '../../src/formats/html/resource';

const root = join(import.meta.dirname, '../..');
const read = (path: string): string => readFileSync(join(root, path), 'utf8');

describe('the HTML preview is static: no script of a page runs', () => {
	it('keeps the script runtime out of the preview, the editor and the community build', () => {
		const product = [
			'src/formats/html/preview.ts',
			'src/formats/html/page.ts',
			'src/formats/html/editor.ts',
			'src/formats/html/handler.ts',
		];
		for (const path of product) {
			const source = read(path);
			expect(source, path).not.toMatch(/vm-client|html\/runtime|virtual:html-worker|HtmlVm/);
		}
		// The build no longer bundles the script worker, and the editor offers no way to run or stop one.
		expect(read('esbuild.config.mjs')).not.toMatch(/htmlWorkerPlugin/);
		expect(read('src/formats/html/editor.ts')).not.toMatch(/重新运行|停止脚本/);
	});

	it('tells the user when a page has scripts it will not run, and says nothing of a page without', () => {
		const loader = new ResourceLoader({ allowRemote: false, readLocal: async () => null });
		const plain = sanitizeHtml('<p>static</p>', 'a.html', loader);
		const active = sanitizeHtml(
			'<button id="n" onclick="n.textContent=1">0</button><script>1</script><script>2</script>',
			'a.html',
			loader,
		);
		expect(scriptNotice(plain)).toBeNull();
		expect(active.scripts).toHaveLength(2);
		expect(active.handlers).toHaveLength(1);
		expect(scriptNotice(active)).toBe('页面含2 段内联脚本、1 个事件处理属性，社区版不执行脚本');
		// The scripts are read out of the tree, never kept as nodes or attributes of it.
		expect(JSON.stringify(active.nodes)).not.toContain('onclick');
		expect(JSON.stringify(active.nodes)).not.toMatch(/"tag":"script"/);
	});

	it('shows the page in a frame that has no script permission and allows no script source', () => {
		const { document } = parseHTML('<!doctype html><html><body><div id="host"></div></body></html>');
		const host = document.getElementById('host') as unknown as HTMLElement;
		const page = new SandboxPage(host);
		expect(page.iframe.getAttribute('sandbox')).toBe('allow-same-origin');
		expect(page.iframe.getAttribute('sandbox')).not.toContain('allow-scripts');
		expect(IFRAME_CSP).toMatch(/script-src 'none'/);
		expect(IFRAME_CSP).toMatch(/default-src 'none'/);
		expect(page.iframe.getAttribute('srcdoc')).toContain("script-src 'none'");
		expect(page.iframe.getAttribute('referrerpolicy')).toBe('no-referrer');
		page.dispose();
		expect(host.querySelector('iframe')).toBeNull();
	});
});
