import { describe, expect, it, vi } from 'vitest';
import { ResourceLoader, resolveVaultRelative } from '../../src/formats/html/resource';
import { sanitizeHtml } from '../../src/formats/html/sanitizer';
import { sanitizeStylesheet, finalizeCss, sanitizeRuntimeStyle } from '../../src/formats/html/css';
import { sanitizeRuntimeTree } from '../../src/formats/html/runtime';
import { HtmlHandler } from '../../src/formats/html/handler';
import { TextHandler } from '../../src/formats/text/handler';
import { sha256Hex } from '../../src/core/bytes';
import type { Candidate, Snapshot } from '../../src/core/contracts';

const encoder = new TextEncoder();
const png = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0]);

function loaderFor(files: Record<string, Uint8Array>, options: { remote?: boolean; fetchImpl?: typeof fetch } = {}) {
	return new ResourceLoader({
		allowRemote: options.remote ?? false,
		readLocal: async (path) => files[path] ?? null,
		fetchImpl: options.fetchImpl,
	});
}

function snapshotOf(path: string, text: string): Snapshot {
	const bytes = encoder.encode(text);
	return { id: 'test', path, format: 'html', bytes, hash: sha256Hex(bytes) };
}

describe('HTML whitelist', () => {
	it('removes external scripts, event attributes and unsafe inputs', () => {
		const loader = loaderFor({ '资料/a.png': png });
		const html = `<!doctype html><html><head><style>body{color:red}</style></head><body>
<button id="n" onclick="this.textContent='x'">0</button>
<script src="https://evil.example/x.js"></script>
<script>window.__ran = 1;</script>
<img src="./a.png" onerror="alert(1)" srcset="./b.png 2x">
<a href="https://example.com">out</a>
<input type="file"><input type="password"><input type="text" value="ok">
<svg><circle r="2"/></svg>
<form action="https://evil.example/post" method="post"><input type="text"></form>
</body></html>`;
		const doc = sanitizeHtml(html, '资料/交互.html', loader);
		const button = findElement(doc.nodes, 'button');
		expect(button?.attrs?.onclick).toBeUndefined();
		expect(doc.handlers.some((handler) => handler.type === 'click' && handler.code.includes('textContent'))).toBe(true);
		expect(doc.scripts).toHaveLength(1);
		expect(doc.scripts[0]!.code).toContain('__ran');
		expect(doc.warnings.some((warning) => warning.includes('外部脚本'))).toBe(true);
		const img = findElement(doc.nodes, 'img');
		expect(img?.attrs?.src).toMatch(/^res:r\d+$/);
		expect(loader.requests.some((request) => request.kind === 'image' && request.spec === './a.png')).toBe(true);
		expect(loader.requests.some((request) => request.spec.includes('b.png'))).toBe(false);
		expect(findElement(doc.nodes, 'a')?.attrs?.href).toBeUndefined();
		expect(findElement(doc.nodes, 'a')?.attrs?.['data-anyview-link']).toBe('https://example.com');
		expect(findElement(doc.nodes, 'svg')).toBeNull();
		expect(findElement(doc.nodes, 'span', (element) => element.attrs?.class === 'anyview-unsupported')).not.toBeNull();
		const form = findElement(doc.nodes, 'form');
		expect(form?.attrs?.action).toBeUndefined();
		expect(() => findElement(doc.nodes, 'input', (element) => element.attrs?.type === 'file')).not.toThrow();
		expect(findElement(doc.nodes, 'input', (element) => element.attrs?.type === 'file')).toBeNull();
		expect(findElement(doc.nodes, 'input', (element) => element.attrs?.type === 'password')).toBeNull();
		expect(doc.styles).toHaveLength(1);
	});

	it('never registers an external script as a resource', () => {
		const loader = loaderFor({});
		const doc = sanitizeHtml('<script src="./local.js"></script><script type="module">1</script>', 'a.html', loader);
		expect(doc.scripts).toHaveLength(1);
		expect(doc.scripts[0]!.kind).toBe('module');
		expect(loader.requests).toHaveLength(0);
	});

	it('collects inline scripts in position order for immediate execution', () => {
		const doc = sanitizeHtml(
			'<div>a</div><script>1</script><div>b</div><script>2</script>',
			'a.html',
			loaderFor({}),
		);
		expect(doc.scripts.map((script) => script.position)).toEqual([2, 4]);
	});
});

describe('CSS preparation', () => {
	it('rewrites local URLs and recursively inlines static imports', async () => {
		const loader = loaderFor({
			'资料/a.css': encoder.encode('@import "./b.css"; body { background: url(./img/bg.png) }'),
			'资料/b.css': encoder.encode('.x { color: blue }'),
			'资料/img/bg.png': png,
		});
		const prepared = await sanitizeStylesheet(
			'@import "./a.css"; h1 { color: red }',
			'资料/page.html',
			loader,
			'test',
		);
		await loader.loadAll();
		const finalized = finalizeCss(prepared, loader);
		expect(finalized).toContain('blob:');
		expect(finalized).not.toContain('res:');
		expect(finalized).not.toContain('./b.css');
		expect(loader.requests.some((request) => request.kind === 'image' && request.spec === './img/bg.png')).toBe(true);
	});

	it('removes unsafe declarations and runtime URLs that are not prepared', () => {
		const safe = sanitizeRuntimeStyle('background: url(res:r0); color: red; behavior: url(x)', (key) => key === 'r0');
		expect(safe).toContain('background');
		expect(safe).not.toContain('behavior');
		const unsafe = sanitizeRuntimeStyle('background: url(https://evil.example/x.png)', () => false);
		expect(unsafe).toBe('');
	});
});

describe('resource rules', () => {
	it('resolves vault-relative paths and rejects escapes', () => {
		expect(resolveVaultRelative('资料/子/a.html', '../img/b.png')).toBe('资料/img/b.png');
		expect(resolveVaultRelative('资料/a.html', '/assets/x.css')).toBe('assets/x.css');
		expect(() => resolveVaultRelative('a.html', '../x.png')).toThrow();
		expect(() => resolveVaultRelative('a.html', '.obsidian/x.png')).toThrow();
	});

	it('rejects http, private hosts, credentials and unexpected extensions', async () => {
		const fetchSpy = vi.fn(async () => new Response('x', { status: 200, headers: { 'content-type': 'image/png' } }));
		const loader = loaderFor({}, { remote: true, fetchImpl: fetchSpy as unknown as typeof fetch });
		const html = '<img src="http://example.com/a.png"><img src="https://localhost/a.png"><img src="https://user:pass@example.com/a.png"><img src="https://example.com/script.js">';
		expect(sanitizeHtml(html, 'a.html', loader)).toBeDefined();
		await loader.loadAll();
		expect(fetchSpy).not.toHaveBeenCalled();
		expect(loader.failures.size).toBeGreaterThan(0);
	});

	it('H03 loads a declared HTTPS picture as one anonymous GET, and local fonts and audio with the network off', async () => {
		const calls: Array<{ url: string; init: RequestInit | undefined }> = [];
		const fetchSpy = vi.fn(async (url: string, init?: RequestInit) => {
			calls.push({ url, init });
			return new Response(png, { status: 200, headers: { 'content-type': 'image/png' } });
		});
		const fetchImpl = fetchSpy as unknown as typeof fetch;
		const files: Record<string, Uint8Array> = {
			'资料/fonts/a.woff2': encoder.encode('wOFF'),
			'资料/tone.mp3': encoder.encode('audio'),
			'资料/pic.png': png,
		};
		const html = '<style>@font-face { font-family: a; src: url(./fonts/a.woff2) } body { background: url(https://images.example.com/bg.png) }</style>'
			+ '<img src="https://images.example.com/pic.png"><img src="./pic.png"><audio src="./tone.mp3"></audio>';
		const prepare = async (loader: ResourceLoader) => {
			const doc = sanitizeHtml(html, '资料/交互.html', loader);
			const style = doc.styles[0];
			if (style?.kind === 'inline') await sanitizeStylesheet(style.css ?? '', style.basePath, loader, style.origin);
			await loader.loadAll();
			return doc;
		};

		// Online: the two declared remote pictures are fetched, the rest comes from the vault.
		const online = loaderFor(files, { remote: true, fetchImpl });
		expect((await prepare(online)).nodes.length).toBe(3);
		expect(online.failures.size).toBe(0);
		expect(online.loaded.size).toBe(5);
		expect(calls.map((call) => call.url).sort()).toEqual([
			'https://images.example.com/bg.png',
			'https://images.example.com/pic.png',
		]);
		for (const call of calls) {
			// A plain GET that carries no credentials, origin page, body or redirects.
			expect(call.init).toMatchObject({ method: 'GET', credentials: 'omit', referrerPolicy: 'no-referrer', redirect: 'error' });
			expect(call.init?.body).toBeUndefined();
		}
		// Nothing about the note or the vault travels with a request.
		expect(calls.every((call) => /^https:\/\/images\.example\.com\/(bg|pic)\.png$/.test(call.url))).toBe(true);
		online.dispose();

		// Offline: the local font, picture and audio still load; the remote ones are reported, not fetched.
		fetchSpy.mockClear();
		const offline = loaderFor(files, { remote: false, fetchImpl });
		await prepare(offline);
		expect(fetchSpy).not.toHaveBeenCalled();
		expect(offline.failures.size).toBe(2);
		expect(offline.loaded.size).toBe(3);
		offline.dispose();
	});

	it('accepts only validated data images', async () => {
		const loader = loaderFor({});
		const valid = `data:image/png;base64,${Buffer.from(png).toString('base64')}`;
		const doc = sanitizeHtml(`<img src="${valid}">`, 'a.html', loader);
		expect(doc.nodes.length).toBe(1);
		await loader.loadAll();
		expect(loader.failures.size).toBe(0);
		const invalidLoader = loaderFor({});
		const invalid = sanitizeHtml('<img src="data:image/svg+xml,<svg/>">', 'a.html', invalidLoader);
		expect(invalid.nodes.length).toBe(1);
		await invalidLoader.loadAll();
		expect(invalidLoader.failures.size).toBe(1);
	});

	it('enforces item and byte limits without writing files', async () => {
		const files: Record<string, Uint8Array> = {};
		for (let i = 0; i < 70; i++) files[`i${i}.png`] = png;
		const loader = new ResourceLoader({
			allowRemote: false,
			readLocal: async (path) => files[path] ?? null,
			limits: { maxItems: 64 },
		});
		const html = Array.from({ length: 70 }, (_, i) => `<img src="./i${i}.png">`).join('');
		let error: unknown = null;
		try {
			sanitizeHtml(html, 'a.html', loader);
		} catch (caught) {
			error = caught;
		}
		expect(error).toBeInstanceOf(Error);
		await loader.loadAll();
		expect(loader.loaded.size).toBeLessThanOrEqual(64);
	});
});

describe('runtime tree revalidation', () => {
	it('drops new URLs, event attributes and script nodes', async () => {
		const loader = loaderFor({ 'a.png': png });
		// Sanitizing registers the image request that loading then resolves.
		sanitizeHtml('<img src="./a.png">', 'a.html', loader);
		await loader.loadAll();
		const tree = sanitizeRuntimeTree(
			[
				{
					kind: 'element',
					id: 7,
					tag: 'img',
					attrs: { src: 'https://evil.example/x.png', onerror: 'x()', class: 'ok' },
				},
				// A page's own data attributes pass; the host's prefix and a new link target do not.
				{
					kind: 'element',
					id: 8,
					tag: 'a',
					attrs: {
						href: 'https://evil.example/',
						'data-anyview-link': 'https://evil.example/',
						onerror: 'x()',
						class: 'ok',
						'data-state': 'open',
						'aria-label': 'link',
					},
				},
				{ kind: 'element', tag: 'script', children: [{ kind: 'text', text: '1' }] },
				{ kind: 'element', tag: 'script', attrs: { src: 'x' }, children: [] },
			],
			loader,
		);
		expect(tree.nodes).toHaveLength(2);
		const attrsOf = (index: number) => {
			const node = tree.nodes[index];
			return node?.kind === 'element' ? node.attrs : undefined;
		};
		expect(attrsOf(0)).toEqual({ class: 'ok' });
		expect(attrsOf(1)).toEqual({ class: 'ok', 'data-state': 'open', 'aria-label': 'link' });
	});
});

describe('HTML source verification', () => {
	it('verifies the source text with the shared text rules', async () => {
		const handler = new HtmlHandler();
		const base = snapshotOf('a.html', '<p>hello</p>');
		const next: Candidate = {
			revision: 1,
			bytes: encoder.encode('<p>world</p>'),
			changedParts: ['text'],
			intent: [`text-sha256:${sha256Hex(encoder.encode('<p>world</p>'))}`, 'endings:0'],
		};
		expect((await handler.verify(base, next)).kind).toBe('safe');
		const mismatch: Candidate = { ...next, intent: ['text-sha256:deadbeef', 'endings:0'] };
		expect((await handler.verify(base, mismatch)).kind).toBe('invalid');
		expect(new TextHandler()).toBeDefined();
	});
});

function findElement(
	nodes: readonly { kind: string; tag?: string; attrs?: Record<string, string>; children?: unknown[] }[],
	tag: string,
	predicate: (element: { kind: string; tag?: string; attrs?: Record<string, string>; children?: unknown[] }) => boolean = () => true,
): { kind: string; tag?: string; attrs?: Record<string, string>; children?: unknown[] } | null {
	for (const node of nodes) {
		if (node.kind === 'element') {
			if (node.tag === tag && predicate(node)) return node;
			if (Array.isArray(node.children)) {
				const found = findElement(node.children as typeof nodes, tag, predicate);
				if (found) return found;
			}
		}
	}
	return null;
}
