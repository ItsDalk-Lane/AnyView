import { describe, expect, it, vi } from 'vitest';
vi.mock('obsidian', () => ({ PluginSettingTab: class {} }));
import { ResourceLoader } from '../../src/formats/html/resource';
import { sanitizeHtml } from '../../src/formats/html/sanitizer';
import { normalizeSettings, DEFAULT_SETTINGS } from '../../src/host/settings';
import { acceptsExtension, extensionsFor, isOfficeFormat, isReadOnlyFormat, registrableExtensions } from '../../src/core/formats';
import type { Format } from '../../src/core/contracts';
import { ReadOnlyOfficeHandler } from '../../src/office/readonly/handler';
import type { Context, Snapshot } from '../../src/core/contracts';
import { sha256Hex } from '../../src/core/bytes';
import { parseHTML } from 'linkedom';

describe('community edition defaults and format policy', () => {
	it('keeps HTML remote resources off by default and removes the old author setting', () => {
		expect(DEFAULT_SETTINGS.allowHttpsResources).toBe(false);
		expect(normalizeSettings({ allowHttpsResources: true, authorName: 'old' })).toEqual({
			version: 1,
			enabled: DEFAULT_SETTINGS.enabled,
			autoSave: true,
			textWrap: true,
			defaultEmbedHeight: 420,
			allowHttpsResources: true,
			recoveryEnabled: true,
		});
		expect('authorName' in normalizeSettings({})).toBe(false);
	});

	it('treats Office formats as read-only and never registers PDF with AnyView', () => {
		for (const format of ['docx', 'xlsx', 'pptx'] as const) {
			expect(isReadOnlyFormat(format)).toBe(true);
			expect(isOfficeFormat(format)).toBe(true);
		}
		expect(isReadOnlyFormat('text')).toBe(false);
		expect(isReadOnlyFormat('html')).toBe(false);
		expect(isReadOnlyFormat('csv')).toBe(false);
		expect(isReadOnlyFormat('pdf')).toBe(true);
		const all = new Set<Format>(['text', 'html', 'csv', 'docx', 'xlsx', 'pptx', 'pdf']);
		expect(registrableExtensions(all)).not.toContain('pdf');
		expect(acceptsExtension('pdf', all)).toBe(false);
		for (const format of ['docx', 'xlsx', 'pptx'] as const) {
			expect(acceptsExtension(extensionsFor(format)[0]!, all)).toBe(true);
		}
	});
});

describe('HTML remote resource host checks', () => {
	it('refuses loopback, private, link-local, reserved and single-label hosts before fetching', async () => {
		const fetchSpy = vi.fn(async () => new Response('x', { status: 200, headers: { 'content-type': 'image/png' } }));
		const loader = new ResourceLoader({
			allowRemote: true,
			readLocal: async () => null,
			fetchImpl: fetchSpy,
		});
		const blocked = [
			'https://127.0.0.1/a.png',
			'https://10.0.0.2/a.png',
			'https://172.16.0.3/a.png',
			'https://192.168.1.4/a.png',
			'https://169.254.1.5/a.png',
			'https://100.64.0.6/a.png',
			'https://0.0.0.0/a.png',
			'https://224.0.0.1/a.png',
			'https://[::1]/a.png',
			'https://[fe80::1]/a.png',
			'https://[fc00::1]/a.png',
			'https://[::ffff:127.0.0.1]/a.png',
			'https://localhost/a.png',
			'https://app.localhost/a.png',
			'https://printer.local/a.png',
			'https://intranet/a.png',
			'http://example.com/a.png',
		];
		const html = blocked.map((url) => `<img src="${url}">`).join('');
		sanitizeHtml(html, 'page.html', loader);
		await loader.loadAll();
		expect(fetchSpy).not.toHaveBeenCalled();
		expect(loader.failures.size).toBe(blocked.length);
	});

	it('still allows a public HTTPS host when the user has turned the setting on', async () => {
		const png = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0]);
		const fetchSpy = vi.fn(async () => new Response(png, { status: 200, headers: { 'content-type': 'image/png' } }));
		const loader = new ResourceLoader({
			allowRemote: true,
			readLocal: async () => null,
			fetchImpl: fetchSpy,
		});
		sanitizeHtml('<img src="https://images.example.com/a.png">', 'page.html', loader);
		await loader.loadAll();
		expect(fetchSpy).toHaveBeenCalledTimes(1);
		expect(loader.failures.size).toBe(0);
	});
});

describe('encrypted binary office container detection', () => {
	it('reports an encrypted OLE compound package as encrypted', async () => {
		const text = 'EncryptedPackage';
		const marker = new Uint8Array(text.length * 2);
		for (let i = 0; i < text.length; i++) {
			marker[i * 2] = text.charCodeAt(i) & 0xff;
			marker[i * 2 + 1] = text.charCodeAt(i) >> 8;
		}
		const bytes = new Uint8Array(512);
		bytes.set([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1], 0);
		bytes.set(marker, 64);
		const { document } = parseHTML('<!doctype html><html><body><div id="host"></div></body></html>');
		const host = document.getElementById('host') as unknown as HTMLElement;
		const snapshot: Snapshot = {
			id: 'enc',
			path: 'protected.docx',
			format: 'docx',
			bytes,
			hash: sha256Hex(bytes),
		};
		const ctx: Context = {
			host,
			signal: new AbortController().signal,
			warn: () => undefined,
			resourceHost: { readLocal: async () => null, allowRemote: false, mobile: false },
		};
		await expect(new ReadOnlyOfficeHandler('docx').preview(snapshot, ctx)).rejects.toMatchObject({ code: 'encrypted' });
	});
});
