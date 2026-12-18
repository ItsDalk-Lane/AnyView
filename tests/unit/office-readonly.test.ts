import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { parseHTML } from 'linkedom';
import { Uint8ArrayReader, Uint8ArrayWriter, ZipReader, ZipWriter } from '@zip.js/zip.js';
import type { Context, Display, Snapshot } from '../../src/core/contracts';
import { sha256Hex } from '../../src/core/bytes';
import { ReadOnlyOfficeHandler } from '../../src/office/readonly/handler';
import { OoxmlPackage, DESKTOP_LIMITS } from '../../src/office/readonly/package';

const fixture = (name: string): Uint8Array =>
	new Uint8Array(readFileSync(join(import.meta.dirname, '../fixtures/source', name)));

function makeHost(): { doc: Document; host: HTMLElement } {
	const { document } = parseHTML('<!doctype html><html><body><div id="host"></div></body></html>');
	const host = document.getElementById('host') as unknown as HTMLElement;
	return { doc: document, host };
}

function context(host: HTMLElement, warnings: string[] = [], mobile = false): Context {
	return {
		host,
		signal: new AbortController().signal,
		warn: (message) => warnings.push(message),
		resourceHost: { readLocal: async () => null, allowRemote: false, mobile },
	};
}

function snapshot(path: string, format: Snapshot['format'], bytes: Uint8Array): Snapshot {
	return { id: `test:${path}`, path, format, bytes, hash: sha256Hex(bytes) };
}

async function unpack(bytes: Uint8Array): Promise<Record<string, Uint8Array>> {
	const reader = new ZipReader(new Uint8ArrayReader(bytes), { checkCrc32: true, useWebWorkers: false });
	try {
		const files: Record<string, Uint8Array> = {};
		for (const entry of await reader.getEntries()) {
			if (entry.directory) continue;
			files[entry.filename] = new Uint8Array(await entry.getData(new Uint8ArrayWriter()));
		}
		return files;
	} finally {
		await reader.close();
	}
}

async function makeZip(files: Record<string, string | Uint8Array>): Promise<Uint8Array> {
	const writer = new ZipWriter(new Uint8ArrayWriter(), { useWebWorkers: false });
	for (const [name, value] of Object.entries(files)) {
		const data = typeof value === 'string' ? new TextEncoder().encode(value) : value;
		await writer.add(name, new Uint8ArrayReader(data), { level: 6 });
	}
	return new Uint8Array(await writer.close());
}

async function waitFor(predicate: () => boolean, timeoutMs = 2000): Promise<void> {
	const started = Date.now();
	while (!predicate()) {
		if (Date.now() - started > timeoutMs) throw new Error('condition was not reached in time');
		await new Promise((resolve) => setTimeout(resolve, 5));
	}
}

describe('read-only DOCX preview', () => {
	it('renders paragraphs, headings, lists, tables, images, headers and footers without editing controls', async () => {
		const bytes = fixture('项目.docx');
		const before = sha256Hex(bytes);
		const { host } = makeHost();
		const warnings: string[] = [];
		const handler = new ReadOnlyOfficeHandler('docx');
		const display = await handler.preview(snapshot('项目.docx', 'docx', bytes), context(host, warnings));
		const text = host.textContent ?? '';
		// Read-only is said by the tab's header lock and status bar, not a badge over the content.
		expect(host.querySelector('.anyview-office-readonly')?.getAttribute('data-readonly')).toBe('true');
		expect(host.querySelector('.anyview-office-readonly-bar')).toBeNull();
		expect(text).toContain('计划甲');
		expect(text).toContain('计划说明：先甲后乙，再核对方向。');
		expect(text).toContain('第一步');
		expect(text).toContain('1.');
		expect(text).toContain('合并标题');
		expect(text).toContain('内测');
		expect(text).toContain('第');
		expect(host.querySelector('table td')?.textContent).toContain('合并标题');
		expect(host.querySelector('table td')?.getAttribute('colspan')).toBe('2');
		const img = host.querySelector('img');
		expect(img).not.toBeNull();
		expect(img?.getAttribute('src') ?? '').toMatch(/^blob:/);
		expect(host.querySelectorAll('button').length).toBe(0);
		expect(host.querySelector('script')).toBeNull();
		expect(host.querySelector('h1')?.textContent).toContain('计划甲');
		expect(warnings).toEqual([]);
		display.dispose();
		expect(host.textContent).not.toContain('计划甲');
		expect(sha256Hex(bytes)).toBe(before);
	});

	it('handles damaged, encrypted, macro and over-limit files and refuses editing', async () => {
		const handler = new ReadOnlyOfficeHandler('docx');
		const { host } = makeHost();
		const ctx = context(host);
		await expect(handler.preview(snapshot('bad.docx', 'docx', new Uint8Array([1, 2, 3, 4])), ctx)).rejects.toMatchObject({ code: 'format-mismatch' });
		const encrypted = await makeZip({ EncryptionInfo: 'x', EncryptedPackage: 'x', '[Content_Types].xml': '<Types/>', '_rels/.rels': '<Relationships/>' });
		await expect(handler.preview(snapshot('enc.docx', 'docx', encrypted), ctx)).rejects.toMatchObject({ code: 'encrypted' });
		const macro = await makeZip({
			'[Content_Types].xml': '<Types/>',
			'_rels/.rels': '<Relationships/>',
			'word/vbaProject.bin': 'x',
		});
		await expect(handler.preview(snapshot('macro.docx', 'docx', macro), ctx)).rejects.toMatchObject({ code: 'unsupported' });
		const valid = fixture('项目.docx');
		await expect(OoxmlPackage.open(valid, 'docx', { ...DESKTOP_LIMITS, maxFileBytes: 1024 })).rejects.toMatchObject({ code: 'resource-limit' });
		await expect(handler.edit(snapshot('项目.docx', 'docx', valid), ctx, () => undefined)).rejects.toMatchObject({ code: 'unsupported' });
		expect(await handler.verify(snapshot('项目.docx', 'docx', valid), { revision: 1, bytes: valid, changedParts: [] })).toMatchObject({ kind: 'invalid' });
	});

	it('rejects XML DOCTYPE/ENTITY declarations and renders text safely', async () => {
		const files = await unpack(fixture('项目.docx'));
		const documentXml = new TextDecoder().decode(files['word/document.xml']);
		const maliciousText = documentXml.replace('计划甲', '&lt;script&gt;alert(1)&lt;/script&gt;');
		const safe = await makeZip({ ...files, 'word/document.xml': maliciousText });
		const { host } = makeHost();
		const handler = new ReadOnlyOfficeHandler('docx');
		const display = await handler.preview(snapshot('text.docx', 'docx', safe), context(host));
		expect(host.textContent).toContain('<script>alert(1)</script>');
		expect(host.querySelector('script')).toBeNull();
		display.dispose();

		const doctype = documentXml.replace(
			/<w:document[^>]*>/,
			(scanned) => `${scanned.replace(/<w:document[^>]*>/, (open) => open)}<!DOCTYPE evil [<!ENTITY xxe SYSTEM "file:///etc/passwd">]>`,
		);
		const unsafe = await makeZip({ ...files, 'word/document.xml': doctype });
		const { host: host2 } = makeHost();
		await expect(handler.preview(snapshot('evil.docx', 'docx', unsafe), context(host2))).rejects.toMatchObject({ code: 'format-mismatch' });
	});

	it('drops external image relationships instead of fetching them', async () => {
		const files = await unpack(fixture('项目.docx'));
		const rels = new TextDecoder().decode(files['word/_rels/document.xml.rels']);
		const external = rels.replace('Target="media/image1.png"', 'Target="https://example.invalid/tracker.png" TargetMode="External"');
		const bytes = await makeZip({ ...files, 'word/_rels/document.xml.rels': external });
		const { host } = makeHost();
		const display = await new ReadOnlyOfficeHandler('docx').preview(snapshot('ext.docx', 'docx', bytes), context(host));
		expect(host.querySelector('img')).toBeNull();
		display.dispose();
	});
});

describe('read-only XLSX preview', () => {
	it('shows visible sheets, shared strings and cached formula results, and switches sheets', async () => {
		const bytes = fixture('销量.xlsx');
		const before = sha256Hex(bytes);
		const { host } = makeHost();
		const handler = new ReadOnlyOfficeHandler('xlsx');
		const display = await handler.preview(snapshot('销量.xlsx', 'xlsx', bytes), context(host));
		await waitFor(() => (host.textContent ?? '').includes('华东'));
		const tabs = Array.from(host.querySelectorAll('button'), (button) => button.textContent);
		expect(tabs).toEqual(['明细', '汇总']);
		const cells = Array.from(host.querySelectorAll('td'), (cell) => cell.textContent);
		expect(cells).toContain('华东');
		expect(cells).toContain('20');
		expect(host.querySelector('.anyview-office-readonly')?.getAttribute('data-readonly')).toBe('true');
		expect(host.querySelector('table')).not.toBeNull();
		// The sheet tabs stand after the content, at the bottom, as a spreadsheet's own do.
		const root = host.querySelector('.anyview-office-readonly')!;
		expect(root.lastElementChild?.classList.contains('anyview-xlsx-tabs')).toBe(true);
		expect(display.statusParts?.()[0]).toBe('只读');
		expect(display.statusParts?.()[1]).toMatch(/^\d+ 行 × \d+ 列$/);
		const summaryTab = Array.from(host.querySelectorAll('button')).find((button) => button.textContent === '汇总') as HTMLButtonElement;
		summaryTab.dispatchEvent(new host.ownerDocument.defaultView!.Event('click'));
		await waitFor(() => (host.textContent ?? '').includes('销售汇总'));
		expect(Array.from(host.querySelectorAll('button')).some((button) => button.textContent === '隐藏')).toBe(false);
		expect(Array.from(host.querySelectorAll('button')).some((button) => button.textContent === '编辑')).toBe(false);
		display.dispose();
		expect(sha256Hex(bytes)).toBe(before);
	});

	it('formats numbers, percentages and dates from cached values', async () => {
		const files = {
			'[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>',
			'_rels/.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>',
			'xl/workbook.xml': '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="数据" sheetId="1" r:id="rId1"/></sheets></workbook>',
			'xl/_rels/workbook.xml.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>',
			'xl/styles.xml': '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><b/><color rgb="FFFF0000"/></font></fonts><fills count="1"><fill><patternFill patternType="gray125"/></fill></fills><cellXfs count="4"><xf numFmtId="0" fontId="0"/><xf numFmtId="14" fontId="0"/><xf numFmtId="9" fontId="0"/><xf numFmtId="4" fontId="0"/></cellXfs></styleSheet>',
			'xl/worksheets/sheet1.xml': '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" s="1"><v>46023</v></c><c r="B1" s="2"><v>0.25</v></c><c r="C1" s="3"><v>1234.5</v></c><c r="D1" t="b"><v>1</v></c><c r="E1"><f>1+1</f><v>2</v></c></row></sheetData></worksheet>',
		};
		const bytes = await makeZip(files);
		const { host } = makeHost();
		const display = await new ReadOnlyOfficeHandler('xlsx').preview(snapshot('dates.xlsx', 'xlsx', bytes), context(host));
		await waitFor(() => (host.textContent ?? '').includes('2026'));
		const cells = Array.from(host.querySelectorAll('td'), (cell) => cell.textContent);
		expect(cells).toContain('2026-01-01');
		expect(cells).toContain('25%');
		expect(cells).toContain('1,234.50');
		expect(cells).toContain('TRUE');
		expect(cells).toContain('2');
		display.dispose();
	});
});

describe('read-only PPTX preview', () => {
	it('renders slides, navigates pages, shows pictures and cleans up', async () => {
		const bytes = fixture('演示.pptx');
		const before = sha256Hex(bytes);
		const { host } = makeHost();
		const handler = new ReadOnlyOfficeHandler('pptx');
		const display: Display = await handler.preview(snapshot('演示.pptx', 'pptx', bytes), context(host));
		expect(host.textContent).toContain('只读预览');
		expect(host.textContent).toContain('甲');
		const img = host.querySelector('img');
		expect(img).not.toBeNull();
		expect(img?.getAttribute('src') ?? '').toMatch(/^blob:/);
		expect(display.paging?.pageCount).toBe(3);
		expect(display.paging?.page).toBe(1);
		await display.paging!.goTo(2);
		expect(host.textContent).toContain('乙');
		expect(host.textContent).toContain('正文');
		expect(host.textContent).toContain('2 / 3');
		await display.paging!.goTo(99);
		expect(display.paging?.page).toBe(3);
		expect(host.querySelector('script')).toBeNull();
		expect(Array.from(host.querySelectorAll('button')).some((button) => /编辑|保存|撤销|重做/.test(button.textContent ?? ''))).toBe(false);
		display.dispose();
		expect(host.textContent).not.toContain('只读预览');
		expect(sha256Hex(bytes)).toBe(before);
	});
});
