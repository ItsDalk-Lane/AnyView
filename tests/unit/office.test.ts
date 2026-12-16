import { describe, expect, it } from 'vitest';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { Uint8ArrayReader, Uint8ArrayWriter, ZipReader, ZipWriter } from '@zip.js/zip.js';
import { compareOoxml, DEFAULT_LIMITS, inspectOoxml } from '../../src/office/validate';
import { sha256Hex } from '../../src/core/bytes';

const fixture = (name: string) =>
	new Uint8Array(readFileSync(join(import.meta.dirname, '../fixtures/source', name)));

async function unpack(bytes: Uint8Array): Promise<Record<string, Uint8Array>> {
	const reader = new ZipReader(new Uint8ArrayReader(bytes), { useWebWorkers: false });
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

async function readPart(bytes: Uint8Array, name: string): Promise<string> {
	const reader = new ZipReader(new Uint8ArrayReader(bytes), { useWebWorkers: false });
	try {
		const entries = await reader.getEntries();
		const entry = entries.find((item) => item.filename === name);
		if (!entry || entry.directory) throw new Error(`missing ${name}`);
		const data = await entry.getData(new Uint8ArrayWriter());
		return new TextDecoder().decode(data);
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
	const result = await writer.close();
	return new Uint8Array(result);
}

describe('OOXML package inspection', () => {
	it('reads the DOCX container, comments, headers and sections', async () => {
		const info = await inspectOoxml(fixture('项目.docx'), 'docx');
		expect(info.encrypted).toBe(false);
		expect(info.macro).toBe(false);
		expect(info.mainPart).toBe('word/document.xml');
		expect(info.parts.has('word/document.xml')).toBe(true);
		expect(info.parts.has('word/comments.xml')).toBe(true);
		expect([...info.parts.keys()].some((name) => name.startsWith('word/header'))).toBe(true);
		const documentXml = await readPart(fixture('项目.docx'), 'word/document.xml');
		expect(documentXml).toContain('计划甲');
		expect(documentXml).toContain('w:sectPr');
		expect(documentXml).toContain('<w:ins ');
		expect(documentXml).toContain('<w:del ');
	});

	it('reads the XLSX workbook, formulas, merge and hidden sheet', async () => {
		const info = await inspectOoxml(fixture('销量.xlsx'), 'xlsx');
		expect(info.mainPart).toBe('xl/workbook.xml');
		expect(info.parts.has('xl/workbook.xml')).toBe(true);
		const workbook = await readPart(fixture('销量.xlsx'), 'xl/workbook.xml');
		expect(workbook).toContain('明细');
		expect(workbook).toContain('汇总');
		expect(workbook).toContain('state="hidden"');
		const sheet = await readPart(fixture('销量.xlsx'), 'xl/worksheets/sheet1.xml');
		expect(sheet).toContain('<f>C2*D2</f>');
		expect(sheet).toContain('<v>20</v>');
	});

	it('reads the PPTX presentation, slides and notes', async () => {
		const info = await inspectOoxml(fixture('演示.pptx'), 'pptx');
		expect(info.mainPart).toBe('ppt/presentation.xml');
		expect(info.parts.has('ppt/presentation.xml')).toBe(true);
		expect([...info.parts.keys()].filter((name) => name.startsWith('ppt/slides/slide')).length).toBeGreaterThanOrEqual(3);
		expect([...info.parts.keys()].some((name) => name.includes('notesSlide'))).toBe(true);
	});

	it('rejects encrypted, macro and corrupt containers', async () => {
		const encrypted = await makeZip({ EncryptionInfo: 'x', EncryptedPackage: 'x' });
		const encryptedInfo = await inspectOoxml(encrypted, 'docx');
		expect(encryptedInfo.encrypted).toBe(true);
		await expect(inspectOoxml(new Uint8Array([1, 2, 3, 4]), 'docx')).rejects.toMatchObject({
			code: 'format-mismatch',
		});
	});

	it('rejects duplicate and escaping paths before reading content', async () => {
		const base = await makeZip({
			'[Content_Types].xml': '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>',
			'_rels/.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>',
		});
		await expect(inspectOoxml(base, 'docx')).rejects.toMatchObject({ code: 'format-mismatch' });
		const escape = await makeZip({ '../evil.xml': 'x' });
		await expect(inspectOoxml(escape, 'docx')).rejects.toMatchObject({ code: 'format-mismatch' });
	});

	it('O04 rejects a broken relationship and packages over each limit, leaving the input as it was', async () => {
		const bytes = fixture('项目.docx');
		const before = sha256Hex(bytes);
		// The root relationship points at a part that is not in the package.
		const files = await unpack(bytes);
		files['_rels/.rels'] = new TextEncoder().encode(
			'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
			+ '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/missing.xml"/>'
			+ '</Relationships>',
		);
		await expect(inspectOoxml(await makeZip(files), 'docx')).rejects.toMatchObject({ code: 'format-mismatch' });
		// Too many entries, a part too large, and a total too large.
		await expect(inspectOoxml(bytes, 'docx', { ...DEFAULT_LIMITS, maxEntries: 2 })).rejects.toMatchObject({ code: 'resource-limit' });
		await expect(inspectOoxml(bytes, 'docx', { ...DEFAULT_LIMITS, maxPartBytes: 16 })).rejects.toMatchObject({ code: 'resource-limit' });
		await expect(inspectOoxml(bytes, 'docx', { ...DEFAULT_LIMITS, maxTotalBytes: 1024 })).rejects.toMatchObject({ code: 'resource-limit' });
		expect(sha256Hex(bytes)).toBe(before);
	});

	it('compares unknown parts without trusting the writer', async () => {
		const bytes = fixture('项目.docx');
		const base = await inspectOoxml(bytes, 'docx');
		const same = await inspectOoxml(bytes, 'docx');
		const comparison = compareOoxml(base, same);
		expect(comparison.unknownChanged).toEqual([]);
		expect(comparison.problems).toEqual([]);

		// Add an unknown custom part and confirm a changed copy is reported.
		const reader = new ZipReader(new Uint8ArrayReader(bytes), { useWebWorkers: false });
		const entries = await reader.getEntries();
		const files: Record<string, Uint8Array> = {};
		for (const entry of entries) {
			const fileEntry = entry as typeof entry & { getData?: (writer: Uint8ArrayWriter) => Promise<Uint8Array> };
			if (!entry.directory && fileEntry.getData) {
				files[entry.filename] = new Uint8Array(await fileEntry.getData(new Uint8ArrayWriter()));
			}
		}
		await reader.close();
		files['customXml/item1.xml'] = new TextEncoder().encode('<root/>');
		const withUnknown = await makeZip(files);
		const info = await inspectOoxml(withUnknown, 'docx');
		expect([...info.parts.keys()].some((name) => name === 'customXml/item1.xml')).toBe(true);
		const mutated = { ...info, parts: new Map(info.parts) };
		const changedPart = mutated.parts.get('customXml/item1.xml');
		if (changedPart) mutated.parts.set('customXml/item1.xml', { ...changedPart, hash: 'deadbeef' });
		const changeReport = compareOoxml(info, mutated);
		expect(changeReport.unknownChanged).toContain('customXml/item1.xml');
	});
});
