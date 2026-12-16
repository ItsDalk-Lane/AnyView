import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { expect, test as base } from '@playwright/test';
import { Uint8ArrayReader, Uint8ArrayWriter, ZipReader } from '@zip.js/zip.js';
import { inspectOoxml } from '../../src/office/validate';
import { expectClean, watch, type Watch } from './watch';

const fixture = (name: string) =>
	readFileSync(join(import.meta.dirname, '../fixtures/source', name)).toString('base64');

/** Every test is recorded from before its first navigation and must end without a failed request or error. */
const test = base.extend<{ watch: Watch }>({
	watch: [async ({ page }, use) => {
		const record = watch(page);
		await use(record);
		expectClean(record);
	}, { auto: true }],
});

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

test('DOCX engine mounts offline and exports an openable file', async ({ page }) => {
	await page.goto('/');
	const result = await page.evaluate(
		async (base64) => window.__anyviewHarness.createOffice('docx', base64),
		fixture('项目.docx'),
	);
	expect(result.ready).toBe(true);
	expect(result.error).toBe('');
	const bytes = new Uint8Array(await page.evaluate(() => window.__anyviewHarness.officeExport()));
	expect(bytes[0]).toBe(0x50);
	expect(bytes[1]).toBe(0x4b);
	const info = await inspectOoxml(bytes, 'docx');
	expect(info.mainPart).toBe('word/document.xml');
	expect((await readPart(bytes, 'word/document.xml')).length).toBeGreaterThan(100);
	await page.evaluate(() => window.__anyviewHarness.officeDispose());
});

test('XLSX engine recalculates a changed cell and keeps formulas', async ({ page }) => {
	await page.goto('/');
	const result = await page.evaluate(
		async (base64) => window.__anyviewHarness.createOffice('xlsx', base64),
		fixture('销量.xlsx'),
	);
	expect(result.ready).toBe(true);
	const edit = await page.evaluate(() => window.__anyviewHarness.officeXlsxSetC2('4'));
	expect(edit.ok).toBe(true);
	const bytes = new Uint8Array(await page.evaluate(() => window.__anyviewHarness.officeExport()));
	const info = await inspectOoxml(bytes, 'xlsx');
	expect(info.mainPart).toBe('xl/workbook.xml');
	const sheet1 = await readPart(bytes, 'xl/worksheets/sheet1.xml');
	expect(sheet1).toContain('<f>C2*D2</f>');
	expect(sheet1).toMatch(/<c r="C2"[^>]*><v>4<\/v>/);
	expect(sheet1).toMatch(/<c r="E2"[^>]*><f>C2\*D2<\/f><v>40<\/v>/);
	const sheet2 = await readPart(bytes, 'xl/worksheets/sheet2.xml');
	expect(sheet2).toContain('SUM(明细!E2:E5)');
	expect(sheet2).toMatch(/<v>85<\/v>/);
	await page.evaluate(() => window.__anyviewHarness.officeDispose());
});

test('PPTX engine mounts offline and keeps slides and notes on export', async ({ page }) => {
	await page.goto('/');
	const result = await page.evaluate(
		async (base64) => window.__anyviewHarness.createOffice('pptx', base64),
		fixture('演示.pptx'),
	);
	expect(result.ready).toBe(true);
	const bytes = new Uint8Array(await page.evaluate(() => window.__anyviewHarness.officeExport()));
	const info = await inspectOoxml(bytes, 'pptx');
	expect(info.mainPart).toBe('ppt/presentation.xml');
	const slide1 = await readPart(bytes, 'ppt/slides/slide1.xml');
	expect(slide1).toContain('甲');
	expect([...info.parts.keys()].some((name) => name.includes('notesSlide'))).toBe(true);
	await page.evaluate(() => window.__anyviewHarness.officeDispose());
});
