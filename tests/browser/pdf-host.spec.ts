/**
 * Scribe S03: in the real host every worker Obsidian starts has Node in it, and the PDF engines, built for
 * the web and the worker alone, refused to start in one that looked like Node. The page here is made to
 * hand Node to its workers the same way, and both engines — the one that shows the pages and the one that
 * edits what is on them — are started through the plugin under it.
 */
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { expect, test as base, type Page } from '@playwright/test';
import { expectClean, watch, type Watch } from './watch';

const test = base.extend<{ watch: Watch }>({
	watch: [async ({ page }, use) => {
		const record = watch(page);
		await use(record);
		expectClean(record);
	}, { auto: true }],
});
/** A test meant to end in an error, as the reproduction of the failure is. */
const bare = base;

const fixture = (name: string) => readFileSync(join(import.meta.dirname, '../fixtures/source', name)).toString('base64');

const idle = (page: Page) => page.evaluate(() => window.__anyviewHarness.pdf.idle());
const tool = (page: Page, name: string) => page.evaluate((n) => window.__anyviewHarness.pdf.clickTool(n), name);
const answer = (page: Page, values: Record<string, string | boolean> | null) =>
	page.evaluate((v) => window.__anyviewHarness.pdf.answer(v), values);
const search = (page: Page, text: string) => page.evaluate((t) => window.__anyviewHarness.pdf.search(t), text);
const state = (page: Page) => page.evaluate(() => window.__anyviewHarness.pdf.state());
const objects = (page: Page) => page.evaluate(() => window.__anyviewHarness.pdf.objects());
const status = (page: Page) => page.evaluate(() => window.__anyviewHarness.pdf.status());
const contentAction = (page: Page, label: string) => page.evaluate((l) => window.__anyviewHarness.pdf.contentAction(l), label);
const clickChip = (page: Page, text: string) =>
	page.evaluate((t) => {
		const chip = Array.from(document.querySelectorAll<HTMLElement>('.anyview-pdf-object-chip')).find((node) => node.textContent === t);
		if (!chip) throw new Error(`object chip "${text}" missing`);
		chip.click();
	}, text);
const open = (page: Page, name: string) => page.evaluate((base64) => window.__anyviewHarness.pdf.open(base64), fixture(name));
const dispose = (page: Page) => page.evaluate(() => window.__anyviewHarness.pdf.dispose());

/** Makes the page hand Node to every worker it starts, as the host does, and says what such a worker has of it. */
async function hostThatLeaksNode(page: Page): Promise<void> {
	await page.goto('/');
	await page.evaluate(() => window.__anyviewHarness.pdf.leakNodeIntoWorkers());
	expect(await page.evaluate(() => window.__anyviewHarness.pdf.workerNode())).toEqual({ process: 'object', node: '43.8.9', type: 'worker' });
}

bare('the engine worker started the way it was, under a host that lets Node into its workers, stops itself', async ({ page }) => {
	await hostThatLeaksNode(page);
	const started = await page.evaluate(() => window.__anyviewHarness.pdf.bareEngineWorker());
	expect(started.error).toContain('node environment detected but not enabled at build time');
});

test.describe('Scribe S03: both engines started under a host that lets Node into its workers', () => {
	test('the display engine comes up, the pages are shown, and the editing thread reads and rewrites what is on a page', async ({ page }) => {
		await hostThatLeaksNode(page);
		const opened = await open(page, '合同.pdf');
		expect(opened.ready, opened.error).toBe(true);
		expect(opened.pages).toBe(3);
		expect((await state(page)).mounted).toBeGreaterThan(0);
		expect(await search(page, 'ABC')).toBe(1);
		// The editing thread: the objects of the first page are read from the file itself. The object list is the tool's panel.
		await tool(page, 'content');
		await idle(page);
		await page.evaluate(() => window.__anyviewHarness.pdf.panel('content'));
		await idle(page);
		const chips = await objects(page);
		expect(chips.find((chip) => chip.text === 'ABC')?.kind).toBe('text');
		expect(chips.some((chip) => chip.kind === 'image')).toBe(true);
		// And it rewrites one: ABC → XYZ through the PDFium module that refused to start before.
		await clickChip(page, 'ABC');
		await answer(page, { text: 'XYZ' });
		await contentAction(page, '改文字');
		// The rewrite is the thread's to do; the status says when it is done.
		await expect.poll(() => status(page)).toBe('修改文字完成');
		expect(await search(page, 'XYZ')).toBe(1);
		expect(await search(page, 'ABC')).toBe(0);
		expect((await objects(page)).some((chip) => chip.text === 'XYZ')).toBe(true);
		const candidate = await page.evaluate(() => window.__anyviewHarness.pdf.bytes());
		expect(candidate.changedParts).toContain('content:7');
		await dispose(page);
	});

	test('closed and opened again, and a second file after it: the engines come up a second time', async ({ page }) => {
		await hostThatLeaksNode(page);
		expect((await open(page, '合同.pdf')).ready).toBe(true);
		await dispose(page);
		expect((await open(page, '合同.pdf')).ready).toBe(true);
		await dispose(page);
		const report = await open(page, '边界/签名.pdf');
		expect(report.ready, report.error).toBe(true);
		expect(report.pages).toBe(3);
		await dispose(page);
	});

	// The engine says a start that failed on its own console, as it should: this test is not held to a quiet one.
	bare("an engine that did not start is said as the engine's, not the file's, and the file opens once it can", async ({ page }) => {
		await page.goto('/');
		await page.evaluate(() => window.__anyviewHarness.pdf.failWorkers(true));
		const failed = await open(page, '合同.pdf');
		expect(failed.ready).toBe(false);
		expect(failed.error).toContain('文档引擎没有启动');
		expect(failed.error).toContain('与这份文件无关');
		// The engine is tried again from the beginning, and the same file opens.
		await page.evaluate(() => window.__anyviewHarness.pdf.failWorkers(false));
		const opened = await open(page, '合同.pdf');
		expect(opened.ready, opened.error).toBe(true);
		expect(opened.pages).toBe(3);
		await dispose(page);
	});

	test("a damaged file is said as the file's, and an engine that is up is not blamed for it", async ({ page }) => {
		await page.goto('/');
		const damaged = await open(page, '边界/损坏.pdf');
		expect(damaged.ready).toBe(false);
		expect(damaged.error).not.toContain('文档引擎没有启动');
		expect(damaged.error).not.toContain('node environment');
		// The engine that failed on the damaged file opens the next file.
		const opened = await open(page, '合同.pdf');
		expect(opened.ready, opened.error).toBe(true);
		expect(opened.pages).toBe(3);
		await dispose(page);
	});
});
