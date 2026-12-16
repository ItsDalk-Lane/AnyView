import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import type { Page } from '@playwright/test';
import { expect, test } from '@playwright/test';
import { csvOf, docxOf, htmlOf, pdfOf, pptxOf, SIZE, textOf, xlsxOf } from './stress-samples';

/*
 * The stress checks of the acceptance chapter (Q03), marked @stress and run apart from the suite of every change: the basic samples opened
 * five times over in pages of their own, each format opened and closed twenty times with what the browser holds counted before and after,
 * and the samples of the chapter's gradients opened with the time each took. The times are those of a headless browser on the machine the
 * test runs on: they are written down for the record, not held to a figure — the chapter's figures are for a device, and are left to be
 * measured there. What is held: that every sample opens or is refused with a reason, and that nothing is left behind by an opening.
 */

const { KiB, MiB } = SIZE;
const fixture = (name: string): Uint8Array => new Uint8Array(readFileSync(join(import.meta.dirname, '../fixtures/source', name)));
const textFixture = (name: string): string => readFileSync(join(import.meta.dirname, '../fixtures/source', name), 'utf8');

type Way = {
	/** Opens the sample in the page and answers with how long it took, in milliseconds. */
	open: (page: Page, sample: string) => Promise<number>;
	/** Closes it. */
	close: (page: Page) => Promise<void>;
	/** What is on the page once it is open; null when nothing is. */
	shown: (page: Page) => Promise<unknown>;
};
type Format = 'text' | 'csv' | 'html' | 'docx' | 'xlsx' | 'pptx' | 'pdf';

/** The ways into each format, as the harness gives them; a sample is passed as text, or as base64 for what is bytes. */
const ways: Record<Format, Way> = {
	text: {
		open: (page, sample) => page.evaluate((text) => { const began = performance.now(); window.__anyviewHarness.createEditor(text); return performance.now() - began; }, sample),
		close: (page) => page.evaluate(() => window.__anyviewHarness.editorDispose()),
		shown: (page) => page.evaluate(() => window.__anyviewHarness.editorRevision()),
	},
	csv: {
		open: (page, sample) => page.evaluate((text) => { const began = performance.now(); window.__anyviewHarness.createCsvEditor(text); return performance.now() - began; }, sample),
		close: (page) => page.evaluate(() => window.__anyviewHarness.csvDispose()),
		shown: (page) => page.evaluate(() => window.__anyviewHarness.csvRows()),
	},
	html: {
		open: (page, sample) => page.evaluate(async (text) => { const began = performance.now(); await window.__anyviewHarness.createHtmlEditor(text); return performance.now() - began; }, sample),
		close: (page) => page.evaluate(() => window.__anyviewHarness.htmlEditorDispose()),
		shown: (page) => page.evaluate(() => window.__anyviewHarness.htmlEditorMode()),
	},
	docx: {
		open: (page, sample) => page.evaluate(async (text) => { const began = performance.now(); const made = await window.__anyviewHarness.officeWordOpen(text); if (!made.ready) throw new Error(made.error || 'the document was not shown'); return performance.now() - began; }, sample),
		close: (page) => page.evaluate(() => window.__anyviewHarness.officeDispose()),
		shown: (page) => page.evaluate(() => window.__anyviewHarness.officePaging()),
	},
	xlsx: {
		open: (page, sample) => page.evaluate(async (text) => { const began = performance.now(); const made = await window.__anyviewHarness.createOffice('xlsx', text); if (!made.ready) throw new Error(made.error || 'the workbook was not shown'); return performance.now() - began; }, sample),
		close: (page) => page.evaluate(() => window.__anyviewHarness.officeDispose()),
		shown: (page) => page.evaluate(() => window.__anyviewHarness.officeTyping()),
	},
	pptx: {
		open: (page, sample) => page.evaluate(async (text) => { const began = performance.now(); const made = await window.__anyviewHarness.createOffice('pptx', text); if (!made.ready) throw new Error(made.error || 'the deck was not shown'); return performance.now() - began; }, sample),
		close: (page) => page.evaluate(() => window.__anyviewHarness.officeDispose()),
		shown: (page) => page.evaluate(async () => (await window.__anyviewHarness.officeDeck('read', [])) !== null),
	},
	pdf: {
		open: (page, sample) => page.evaluate(async (text) => { const began = performance.now(); const made = await window.__anyviewHarness.pdf.open(text); if (!made.ready) throw new Error(made.error || 'the PDF was not shown'); return performance.now() - began; }, sample),
		close: (page) => page.evaluate(() => window.__anyviewHarness.pdf.dispose()),
		shown: (page) => page.evaluate(() => window.__anyviewHarness.pdf.pageList().length),
	},
};
const base64 = (bytes: Uint8Array): string => Buffer.from(bytes).toString('base64');

/** The basic samples of every format, as each is opened. */
async function basic(): Promise<Array<{ format: Format; name: string; sample: string }>> {
	return [
		{ format: 'text', name: '中文.txt', sample: textFixture('中文.txt') },
		{ format: 'csv', name: '客户.csv', sample: textFixture('客户.csv') },
		{ format: 'html', name: '交互.html', sample: textFixture('交互.html') },
		{ format: 'docx', name: '项目.docx', sample: base64(fixture('项目.docx')) },
		{ format: 'xlsx', name: '销量.xlsx', sample: base64(fixture('销量.xlsx')) },
		{ format: 'pptx', name: '演示.pptx', sample: base64(fixture('演示.pptx')) },
		{ format: 'pdf', name: '合同.pdf', sample: base64(fixture('合同.pdf')) },
	];
}

/** The samples of the chapter's gradients, from the smallest on. */
async function gradients(): Promise<Array<{ format: Format; name: string; size: number; sample: string }>> {
	return [
		{ format: 'text', name: '文本 100 KiB 多行', size: 100 * KiB, sample: textOf(100 * KiB, true) },
		{ format: 'text', name: '文本 2 MiB 多行', size: 2 * MiB, sample: textOf(2 * MiB, true) },
		{ format: 'text', name: '文本 2 MiB 单行', size: 2 * MiB, sample: textOf(2 * MiB, false) },
		{ format: 'text', name: '文本 20 MiB 多行', size: 20 * MiB, sample: textOf(20 * MiB, true) },
		{ format: 'csv', name: 'CSV 1 千行', size: 1_000, sample: csvOf(1_000) },
		{ format: 'csv', name: 'CSV 1 万行', size: 10_000, sample: csvOf(10_000) },
		{ format: 'csv', name: 'CSV 10 万行', size: 100_000, sample: csvOf(100_000) },
		{ format: 'html', name: 'HTML 1 段', size: 1, sample: htmlOf(1) },
		{ format: 'html', name: 'HTML 20 段含不结束的脚本', size: 20, sample: htmlOf(20) },
		{ format: 'docx', name: 'Word 10 页', size: 10, sample: base64(await docxOf(10)) },
		{ format: 'docx', name: 'Word 50 页', size: 50, sample: base64(await docxOf(50)) },
		{ format: 'docx', name: 'Word 200 页', size: 200, sample: base64(await docxOf(200)) },
		{ format: 'pptx', name: '演示 10 页', size: 10, sample: base64(await pptxOf(10)) },
		{ format: 'pptx', name: '演示 50 页', size: 50, sample: base64(await pptxOf(50)) },
		{ format: 'pptx', name: '演示 200 页', size: 200, sample: base64(await pptxOf(200)) },
		{ format: 'xlsx', name: '表格 10 张工作表', size: 10, sample: base64(await xlsxOf(10, 100)) },
		{ format: 'xlsx', name: '表格 1 万使用格', size: 10_000, sample: base64(await xlsxOf(1, 10_000)) },
		{ format: 'xlsx', name: '表格 50 张工作表', size: 50, sample: base64(await xlsxOf(50, 100)) },
		{ format: 'xlsx', name: '表格 200 张工作表', size: 200, sample: base64(await xlsxOf(200, 100)) },
		{ format: 'xlsx', name: '表格 10 万使用格', size: 100_000, sample: base64(await xlsxOf(1, 100_000)) },
		{ format: 'pdf', name: 'PDF 3 页', size: 3, sample: base64(fixture('合同.pdf')) },
		{ format: 'pdf', name: 'PDF 100 页', size: 100, sample: base64(await pdfOf(100)) },
		{ format: 'pdf', name: 'PDF 500 页', size: 500, sample: base64(await pdfOf(500)) },
	];
}

const median = (times: number[]): number => [...times].sort((a, b) => a - b)[Math.floor(times.length / 2)]!;
const round = (ms: number): number => Math.round(ms);

test.describe('Q03 @stress', () => {
	test.describe.configure({ timeout: 1_200_000 });

	test('the basic samples opened five times over, each in a page of its own: the time to the first operable picture, its median and its slowest', async ({ browser }) => {
		const rows: string[] = [];
		for (const { format, name, sample } of await basic()) {
			const times: number[] = [];
			for (let opening = 0; opening < 5; opening += 1) {
				const context = await browser.newContext();
				const page = await context.newPage();
				await page.goto('');
				times.push(await ways[format].open(page, sample));
				expect(await ways[format].shown(page)).not.toBeNull();
				await context.close();
			}
			rows.push(`${format.padEnd(5)} ${name.padEnd(12)} median ${String(round(median(times))).padStart(6)} ms   slowest ${String(round(Math.max(...times))).padStart(6)} ms   all ${times.map(round).join(', ')} ms`);
		}
		console.log(`STRESS cold starts, a headless browser on the test machine:\n${rows.join('\n')}`);
	});

	test('each format opened and closed twenty times in one page: the documents, the nodes, the listeners and the workers of the browser are as they were', async ({ page, browser }) => {
		const cdp = await page.context().newCDPSession(page);
		const whole = await browser.newBrowserCDPSession();
		type Held = { documents: number; nodes: number; listeners: number; pages: number; workers: number; onWindow: number; onDocument: number };
		// The listeners on the window and on the document themselves: what stays there stays for the page, whoever put it there.
		const on = async (expression: string): Promise<number> => {
			const { result } = await cdp.send('Runtime.evaluate', { expression });
			return result.objectId ? (await cdp.send('DOMDebugger.getEventListeners', { objectId: result.objectId })).listeners.length : -1;
		};
		// Counted after the garbage has been taken: a node let go of is counted until it is collected, and a count taken before would say
		// "left behind" of what only waits for the collector. What is counted then is what is held.
		const held = async (): Promise<Held> => {
			await cdp.send('HeapProfiler.collectGarbage');
			const counters = await cdp.send('Memory.getDOMCounters');
			const targets = (await whole.send('Target.getTargets')).targetInfos;
			return {
				documents: counters.documents,
				nodes: counters.nodes,
				listeners: counters.jsEventListeners,
				pages: targets.filter((one) => one.type === 'page').length,
				workers: targets.filter((one) => one.type !== 'page').length,
				onWindow: await on('window'),
				onDocument: await on('document'),
			};
		};
		await page.goto('');
		const start = await held();
		const rows: string[] = [];
		for (const { format, sample } of await basic()) {
			const times: number[] = [];
			// Counted after every fifth opening: what stays once is told apart from what grows with every opening.
			const marks: Held[] = [];
			for (let opening = 0; opening < 20; opening += 1) {
				times.push(await ways[format].open(page, sample));
				expect(await ways[format].shown(page)).not.toBeNull();
				await ways[format].close(page);
				if (opening % 5 === 4) {
					// Let what is let go be taken: workers end a moment after they are told to.
					await page.waitForTimeout(1_500);
					marks.push(await held());
				}
			}
			const fifth = marks[0]!;
			const tenth = marks[1]!;
			const end = marks[3]!;
			const trend = (read: (one: Held) => number): string => `${read(start)}->${marks.map((one) => read(one)).join('->')}`;
			rows.push(
				`${format.padEnd(5)} open ${String(round(median(times))).padStart(5)} ms median  documents ${trend((one) => one.documents)}  pages ${trend((one) => one.pages)}  workers ${trend((one) => one.workers)}  nodes ${trend((one) => one.nodes)}  listeners ${trend((one) => one.listeners)}  on window ${trend((one) => one.onWindow)}  on document ${trend((one) => one.onDocument)}`,
			);
			// Written as it is measured, so that a failure leaves what was seen.
			console.log(`STRESS twenty openings and closings ${rows.at(-1)}`);
			// No document and no page stays behind. What a format keeps once — an engine its views share — is kept once: as many workers after
			// the twentieth opening as after the fifth, and no pile of nodes or listeners growing from the tenth opening to the twentieth.
			expect([end.documents, end.pages], format).toEqual([start.documents, start.pages]);
			expect(end.workers, `${format} workers`).toBe(fifth.workers);
			expect(end.nodes, `${format} nodes`).toBeLessThanOrEqual(tenth.nodes + 300);
			expect(end.listeners, `${format} listeners`).toBeLessThanOrEqual(tenth.listeners + 300);
		}
		console.log(`STRESS twenty openings and closings:\n${rows.join('\n')}`);
	});

	test('the gradients of the chapter: every sample opens, or is refused in the plugin’s own words', async ({ page }) => {
		await page.goto('');
		const rows: string[] = [];
		for (const { format, name, size, sample } of await gradients()) {
			const began = Date.now();
			let refusal = '';
			try {
				await ways[format].open(page, sample);
			} catch (error) {
				refusal = error instanceof Error ? error.message.split('\n')[0] ?? '' : String(error);
			}
			const whole = Date.now() - began;
			let more = '';
			if (format === 'html' && size === 20) {
				// Of twenty scripts, the one that does not end is stopped within its budget, and the page goes on answering.
				await expect(page.locator('.anyview-html .anyview-status').filter({ hasText: /停止|预算|无响应/ }).first()).toBeVisible({ timeout: 8_000 });
				more = '  the script that does not end is stopped';
			}
			const what = refusal ? `refused: ${refusal.slice(0, 90)}` : `opened${more}`;
			rows.push(`${format.padEnd(5)} ${name.padEnd(22)} ${String(whole).padStart(6)} ms  ${what}`);
			// Opened, or refused in the plugin's own words — of a size, a limit, a format — never by a crash or a timeout, whose words are
			// the browser's or the harness's.
			expect(refusal, name).toMatch(refusal ? /^(?!.*(closed|crashed|Timeout|timed out)).*(超过|超限|过大|无法|不支持|只读|预算)/ : /^$/);
			await ways[format].close(page).catch(() => undefined);
			await page.waitForTimeout(300);
		}
		console.log(`STRESS the gradients, a headless browser on the test machine:\n${rows.join('\n')}`);
	});
});
