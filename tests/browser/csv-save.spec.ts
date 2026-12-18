/**
 * Scribe S04, S05 and S12, at the boundary the report was made at: the CSV editor a tab shows, its export
 * verified by the handler and written by the save coordinator, the file opened again from what was written,
 * and the paging of a long file.
 */
import type { Page } from '@playwright/test';
import { expect, test } from './watch';

/** The report's CSV 01 as it describes it: twelve records, the last of them not followed by a line ending. */
const SALES = [
	'编号,产品,地区,数量,金额',
	'0001,笔,华东,3,30',
	'0002,纸,华北,5,50',
	'0003,墨,华南,2,20',
	'0004,尺,华东,4,40',
	'0005,袋,华北,1,10',
	'0006,盒,华南,6,60',
	'0007,钉,华东,2,20',
	'0008,绳,华北,3,30',
	'0009,胶,华南,1,10',
	'0010,带,华东,5,50',
	'0011,夹,华北,4,40',
	'0012,加急,华南,4,40',
].join('\n');
const EDITED = SALES.replace('0001,笔,华东', '0001,彩笔,华东');

const flow = (page: Page, text: string) =>
	page.evaluate((source: string) => window.__anyviewHarness.createCsvFlow(source), text);
const cell = (page: Page, record: number, column: number) => {
	const at: [number, number] = [record, column];
	return page.evaluate(([r, c]: [number, number]) => window.__anyviewHarness.csvCell(r, c), at);
};
const save = (page: Page) => page.evaluate(() => window.__anyviewHarness.csvFlowSave());
const toolbar = (page: Page, label: string) => page.evaluate((name: string) => window.__anyviewHarness.csvToolbar(name), label);
const step = async (page: Page, name: 'csvUndo' | 'csvRedo', times: number) => {
	for (let at = 0; at < times; at++) {
		await page.evaluate((method: string) => {
			const harness = window.__anyviewHarness;
			return method === 'csvUndo' ? harness.csvUndo() : harness.csvRedo();
		}, name);
	}
};
const refused = (events: string[]) => events.filter((one) => one.startsWith('error') || one.startsWith('conflict') || one.startsWith('copy-only'));

/** A long file: a header, then `count` records numbered from 1, the last followed by a line ending. */
const longFile = (count: number): string =>
	`${'编号,值'}\n${Array.from({ length: count }, (_, at) => `${String(at + 1).padStart(5, '0')},${at + 1}`).join('\n')}\n`;
const more = async (page: Page, times: number) => {
	for (let at = 0; at < times; at++) await page.evaluate(() => window.__anyviewHarness.csvPageButton('加载更多'));
};

test.describe('Scribe S04: an undo and a redo before the save', () => {
	test('the cell edited, undone and redone is saved over the original, as the one field it is', async ({ page }) => {
		await page.goto('/');
		await flow(page, SALES);
		await page.evaluate(() => window.__anyviewHarness.csvEdit(1, 1, '彩笔'));
		expect(await cell(page, 1, 1)).toBe('彩笔');
		await step(page, 'csvUndo', 1);
		expect(await cell(page, 1, 1)).toBe('笔');
		await step(page, 'csvRedo', 1);
		expect(await cell(page, 1, 1)).toBe('彩笔');
		const saved = await save(page);
		// The screen showed the edit all along; the file gets it now, and nothing else in it changes.
		expect(saved.ended).toBe(true);
		expect(saved.disk).toBe(EDITED);
		expect(saved.dirty).toBe(false);
		expect(saved.savedRevision).toBe(saved.revision);
		expect(refused(saved.events)).toEqual([]);
		await flow(page, saved.disk);
		expect(await cell(page, 1, 1)).toBe('彩笔');
		expect(await cell(page, 12, 1)).toBe('加急');
	});

	test('once the first edit is saved, an undo back past the save and a redo are each saved against the file as it is', async ({ page }) => {
		await page.goto('/');
		await flow(page, SALES);
		await page.evaluate(() => window.__anyviewHarness.csvEdit(1, 1, '彩笔'));
		expect((await save(page)).disk).toBe(EDITED);
		await page.evaluate(() => window.__anyviewHarness.csvEdit(2, 1, '白纸'));
		expect((await save(page)).disk).toBe(EDITED.replace('0002,纸,华北', '0002,白纸,华北'));
		// Back over the last save: the file has 白纸, and the grid goes back to 纸.
		await step(page, 'csvUndo', 1);
		expect(await cell(page, 2, 1)).toBe('纸');
		const undone = await save(page);
		expect(undone.ended).toBe(true);
		expect(undone.disk).toBe(EDITED);
		expect(refused(undone.events)).toEqual([]);
		await step(page, 'csvRedo', 1);
		expect(await cell(page, 2, 1)).toBe('白纸');
		const redone = await save(page);
		expect(redone.disk).toBe(EDITED.replace('0002,纸,华北', '0002,白纸,华北'));
		await flow(page, redone.disk);
		expect(await cell(page, 1, 1)).toBe('彩笔');
		expect(await cell(page, 2, 1)).toBe('白纸');
	});

	test('three edits, one save, three undos and three redos: each save is checked against what the file holds', async ({ page }) => {
		await page.goto('/');
		await flow(page, SALES);
		await page.evaluate(() => window.__anyviewHarness.csvEdit(1, 3, '30'));
		await page.evaluate(() => window.__anyviewHarness.csvEdit(2, 3, '50'));
		await page.evaluate(() => window.__anyviewHarness.csvEdit(3, 3, '20'));
		const three = (await save(page)).disk;
		expect(three).toContain('0001,笔,华东,30,30');
		expect(three).toContain('0003,墨,华南,20,20');
		await step(page, 'csvUndo', 3);
		expect(await cell(page, 1, 3)).toBe('3');
		const back = await save(page);
		expect(back.disk).toBe(SALES);
		expect(refused(back.events)).toEqual([]);
		await step(page, 'csvRedo', 3);
		expect(await cell(page, 2, 3)).toBe('50');
		const again = await save(page);
		expect(again.disk).toBe(three);
		await flow(page, again.disk);
		expect(await cell(page, 3, 3)).toBe('20');
	});
});

test.describe('Scribe S05: sorting a file whose last record has no line ending', () => {
	test('the last record moved into the middle keeps a separator on each side, and nothing is glued to it', async ({ page }) => {
		await page.goto('/');
		await flow(page, SALES);
		// The amount column, ascending, equals keeping their order: 0012, the record without a line ending, goes
		// into the middle of the file. The order asked for is shown at once, and written only on request.
		await page.evaluate(() => window.__anyviewHarness.csvClick(1, 4));
		await toolbar(page, '升序');
		// Shown in the order asked for: the first row is the fifth record, 袋, with 10.
		expect((await page.evaluate(() => window.__anyviewHarness.csvPage())).first).toBe(5);
		expect(await page.evaluate(() => window.__anyviewHarness.csvStatus())).toContain('待应用排序：第 5 列升序');
		// The order asked for is a decision waiting: a thin banner says it, with the way to write it.
		await expect(page.locator('#csv-host .anyview-csv-sort-banner')).toContainText('尚未写入文件');
		expect(await page.evaluate(() => window.__anyviewHarness.csvFlowState())).toMatchObject({ dirty: false, disk: SALES });
		await toolbar(page, '将排序写入文件');
		expect(await cell(page, 1, 1)).toBe('袋');
		expect(await cell(page, 9, 1)).toBe('加急');
		const saved = await save(page);
		expect(saved.ended).toBe(true);
		expect(refused(saved.events)).toEqual([]);
		// Twelve records, each on a line of its own, and the file still without a line ending at its end.
		const lines = saved.disk.split('\n');
		expect(lines).toHaveLength(13);
		expect(lines.map((line) => line.split(',')[1])).toEqual(['产品', '袋', '胶', '墨', '钉', '笔', '绳', '尺', '夹', '加急', '纸', '带', '盒']);
		expect(saved.disk.endsWith('\n')).toBe(false);
		expect(saved.disk).toContain('0012,加急,华南,4,40\n0002,纸,华北,5,50');
		await flow(page, saved.disk);
		expect(await cell(page, 9, 1)).toBe('加急');
		expect(await cell(page, 12, 1)).toBe('盒');
	});
});

test.describe('Scribe S12: the last page of a long file', () => {
	/** What the note says: from which row to which, of how many; nulls when the grid shows all it has. */
	async function range(page: Page): Promise<{ from: number; to: number; total: number } | null> {
		const note = (await page.evaluate(() => window.__anyviewHarness.csvPageNote())).text;
		const found = /当前显示第 (\d+)–(\d+) 行，共 (\d+) 行/.exec(note);
		return found ? { from: Number(found[1]), to: Number(found[2]), total: Number(found[3]) } : null;
	}

	test('a file of whole pages: the last page has no way past it, and a way back', async ({ page }) => {
		await page.goto('/');
		await flow(page, longFile(10_000));
		expect(await range(page)).toEqual({ from: 1, to: 1000, total: 10_000 });
		await more(page, 9);
		expect(await range(page)).toEqual({ from: 9001, to: 10_000, total: 10_000 });
		expect((await page.evaluate(() => window.__anyviewHarness.csvPageNote())).buttons).not.toContain('加载更多');
		expect(await page.evaluate(() => window.__anyviewHarness.csvPage())).toEqual({ first: 9001, shown: 1000 });
		await page.evaluate(() => window.__anyviewHarness.csvPageButton('前一页'));
		expect(await page.evaluate(() => window.__anyviewHarness.csvPage())).toEqual({ first: 8001, shown: 1000 });
		await page.evaluate(() => window.__anyviewHarness.csvPageButton('回到首行'));
		expect(await page.evaluate(() => window.__anyviewHarness.csvPage())).toEqual({ first: 1, shown: 1000 });
	});

	test('a file with one record past the last whole page: that record is a page of its own', async ({ page }) => {
		await page.goto('/');
		await flow(page, `${longFile(10_000)}10001,10001`);
		await more(page, 10);
		expect(await range(page)).toEqual({ from: 10_001, to: 10_001, total: 10_001 });
		expect((await page.evaluate(() => window.__anyviewHarness.csvPageNote())).buttons).not.toContain('加载更多');
		expect(await page.evaluate(() => window.__anyviewHarness.csvPage())).toEqual({ first: 10_001, shown: 1 });
	});

	test('a filter that leaves fewer rows than the page shown brings the start back inside them', async ({ page }) => {
		await page.goto('/');
		await flow(page, longFile(20_000));
		await more(page, 19);
		expect(await range(page)).toEqual({ from: 19_001, to: 20_000, total: 20_000 });
		await toolbar(page, '筛选');
		await page.evaluate(() => window.__anyviewHarness.csvFilter(1, '1'));
		// The rows that are left still fill more than a page: the start is brought back to the last of their pages.
		const after = await range(page);
		expect(after).not.toBeNull();
		expect(after!.total).toBeGreaterThan(5000);
		expect(after!.total).toBeLessThan(20_000);
		expect(after!.from).toBeLessThanOrEqual(after!.total);
		expect(after!.to).toBe(after!.total);
		expect((await page.evaluate(() => window.__anyviewHarness.csvPage())).shown).toBe(after!.to - after!.from + 1);
		expect((await page.evaluate(() => window.__anyviewHarness.csvPageNote())).buttons).not.toContain('加载更多');
	});
});
