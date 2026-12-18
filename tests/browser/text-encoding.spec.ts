/**
 * Scribe S09, at the boundary the report was made at: a text in an encoding that can only be read, opened by the
 * handler a tab uses, shown in the editor a tab shows, and saved by the coordinator — then read on the "disk"
 * again, as a new tab would read it.
 */
import type { Page } from '@playwright/test';
import { expect, test } from './watch';

/** `第一行：简体中文，“引号”。␍␊第二行——破折号、省略号……␊第三行␉结尾␊`, as GB18030. */
const GB_TEXT = '第一行：简体中文，“引号”。\r\n第二行——破折号、省略号……\n第三行\t结尾\n';
const GB_BYTES = [181, 218, 210, 187, 208, 208, 163, 186, 188, 242, 204, 229, 214, 208, 206, 196, 163, 172, 161, 176, 210, 253, 186, 197, 161, 177, 161, 163, 13, 10, 181, 218, 182, 254, 208, 208, 161, 170, 161, 170, 198, 198, 213, 219, 186, 197, 161, 162, 202, 161, 194, 212, 186, 197, 161, 173, 161, 173, 10, 181, 218, 200, 253, 208, 208, 9, 189, 225, 206, 178, 10];
/** `這是繁體中文，測試。␊`, as Big5: read as GB18030 without failing, and as other characters. */
const BIG5_TEXT = '這是繁體中文，測試。\n';
const BIG5_BYTES = [179, 111, 172, 79, 193, 99, 197, 233, 164, 164, 164, 229, 161, 65, 180, 250, 184, 213, 161, 67, 10];
/** `地区,产品,金额␍␊华东,笔,20␍␊华北,本,35␍␊`, as GB18030. */
const GB_CSV = '地区,产品,金额\r\n华东,笔,20\r\n华北,本,35\r\n';
const GB_CSV_BYTES = [181, 216, 199, 248, 44, 178, 250, 198, 183, 44, 189, 240, 182, 238, 13, 10, 187, 170, 182, 171, 44, 177, 202, 44, 50, 48, 13, 10, 187, 170, 177, 177, 44, 177, 190, 44, 51, 53, 13, 10];

const PATH = '文本/简体中文GB18030.txt';
const COPY = '文本/简体中文GB18030（UTF-8）.txt';
const CSV_COPY = '资料/销售明细（UTF-8）.csv';
/** What the editor shows: the text with its line endings as line breaks. */
const SHOWN = GB_TEXT.replace(/\r\n/g, '\n');

const utf8 = (bytes: number[]): string => new TextDecoder('utf-8', { fatal: true }).decode(new Uint8Array(bytes));
const open = (page: Page, bytes: number[], options: { encoding?: string; path?: string } = {}) =>
	page.evaluate(([data, settings]) => window.__anyviewHarness.openTextFile(data, settings), [bytes, options] as [number[], { encoding?: string; path?: string }]);
const state = (page: Page) => page.evaluate(() => window.__anyviewHarness.textFlowState());
const save = (page: Page) => page.evaluate(() => window.__anyviewHarness.textFlowSave());
const saveAs = (page: Page, path: string) => page.evaluate((to) => window.__anyviewHarness.textFlowSaveAs(to), path);
const area = (page: Page) => page.locator('#text-flow-host textarea.anyview-text-area');
const errors = (events: string[]) => events.filter((one) => one.startsWith('error'));
const read = (bytes: number[], encoding: string): string => new TextDecoder(encoding).decode(new Uint8Array(bytes));

test.describe('a text in an encoding that can only be read (Scribe S09)', () => {
	test('S09.1 a GB18030 text is shown as it is and takes no input — from the keyboard, the clipboard, the replace bar, a script or a save', async ({ page }) => {
		await page.goto('/');
		await open(page, GB_BYTES);
		expect(await area(page).inputValue()).toBe(SHOWN);
		expect(await area(page).evaluate((one: HTMLTextAreaElement) => one.readOnly)).toBe(true);
		// The tab is the text alone: no toolbar note, no copy button, no bottom status row. The encoding
		// is reported to the status bar, and the way to a copy is a menu entry.
		await expect(page.locator('#text-flow-host .anyview-text-toolbar')).toHaveCount(0);
		await expect(page.locator('#text-flow-host .anyview-text-status')).toHaveCount(0);
		expect(await page.evaluate(() => window.__anyviewHarness.editorStatus())).toContain('GB18030（只读）');
		// The status is told how the file was read.
		expect((await state(page)).events).toContain('warning: 已按 GB18030（只读） 读取，当前编码只能读取，可另存 UTF-8 副本');

		// Typed and pasted: the control is read-only, and nothing changes.
		await area(page).focus();
		await page.keyboard.type('实测');
		await page.keyboard.insertText('粘贴的字');
		expect(await area(page).inputValue()).toBe(SHOWN);

		// The floating find panel finds, and does not replace: ⌥⌘F opens it with the replace row.
		await area(page).focus();
		await page.keyboard.press('Control+Alt+f');
		await expect(page.locator('#text-flow-host .anyview-find-panel')).toBeVisible();
		await page.locator('#text-flow-host input[type="search"]').fill('中文');
		await page.locator('#text-flow-host button', { hasText: '↓' }).click();
		const found = await area(page).evaluate((one: HTMLTextAreaElement) => one.value.slice(one.selectionStart, one.selectionEnd));
		expect(found).toBe('中文');
		await expect(page.locator('#text-flow-host input[placeholder="替换为"]')).toBeDisabled();
		await expect(page.locator('#text-flow-host button', { hasText: /^替换当前$/ })).toBeDisabled();
		await expect(page.locator('#text-flow-host button', { hasText: /^全部替换$/ })).toBeDisabled();
		await page.locator('#text-flow-host button', { hasText: /^替换当前$/ }).dispatchEvent('click');
		await page.locator('#text-flow-host button', { hasText: /^全部替换$/ }).dispatchEvent('click');
		expect(await area(page).inputValue()).toBe(SHOWN);
		await page.keyboard.press('Escape');
		await expect(page.locator('#text-flow-host .anyview-find-panel')).toBeHidden();

		// What a page puts into the control is not the file's: a save puts the text back and says no error.
		await area(page).evaluate((one: HTMLTextAreaElement) => {
			one.value = `实测${one.value}`;
			one.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertText', data: '实测' }));
		});
		const saved = await save(page);
		expect(saved.ended).toBe(true);
		expect(errors(saved.events)).toEqual([]);
		expect(saved.events).toContain('save: a copy is what can be saved');
		expect(await area(page).inputValue()).toBe(SHOWN);
		const held = await state(page);
		expect(held.copyOnly).toBe(true);
		expect(held.dirty).toBe(false);
		expect(held.revision).toBe(0);
		expect(held.files).toEqual({ [PATH]: GB_BYTES });

		// Undo, redo and the keyboard's own save ask for nothing that is not there.
		await area(page).focus();
		await page.keyboard.press('Control+z');
		await page.keyboard.press('Control+Shift+z');
		expect(await area(page).inputValue()).toBe(SHOWN);
		await page.keyboard.press('Control+s');
		await expect.poll(async () => (await state(page)).events).toContain('copy asked');
		// The way to a copy is the editor's own menu entry, as the tab's ⋯ menu carries it.
		await page.evaluate(() => window.__anyviewHarness.editorMenu('另存为 UTF-8 副本…'));
		expect((await state(page)).events.filter((one) => one === 'copy asked')).toHaveLength(2);
	});

	test('S09.2 the copy is UTF-8, with every character, punctuation mark and ending as it was; the original is as it was; the copy is a file that can be edited and saved', async ({ page }) => {
		await page.goto('/');
		await open(page, GB_BYTES);
		expect(await saveAs(page, COPY)).toEqual({ ok: true, error: '' });
		const held = await state(page);
		// Read from the disk, strictly as UTF-8.
		expect(utf8(held.files[COPY]!)).toBe(GB_TEXT);
		expect(held.files[PATH]).toEqual(GB_BYTES);
		expect(held.copyOnly).toBe(true);
		// Not over the original, nor over a file that is already there.
		expect(await saveAs(page, PATH)).toMatchObject({ ok: false, error: expect.stringContaining('目标文件已存在') });
		expect(await saveAs(page, COPY)).toMatchObject({ ok: false, error: expect.stringContaining('目标文件已存在') });
		expect(Object.keys((await state(page)).files).sort()).toEqual([COPY, PATH].sort());
		expect((await state(page)).files[PATH]).toEqual(GB_BYTES);

		// Opened again as a tab does, the copy is a text that can be written back.
		await open(page, held.files[COPY]!, { path: COPY });
		expect((await state(page)).copyOnly).toBe(false);
		expect(await area(page).evaluate((one: HTMLTextAreaElement) => one.readOnly)).toBe(false);
		expect(await page.evaluate(() => window.__anyviewHarness.editorStatus())).toContain('UTF-8');
		await area(page).focus();
		// At the beginning, as the report put its word in.
		await area(page).evaluate((one: HTMLTextAreaElement) => one.setSelectionRange(0, 0));
		await page.keyboard.type('新的一行');
		const saved = await save(page);
		expect(saved.ended).toBe(true);
		expect(errors(saved.events)).toEqual([]);
		expect(saved.dirty).toBe(false);
		expect(utf8((await state(page)).files[COPY]!)).toBe(`新的一行${GB_TEXT}`);
	});

	test('S09.3 a text whose encoding was made out wrongly is read right with the one the user chooses; one it cannot be read with is refused', async ({ page }) => {
		await page.goto('/');
		const TRADITIONAL = '文本/繁體.txt';
		await open(page, BIG5_BYTES, { path: TRADITIONAL });
		expect(await area(page).inputValue()).not.toBe(BIG5_TEXT.replace(/\n/g, ''));
		expect(await area(page).inputValue()).not.toBe(BIG5_TEXT);
		await open(page, BIG5_BYTES, { path: TRADITIONAL, encoding: 'big5' });
		expect(await area(page).inputValue()).toBe(BIG5_TEXT);
		expect((await state(page)).events).toContain('warning: 已按所选的 Big5（只读） 读取；当前编码只能读取，可另存 UTF-8 副本');
		expect((await state(page)).copyOnly).toBe(true);
		expect(await saveAs(page, '文本/繁體（UTF-8）.txt')).toEqual({ ok: true, error: '' });
		expect(utf8((await state(page)).files['文本/繁體（UTF-8）.txt']!)).toBe(BIG5_TEXT);
		// Chosen as what it is, the GB18030 file reads as it did when it was made out.
		await open(page, GB_BYTES, { encoding: 'gb18030' });
		expect(await area(page).inputValue()).toBe(SHOWN);

		// An encoding the file cannot be read with opens nothing, and says how to go on.
		const refused = await page.evaluate(async ([data, settings]) => {
			try {
				await window.__anyviewHarness.openTextFile(data, settings);
				return 'opened';
			} catch (error) {
				return error instanceof Error ? error.message : String(error);
			}
		}, [GB_BYTES, { encoding: 'utf-8' }] as [number[], { encoding?: string }]);
		expect(refused).toContain('按当前编码无法解码，请选择其他编码');
	});

	test('S09.4 a CSV in such an encoding is not written back to its file, and its copy is UTF-8 with the edit', async ({ page }) => {
		await page.goto('/');
		await page.evaluate(([text, bytes]) => window.__anyviewHarness.createCsvFlow(text, bytes), [GB_CSV, GB_CSV_BYTES] as [string, number[]]);
		expect(await page.evaluate(() => window.__anyviewHarness.csvCell(1, 1))).toBe('笔');
		await page.evaluate(() => window.__anyviewHarness.csvEdit(1, 1, '彩笔'));
		const saved = await page.evaluate(() => window.__anyviewHarness.csvFlowSave());
		// Nothing is written to the file in its own encoding: the one way is the copy, and it is said so.
		expect(saved.ended).toBe(true);
		expect(saved.events.filter((one) => one.startsWith('copy-only'))).toEqual(['copy-only: 当前编码只能读取，可另存 UTF-8 副本']);
		expect(saved.events.filter((one) => one.startsWith('error'))).toEqual([]);
		expect(saved.disk).toBe(read(GB_CSV_BYTES, 'utf-8'));
		expect(saved.dirty).toBe(true);

		const made = await page.evaluate((path) => window.__anyviewHarness.csvFlowSaveAs(path), CSV_COPY);
		expect(made.ok).toBe(true);
		const expected = GB_CSV.replace('华东,笔,20', '华东,彩笔,20');
		expect(utf8(made.bytes)).toBe(expected);
		expect(await page.evaluate(() => window.__anyviewHarness.csvFlowState()).then((one) => one.disk)).toBe(read(GB_CSV_BYTES, 'utf-8'));

		// Opened again from the copy, as a tab does, it is a file that is saved over itself.
		await page.evaluate(([text, bytes]) => window.__anyviewHarness.createCsvFlow(text, bytes), [expected, made.bytes] as [string, number[]]);
		expect(await page.evaluate(() => window.__anyviewHarness.csvCell(1, 1))).toBe('彩笔');
		await page.evaluate(() => window.__anyviewHarness.csvEdit(1, 2, '25'));
		const again = await page.evaluate(() => window.__anyviewHarness.csvFlowSave());
		expect(again.events.filter((one) => one.startsWith('copy-only') || one.startsWith('error'))).toEqual([]);
		expect(again.disk).toBe(expected.replace('华东,彩笔,20', '华东,彩笔,25'));
		expect(again.dirty).toBe(false);
	});
});
