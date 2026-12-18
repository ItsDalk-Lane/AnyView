/**
 * Scribe S11: what is one step of the text editor's history. Typing going on is one step; a replacement made from the find bar
 * — all of them or the one in view — and a paste are steps of their own, however soon they follow the typing. So one undo takes
 * back the replacement and leaves what was typed, the next takes back the typing, and redo goes over them in order.
 */
import type { Page } from '@playwright/test';
import { expect, test } from './watch';

const THREE = '甲\n乙\n甲';
const REPLACED = '壹\n乙\n壹';
const area = (page: Page) => page.locator('#editor-host textarea.anyview-text-area');
const value = (page: Page) => page.evaluate(() => window.__anyviewHarness.editorValue());
const undo = (page: Page) => page.evaluate(() => window.__anyviewHarness.editorUndo());
const redo = (page: Page) => page.evaluate(() => window.__anyviewHarness.editorRedo());
/** The key of the clipboard's paste, as the platform has it. */
const PASTE = process.platform === 'darwin' ? 'Meta+V' : 'Control+V';

/** Three lines put in at once, as the report's test did; `gap` is how long the typing is left before what comes next, in milliseconds. */
const typed = (page: Page, text: string, gap: number): Promise<void> =>
	page.evaluate(
		async ([source, wait]) => {
			const harness = window.__anyviewHarness;
			harness.createEditor('');
			harness.type(source);
			if (wait > 0) await new Promise((resolve) => window.setTimeout(resolve, wait));
		},
		[text, gap] as const,
	);

/** Replaces from the floating find panel, in the same moment: all there is, or the one in view. ⌥⌘F opens it with the replace row. */
const replaced = (page: Page, query: string, replacement: string, which: '全部替换' | '替换当前'): Promise<void> =>
	page.evaluate(
		([lookFor, put, button]) => {
			const host = document.getElementById('editor-host')!;
			const area = host.querySelector('textarea')!;
			area.focus();
			area.dispatchEvent(new KeyboardEvent('keydown', { key: 'f', ctrlKey: true, altKey: true, bubbles: true }));
			const find = (label: string) => Array.from(host.querySelectorAll('button')).find((one) => one.textContent === label)!;
			const search = host.querySelector<HTMLInputElement>('.anyview-find-panel input[type="search"]')!;
			const putIn = host.querySelector<HTMLInputElement>('.anyview-find-panel input[placeholder="替换为"]')!;
			search.value = lookFor;
			search.dispatchEvent(new Event('input'));
			putIn.value = put;
			find(button).click();
		},
		[query, replacement, which] as const,
	);

test.describe('steps of the text editor’s history (Scribe S11)', () => {
	for (const [gap, said] of [[0, 'at once'], [600, 'after 600 milliseconds']] as const) {
		test(`S11.1 three lines typed and all of “甲” replaced ${said}: the first undo brings the three lines back, the second clears, and redo goes in order`, async ({ page }) => {
			await page.goto('/');
			// One turn of the page, so that the replacement follows the typing at once.
			await typed(page, THREE, gap);
			await replaced(page, '甲', '壹', '全部替换');
			await expect(area(page)).toHaveValue(REPLACED);
			await undo(page);
			expect(await value(page)).toBe(THREE);
			await undo(page);
			expect(await value(page)).toBe('');
			await undo(page);
			expect(await value(page)).toBe('');
			await redo(page);
			expect(await value(page)).toBe(THREE);
			await redo(page);
			expect(await value(page)).toBe(REPLACED);
		});

		test(`S11.2 three lines typed and the one “甲” in view replaced ${said}: that replacement is a step of its own`, async ({ page }) => {
			await page.goto('/');
			await typed(page, THREE, gap);
			await replaced(page, '甲', '壹', '替换当前');
			await expect(area(page)).toHaveValue('壹\n乙\n甲');
			await undo(page);
			expect(await value(page)).toBe(THREE);
			await undo(page);
			expect(await value(page)).toBe('');
			await redo(page);
			expect(await value(page)).toBe(THREE);
			await redo(page);
			expect(await value(page)).toBe('壹\n乙\n甲');
		});
	}

	test('S11.3 a paste from the clipboard right after typing is a step of its own; the typing before it is one step', async ({ page, context }) => {
		await page.goto('/');
		await context.grantPermissions(['clipboard-read', 'clipboard-write']);
		await page.evaluate(() => window.__anyviewHarness.createEditor(''));
		const pasted = '粘贴的一行';
		await page.evaluate((text) => navigator.clipboard.writeText(text), pasted);
		const text = area(page);
		await text.focus();
		await text.pressSequentially('打字');
		// The clipboard's own key, at once.
		await text.press(PASTE);
		await expect(text).toHaveValue(`打字${pasted}`);
		await undo(page);
		expect(await value(page)).toBe('打字');
		await undo(page);
		expect(await value(page)).toBe('');
		await redo(page);
		expect(await value(page)).toBe('打字');
		await redo(page);
		expect(await value(page)).toBe(`打字${pasted}`);
	});

	test('S11.4 typing going on is still one step, and an undo and a redo are each a change the file sees', async ({ page }) => {
		await page.goto('/');
		await page.evaluate(() => window.__anyviewHarness.createEditor(''));
		const text = area(page);
		await text.focus();
		await text.pressSequentially('一二三');
		const typed = await page.evaluate(() => window.__anyviewHarness.editorRevision());
		await undo(page);
		// Three characters typed together are one step: one undo takes back all of them.
		expect(await value(page)).toBe('');
		const undone = await page.evaluate(() => window.__anyviewHarness.editorRevision());
		expect(undone).toBe(typed + 1);
		await redo(page);
		expect(await value(page)).toBe('一二三');
		expect(await page.evaluate(() => window.__anyviewHarness.editorRevision())).toBe(undone + 1);
	});
});
