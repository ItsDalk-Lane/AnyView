/**
 * A question, a menu or a panel of the format editors belongs to the editor that asked for it. Closing the view while it is up — the
 * editor's element leaves the page, as a closed tab takes it — takes its full-screen layer away with it and ends it as when cancelled;
 * before, the layer stayed over the whole window and took every click. And it stays up for as long as its editor is in the page.
 */
import type { Locator, Page } from '@playwright/test';
import { BookPage, at, expect, fixture, fixtureBytes, test, toBase64 } from './xlsx-harness';

type Placed = { id?: string; kind: string; x: number; y: number; width: number; height: number };

const SLIDE_WIDTH = 12_192_000;
const SLIDE_HEIGHT = 6_858_000;
/** Longer than the few looks an open dialog is given before it is left alone. */
const LONGER_THAN_LOOKS = 900;

const layers = (page: Page): Locator => page.locator('.anyview-dialog-layer');
const tool = (page: Page, title: string) => page.locator(`.anyview-pptx-tools button[title^="${title}"]`);

/** What stands at the middle of the window: a layer left behind stands there. */
const covering = (page: Page): Promise<string> => page.evaluate(() => {
	const one = document.elementFromPoint(window.innerWidth / 2, window.innerHeight / 2);
	return one ? `${one.tagName.toLowerCase()}.${one.className.toString()}` : '';
});

/** The view is closed: its element leaves the page, as a closed tab takes it. */
const closeView = (page: Page): Promise<void> => page.evaluate(() => document.querySelector('#office-host')?.remove());

/** A click on the shade of a layer, as one makes to see whether it closes that way. It leaves the focus on the page, out of the layer. */
const shade = (page: Page): Promise<void> => page.mouse.click(6, 6);
const focusInLayer = (page: Page): Promise<boolean> => page.evaluate(() => !!document.activeElement?.closest('.anyview-dialog-layer'));
/** Whether the focus is in the element given, as it is a moment after a layer that takes it is shown. */
const focusedIn = (page: Page, one: Locator): Promise<boolean> => one.evaluate((el) => el.contains(el.ownerDocument.activeElement));
const slides = (page: Page): Promise<unknown[]> => page.evaluate(async () => (await window.__anyviewHarness.officeDeck('read', [])) as unknown[]);
const chosen = (page: Page): Promise<string[]> => page.evaluate(async () => (await window.__anyviewHarness.officeDeck('selection', [])) as { shapes: string[] }).then((one) => one.shapes);

/** The last layer is gone and nothing covers the window. */
async function gone(page: Page): Promise<void> {
	await expect(layers(page)).toHaveCount(0);
	expect(await covering(page)).not.toContain('anyview-dialog-layer');
}

async function openDeck(page: Page, name = '演示.pptx'): Promise<void> {
	await page.goto('/');
	const data = new Uint8Array(fixtureBytes(name));
	const made = await page.evaluate(([text]) => window.__anyviewHarness.createOffice('pptx', text, false), [toBase64(data)] as const);
	expect(made.ready, made.error).toBe(true);
	await page.evaluate(() => window.__anyviewHarness.officeCall('whenHydrated', []));
}

/** The picture of the slide in view, chosen by a click on it, as the user chooses an object. */
async function choosePicture(page: Page): Promise<void> {
	const ones = await page.evaluate(() => window.__anyviewHarness.officeDeck('shapes', [])) as Placed[];
	const picture = ones.find((one) => one.kind === 'picture');
	if (!picture) throw new Error('the slide has no picture');
	const frame = await page.evaluate(([width, height]) => {
		const one = document.querySelector('#office-host .anyview-office-shadow-host')!.shadowRoot!.querySelector<HTMLElement>('[data-testid="pptx-slide-canvas"]')!.getBoundingClientRect();
		return { left: one.left, top: one.top, across: one.width / width, down: one.height / height };
	}, [SLIDE_WIDTH, SLIDE_HEIGHT] as const);
	await page.mouse.click(frame.left + (picture.x + picture.width / 2) * frame.across, frame.top + (picture.y + picture.height / 2) * frame.down);
	await expect.poll(() => page.evaluate(async () => ((await window.__anyviewHarness.officeDeck('selection', [])) as { shapes: string[] }).shapes)).toContain(picture.id ?? '');
}

async function openWord(page: Page): Promise<void> {
	await page.goto('/');
	const made = await page.evaluate(([data]) => window.__anyviewHarness.officeWordOpen(data, {}), [fixture('项目.docx')] as const);
	expect(made.ready, made.error).toBe(true);
}

test.describe('a dialog, a menu or a panel ends with the editor that asked for it (S08)', () => {
	test('S08.9 the menu of a chosen object stays up while its editor is in the page, and is gone with it', async ({ page }) => {
		await openDeck(page);
		await choosePicture(page);
		await tool(page, '对象的其他操作').click();
		const menu = page.locator('.anyview-dialog-menu');
		await expect(menu).toBeVisible();
		await expect(menu.locator('.anyview-dialog-title')).toHaveText(/^「.+」$/);
		// Looked over several times, and left alone.
		await page.waitForTimeout(LONGER_THAN_LOOKS);
		await expect(menu).toBeVisible();
		await closeView(page);
		await gone(page);
	});

	test('S08.10 a question of the tools is gone with its editor, and what it asked is not done', async ({ page }) => {
		await openDeck(page);
		const before = await page.evaluate(() => window.__anyviewHarness.officeDeck('read', []));
		await tool(page, '删除当前幻灯片').click();
		const dialog = page.locator('.anyview-dialog');
		await expect(dialog.locator('.anyview-dialog-title')).toHaveText('删除第 1 页幻灯片？');
		await page.waitForTimeout(LONGER_THAN_LOOKS);
		await expect(dialog).toBeVisible();
		await closeView(page);
		await gone(page);
		// Ended as when cancelled: the slide is still there.
		expect(await page.evaluate(() => window.__anyviewHarness.officeDeck('read', []))).toEqual(before);
	});

	test('S08.11 the masters panel and the animation panel are gone with their editor', async ({ page }) => {
		await openDeck(page);
		await tool(page, '查看这一页所用的布局').click();
		const masters = page.locator('.anyview-masters-panel');
		await expect(masters).toBeVisible();
		await page.waitForTimeout(LONGER_THAN_LOOKS);
		await expect(masters).toBeVisible();
		await closeView(page);
		await gone(page);

		await openDeck(page);
		await tool(page, '查看和修改这一页的动画').click();
		const motion = page.locator('.anyview-motion-panel');
		await expect(motion).toBeVisible();
		await closeView(page);
		await gone(page);
	});

	test('S08.12 the fonts of a document, its chart panel and a question of the workbook are gone with their editors', async ({ page }) => {
		await openWord(page);
		await page.locator('#office-host .anyview-word-tools').getByRole('button', { name: '字体…', exact: true }).click();
		const rows = page.locator('.anyview-word-rows');
		await expect(rows).toBeVisible();
		await closeView(page);
		await gone(page);

		await openWord(page);
		await page.locator('#office-host .anyview-word-tools').getByRole('button', { name: '插入图表…', exact: true }).click();
		const chart = page.locator('.anyview-chart-panel');
		await expect(chart).toBeVisible();
		await page.waitForTimeout(LONGER_THAN_LOOKS);
		await expect(chart).toBeVisible();
		await closeView(page);
		await gone(page);

		const book = new BookPage(page);
		await book.open();
		await book.select('明细', at(1, 0));
		await book.button('筛选…').click();
		const filter = page.locator('.anyview-dialog');
		await expect(filter.locator('input[name="area"]')).toBeVisible();
		await closeView(page);
		await gone(page);
	});

	test('S08.13 a dialog asked for by an editor that is already out of the page is not shown', async ({ page }) => {
		await openDeck(page);
		// The control is used after its editor has left the page, as a step that was begun before does.
		await page.evaluate(() => {
			const host = document.querySelector('#office-host')!;
			const button = Array.from(host.querySelectorAll('button')).find((one) => (one.getAttribute('title') ?? '').startsWith('查看这一页所用的布局'))!;
			host.remove();
			button.click();
		});
		await page.waitForTimeout(LONGER_THAN_LOOKS);
		await gone(page);
	});

	test('S08.14 a dialog answered or closed as usual is gone at once, and the next one opens and works', async ({ page }) => {
		await openDeck(page);
		await tool(page, '删除当前幻灯片').click();
		const dialog = page.locator('.anyview-dialog');
		await expect(dialog).toBeVisible();
		await page.keyboard.press('Escape');
		await gone(page);
		await tool(page, '删除当前幻灯片').click();
		await dialog.locator('button', { hasText: '不删除' }).click();
		await gone(page);
		await expect(tool(page, '删除当前幻灯片')).toBeEnabled();
		expect(await page.evaluate(() => window.__anyviewHarness.officeDeck('read', []))).toHaveLength(3);
	});

	test('S08.15 Escape ends a question from wherever the focus is — left on the page by a click on its shade — and what is under the layer keeps its own', async ({ page }) => {
		await openDeck(page);
		await choosePicture(page);
		const picture = await chosen(page);
		await tool(page, '删除当前幻灯片').click();
		await expect(page.locator('.anyview-dialog')).toBeVisible();
		// The focus came into the question; a click on its shade took it back out. Pressed there, the key is still the question's.
		await expect.poll(() => focusInLayer(page)).toBe(true);
		await shade(page);
		expect(await focusInLayer(page)).toBe(false);
		await page.keyboard.press('Escape');
		await gone(page);
		// The picture is chosen as it was and the slide is still there: nothing under the layer was told of the key.
		expect(await chosen(page)).toEqual(picture);
		expect(await slides(page)).toHaveLength(3);
	});

	test('S08.16 the same of a form, and the next one is filled and applied as usual', async ({ page }) => {
		await openDeck(page);
		await tool(page, '修改当前幻灯片的演讲者备注').click();
		const form = page.locator('.anyview-dialog');
		await expect(form).toBeVisible();
		await expect.poll(() => focusInLayer(page)).toBe(true);
		await shade(page);
		expect(await focusInLayer(page)).toBe(false);
		await page.keyboard.press('Escape');
		await gone(page);
		expect(await slides(page)).toHaveLength(3);
		// Asked again: what is typed is applied, and the layer is gone at once.
		await tool(page, '修改当前幻灯片的演讲者备注').click();
		await form.locator('textarea[name="notes"]').fill('按 Esc 之后再写');
		await form.locator('button', { hasText: /^应用$/ }).click();
		await gone(page);
		expect(((await slides(page)) as Array<{ notes: string }>).map((one) => one.notes)).toContain('按 Esc 之后再写');
	});

	test('S08.17 the masters panel and the animation panel too: their focus comes a moment after they open, and Escape ends them from outside', async ({ page }) => {
		await openDeck(page);
		await tool(page, '查看这一页所用的布局').click();
		await expect(page.locator('.anyview-masters-panel')).toBeVisible();
		await expect.poll(() => focusInLayer(page)).toBe(true);
		await shade(page);
		expect(await focusInLayer(page)).toBe(false);
		await page.keyboard.press('Escape');
		await gone(page);

		await openDeck(page);
		await tool(page, '查看和修改这一页的动画').click();
		await expect(page.locator('.anyview-motion-panel')).toBeVisible();
		await expect.poll(() => focusInLayer(page)).toBe(true);
		await shade(page);
		expect(await focusInLayer(page)).toBe(false);
		await page.keyboard.press('Escape');
		await gone(page);
	});

	test('S08.18 a question over a panel: Escape ends the question alone, and the next Escape ends the panel — its focus went with the question', async ({ page }) => {
		await openDeck(page);
		await tool(page, '查看这一页所用的布局').click();
		const panel = page.locator('.anyview-masters-panel');
		await expect(panel).toBeVisible();
		const copy = panel.locator('.anyview-masters-row', { has: page.locator('.anyview-masters-ask', { hasText: /^独立样式$/ }) }).locator('button', { hasText: '为这一页复制一份母版…' });
		await copy.click();
		const asking = page.locator('.anyview-dialog:not(.anyview-masters-panel)');
		await expect(asking).toBeVisible();
		await expect(layers(page)).toHaveCount(2);
		await expect.poll(() => focusedIn(page, asking)).toBe(true);
		// The first key is the question's alone: the panel under it stays.
		await page.keyboard.press('Escape');
		await expect(asking).toHaveCount(0);
		await expect(panel).toBeVisible();
		// With the question gone the focus is on the page, not in the panel; the key still ends it, and the master was not copied.
		expect(await focusInLayer(page)).toBe(false);
		await page.keyboard.press('Escape');
		await gone(page);
		expect(await slides(page)).toHaveLength(3);
	});

	test('S08.19 the same when the question has not taken the focus yet — it is still on the button of the panel that asked: the question ends, the panel stays', async ({ page }) => {
		await openDeck(page);
		await tool(page, '查看这一页所用的布局').click();
		const panel = page.locator('.anyview-masters-panel');
		await expect(panel).toBeVisible();
		const copy = panel.locator('.anyview-masters-row', { has: page.locator('.anyview-masters-ask', { hasText: /^独立样式$/ }) }).locator('button', { hasText: '为这一页复制一份母版…' });
		await copy.click();
		const asking = page.locator('.anyview-dialog:not(.anyview-masters-panel)');
		await expect(asking).toBeVisible();
		await expect(layers(page)).toHaveCount(2);
		// The focus is put back where the press that asked left it, as it is in the moment before the question takes it.
		await expect.poll(() => focusedIn(page, asking)).toBe(true);
		await copy.evaluate((one) => one.focus());
		expect(await focusedIn(page, asking)).toBe(false);
		await page.keyboard.press('Escape');
		await expect(asking).toHaveCount(0);
		await expect(panel).toBeVisible();
		// The panel drew itself again as the question ended, and the focus is on the page: the key still ends it.
		await expect.poll(() => focusInLayer(page)).toBe(false);
		expect(await slides(page)).toHaveLength(3);
		await page.keyboard.press('Escape');
		await gone(page);
	});
});
