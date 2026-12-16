import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import type { FrameLocator, Page } from '@playwright/test';
import { expect, test } from './watch';

/*
 * A document shown in a window apart from the one the plugin's code runs in — what a tab is once popped out to a window of its own. It is
 * stood in for by a frame of the page: the plugin's code runs in the page, the document is shown in the frame, and the frame has a window of
 * its own, as a popped-out tab has. Nothing pressed or typed in the frame reaches the page's document, and nothing of the frame is an
 * instance of the page's own classes — so a listener on the page's document, or a test against one of its classes, works in the page and
 * nowhere else.
 */

const fixture = (name: string): string => readFileSync(join(import.meta.dirname, '../fixtures/source', name)).toString('base64');
/** The frame the document is shown in; Playwright looks into shadow trees by itself. */
const apart = (page: Page): FrameLocator => page.frameLocator('iframe');
/** The slide of the samples, in EMU: 13.33 by 7.5 inches. */
const SLIDE_WIDTH = 12_192_000;
const SLIDE_HEIGHT = 6_858_000;
type Placed = { sourceId: number; kind: string; x: number; y: number; width: number; height: number };
type Place = { x: number; y: number; width: number; height: number };
type Spot = { x: number; y: number };

const deck = (page: Page, method: string, args: unknown[] = []): Promise<unknown> =>
	page.evaluate(([name, rest]) => window.__anyviewHarness.officeDeck(name, rest), [method, args] as const);
const objects = (page: Page): Promise<Placed[]> => deck(page, 'shapes') as Promise<Placed[]>;
const chosen = (page: Page): Promise<string[]> => page.evaluate(async () => ((await window.__anyviewHarness.officeDeck('selection', [])) as { shapes: string[] }).shapes);
const engine = (page: Page, method: string): Promise<unknown> => page.evaluate((name) => window.__anyviewHarness.officeCall(name), method);

/**
 * Where an element of the frame's document is on the screen — brought into view first when asked — with the frame's own place added to the
 * element's place in it.
 */
async function place(page: Page, find: string, intoView = false): Promise<Place> {
	const scroll = (selector: string): void => {
		const root = document.querySelector('iframe')!.contentDocument!.querySelector('#office-host .anyview-office-shadow-host')!.shadowRoot!;
		root.querySelector<HTMLElement>(selector)!.scrollIntoView({ block: 'center' });
	};
	if (intoView) {
		await page.evaluate(scroll, find);
		await page.waitForTimeout(500);
	}
	return page.evaluate((selector) => {
		const frame = document.querySelector('iframe')!;
		const root = frame.contentDocument!.querySelector('#office-host .anyview-office-shadow-host')!.shadowRoot!;
		const box = root.querySelector<HTMLElement>(selector)!.getBoundingClientRect();
		const outer = frame.getBoundingClientRect();
		return { x: box.x + outer.x, y: box.y + outer.y, width: box.width, height: box.height };
	}, find);
}

/** Whether what matches in the frame's document is of that document and no instance of the page's own `HTMLElement`: another window's. */
const ofAnotherWindow = (page: Page, find: string, inShadow = false): Promise<boolean> =>
	page.evaluate(([selector, shadow]) => {
		const doc = document.querySelector('iframe')!.contentDocument!;
		const scope: Document | ShadowRoot = shadow ? doc.querySelector('#office-host .anyview-office-shadow-host')!.shadowRoot! : doc;
		const one = scope.querySelector(selector);
		return one !== null && one.ownerDocument !== document && !(one instanceof HTMLElement);
	}, [find, inShadow] as const);

/** What the layer over the canvas shows while the pointer is down and moving, as each part of it is styled. */
const layerStyles = (page: Page): Promise<string[]> =>
	page.evaluate(
		() =>
			Array.from(
				document.querySelector('iframe')!.contentDocument!.querySelector('#office-host .anyview-office-shadow-host')!.shadowRoot!.querySelectorAll<HTMLElement>('.anyview-pptx-layer > div'),
			).map((one) => one.style.cssText),
	);

/** A place on the slide, in EMU, as a point on the screen. */
const spot = (at: Place, x: number, y: number): Spot => ({ x: at.x + at.width * (x / SLIDE_WIDTH), y: at.y + at.height * (y / SLIDE_HEIGHT) });
const middle = (one: Placed): Spot => ({ x: one.x + one.width / 2, y: one.y + one.height / 2 });
const picture = (ones: Placed[]): Placed => ones.find((one) => one.kind === 'picture')!;
/** How far an object's middle is from a place, as a share of the slide: across and down. */
const offBy = (one: Placed, at: Spot): [number, number] => [Math.abs(middle(one).x - at.x) / SLIDE_WIDTH, Math.abs(middle(one).y - at.y) / SLIDE_HEIGHT];

/** A drag on the slide from one place to another, in EMU, in a few steps; what the layer shows just before the end is given to `midway`. */
async function dragOn(page: Page, from: Spot, to: Spot, midway: (shown: string[]) => void): Promise<void> {
	const at = await place(page, '[data-testid="pptx-slide-canvas"]');
	const start = spot(at, from.x, from.y);
	const end = spot(at, to.x, to.y);
	await page.mouse.move(start.x, start.y);
	await page.mouse.down();
	await page.mouse.move(start.x + (end.x - start.x) * 0.5, start.y + (end.y - start.y) * 0.5, { steps: 5 });
	await page.mouse.move(start.x + (end.x - start.x) * 0.975, start.y + (end.y - start.y) * 0.975, { steps: 4 });
	midway(await layerStyles(page));
	await page.mouse.move(end.x, end.y, { steps: 3 });
	await page.mouse.up();
	await page.waitForTimeout(350);
}

test('Q03 a deck shown in a window apart: the picture is dragged with what the layer over the canvas shows and snaps, an object is taken away by a key, and the keys of a show are the show’s', async ({ page }) => {
	await page.goto('');
	const made = await page.evaluate(([text, inFrame]) => window.__anyviewHarness.createOffice('pptx', text, false, inFrame), [fixture('演示.pptx'), true] as [string, boolean]);
	expect(made.ready, made.error).toBe(true);
	await expect.poll(async () => (await deck(page, 'view.snapshot.layout')) !== null).toBe(true);
	const before = await objects(page);
	expect(before.length).toBeGreaterThan(1);
	// That it is another window the deck is shown in.
	expect(await ofAnotherWindow(page, '#office-host')).toBe(true);
	expect(await ofAnotherWindow(page, '[data-testid="pptx-slide-canvas"]', true)).toBe(true);

	// The picture dragged to the middle of the slide: just before the end, the layer over the canvas shows lines that say what it snaps to,
	// and it is let go exactly there. The layer listens for the pointer on the document the deck belongs to — not on the page's, which a
	// drag in the frame never reaches.
	const middleOf = { x: SLIDE_WIDTH / 2, y: SLIDE_HEIGHT / 2 };
	const canvas = await place(page, '[data-testid="pptx-slide-canvas"]');
	const shot = picture(before);
	const press = spot(canvas, middle(shot).x, middle(shot).y);
	await page.mouse.click(press.x, press.y);
	await expect.poll(() => chosen(page)).toHaveLength(1);
	let shown: string[] = [];
	await dragOn(page, middle(shot), middleOf, (what) => {
		shown = what;
	});
	expect([shown.some((one) => one.includes('border-left: 1px solid')), shown.some((one) => one.includes('border-top: 1px solid'))]).toEqual([true, true]);
	expect(offBy(picture(await objects(page)), middleOf)).toEqual([0, 0]);

	// The Delete key takes the chosen object away through the layer: the key of that window is heard there too.
	await page.keyboard.press('Delete');
	await expect.poll(async () => (await objects(page)).length).toBe(before.length - 1);
	expect((await objects(page)).map((one) => one.sourceId)).not.toContain(shot.sourceId);

	// A show begun from the deck's own controls takes the keys typed in that window: on to the next slide, back, and out.
	await apart(page).locator('.anyview-pptx-tools button[title^="从当前幻灯片开始放映"]').click();
	const show = apart(page).locator('[data-testid="anyview-pptx-show"]');
	const counter = apart(page).locator('[data-testid="anyview-pptx-show-page"]');
	await expect(show).toBeVisible();
	await expect(counter).toHaveText('1 / 3');
	await page.keyboard.press('ArrowRight');
	await expect(counter).toHaveText('2 / 3');
	await page.keyboard.press('ArrowRight');
	await expect(counter).toHaveText('3 / 3');
	await page.keyboard.press('ArrowLeft');
	await expect(counter).toHaveText('2 / 3');
	await page.keyboard.press('Escape');
	await expect(show).toHaveCount(0);
	expect(await page.evaluate(() => window.__anyviewHarness.officeDeck('isLocked', []))).toBe(false);
});

test('Q03 a PDF shown in a window apart: Enter in the field of more than one line makes a new line and leaves the field be', async ({ page }) => {
	await page.goto('');
	const opened = await page.evaluate(([text, inFrame]) => window.__anyviewHarness.pdf.open(text, { frame: inFrame }), [fixture('合同.pdf'), true] as [string, boolean]);
	expect(opened.ready, opened.error).toBe(true);
	// The form is on page 3; its controls exist once the page is in view.
	await page.evaluate(() => window.__anyviewHarness.pdf.goTo(2));
	// The one field of more than one line is the one area among the controls.
	const area = apart(page).locator('textarea.anyview-pdf-field-control');
	await expect(area).toBeVisible();
	expect(await ofAnotherWindow(page, 'textarea.anyview-pdf-field-control')).toBe(true);
	await area.fill('');
	await area.pressSequentially('第一行');
	await area.press('Enter');
	// Enter made a new line — the field was not left, nor the line refused.
	await expect(area).toBeFocused();
	await area.pressSequentially('第二行');
	expect(await area.inputValue()).toBe('第一行\n第二行');
	await area.blur();
	await expect.poll(() => page.evaluate(() => window.__anyviewHarness.pdf.fieldControl('notes').value)).toBe('第一行\n第二行');
});

test('Q03 a document shown in a window apart: a row is taken away from the chart’s data in its panel, which stands in that window', async ({ page }) => {
	await page.goto('');
	const opened = await page.evaluate(([text, inFrame]) => window.__anyviewHarness.officeWordOpen(text, { frame: inFrame }), [fixture('项目.docx'), true] as [string, boolean]);
	expect(opened.ready, opened.error).toBe(true);
	// The chart is clicked where it stands, which puts the caret in its paragraph; its data is asked for from the controls in that window.
	const chart = await place(page, '.layout-run-chart > .layout-mirror-rect:first-child', true);
	await page.mouse.click(chart.x + chart.width / 2, chart.y + chart.height / 2);
	await expect.poll(async () => ((await engine(page, 'readSelectionInfo')) as { paraId?: string } | null)?.paraId).toBe('40000007');
	await apart(page).locator('.anyview-word-tools').getByRole('button', { name: '图表数据…', exact: true }).click();
	const panel = apart(page).locator('.anyview-dialog');
	await expect(panel).toBeVisible();
	expect(await ofAnotherWindow(page, '.anyview-dialog')).toBe(true);
	await panel.getByRole('button', { name: '＋分类' }).click();
	await expect(panel.locator('tbody tr')).toHaveCount(3);
	// A press on a button of the panel's table is found by the panel: the press's target is of another window than the page's classes.
	await panel.getByRole('button', { name: '删去第 3 行' }).click();
	await expect(panel.locator('tbody tr')).toHaveCount(2);
	// Left without a change to the document.
	await panel.getByRole('button', { name: '取消', exact: true }).click();
	await expect(panel).toBeHidden();
});
