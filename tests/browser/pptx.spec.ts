/**
 * Slides as a deck is edited in a tab (chapter 10, P01): the list of slides and where the user is, a slide dragged to another place, copied
 * with notes of its own, hidden and shown again, taken away with what named it, a show that steps over the hidden ones, and what the saved
 * file says of it all — read apart from the editor.
 */
import { DocxPackage, childIn, elementsIn, joinPart } from '../../src/office/docx/package';
import { deckProblems, notesTextIn, slidesIn } from '../../src/office/pptx/slides';
import { shapesIn } from '../../src/office/pptx/shapes';
import { effectsIn, transitionIn } from '../../src/office/pptx/timing';
import { SLIDES, deckChanged, hiddenSlide, numberedIds, reordered, withReferences } from './pptx-samples';
import type { Page } from '@playwright/test';
import { expect, test, fixtureBytes } from './xlsx-harness';

type Slide = { id: string; number: number; hidden: boolean; part: string | null; notes: string; title: string };
type Placed = { id?: string; sourceId: number; kind: string; x: number; y: number; width: number; height: number; rotationDeg: number; text: string; name: string };

const source = (): Uint8Array => new Uint8Array(fixtureBytes('演示.pptx'));
/** The slide of the samples, in EMU: 13.33 by 7.5 inches. */
const SLIDE_WIDTH = 12_192_000;
const SLIDE_HEIGHT = 6_858_000;
/** What an object may be off by, as a share of the slide: half a percent of its width, or of its height. */
const WITHIN = 0.005;

async function open(page: Page, data: Uint8Array, readOnly = false): Promise<void> {
	const made = await page.evaluate(([text, only]: [string, boolean]) => window.__anyviewHarness.createOffice('pptx', text, only), [btoa(String.fromCharCode(...data)), readOnly] as [string, boolean]);
	expect(made.ready, made.error).toBe(true);
	await page.evaluate(() => window.__anyviewHarness.officeCall('whenHydrated', []));
}

const read = (page: Page): Promise<Slide[]> => page.evaluate(() => window.__anyviewHarness.officeDeck('read', [])) as Promise<Slide[]>;
const current = (page: Page): Promise<number> => page.evaluate(async () => (window.__anyviewHarness.officeDeck('current', []) as Promise<{ number: number } | null>).then((one) => one?.number ?? 0));
/** The slides as the list beside the tools names them. */
const listed = (page: Page) => page.locator('.anyview-pptx-slide option');
/** A control of the deck's tools, by what its tip says it does. */
const tool = (page: Page, title: string) => page.locator(`.anyview-pptx-tools button[title^="${title}"]`);
const status = (page: Page) => page.locator('.anyview-pptx-tools .anyview-word-status');
const thumbnails = (page: Page) => page.locator('#office-host .anyview-office-shadow-host aside > button');

/** Lets slide `from` go on slide `to`, by its top half or its bottom: dragged with the events a drag is made of. */
async function dragSlide(page: Page, from: number, to: number, half: 'top' | 'bottom'): Promise<void> {
	const marked = await page.evaluate(([source, target, by]) => {
		const root = document.querySelector('#office-host .anyview-office-shadow-host')!.shadowRoot!;
		const buttons = Array.from(root.querySelectorAll<HTMLElement>('aside > button'));
		const data = new DataTransfer();
		const box = buttons[target]!.getBoundingClientRect();
		const clientY = by === 'top' ? box.top + box.height / 4 : box.top + (box.height * 3) / 4;
		const init = { bubbles: true, cancelable: true, dataTransfer: data, clientX: box.left + box.width / 2, clientY };
		buttons[source]!.dispatchEvent(new DragEvent('dragstart', init));
		buttons[target]!.dispatchEvent(new DragEvent('dragover', init));
		const marked = buttons[target]!.getAttribute('data-drop');
		buttons[target]!.dispatchEvent(new DragEvent('drop', init));
		buttons[source]!.dispatchEvent(new DragEvent('dragend', init));
		return marked;
	}, [from, to, half] as const);
	// The strip says where the slide will land while it is over its target.
	expect(marked).toBe(half === 'top' ? 'before' : 'after');
}

/** The deck as the file holds it, read apart from the editor. */
async function told(bytes: Uint8Array): Promise<{ order: Array<[number, string, boolean]>; notes: string[]; problems: string[] }> {
	const pkg = await DocxPackage.open(bytes);
	const slides = slidesIn(pkg);
	return {
		order: slides.map((one) => [one.id, one.title, one.hidden]),
		notes: slides.map((one) => (one.notes ? (notesTextIn(pkg, one.part) ?? '') : '')),
		problems: deckProblems(pkg),
	};
}

test('P01.1 the slides are listed as the deck lists them, not by the numbers in the names of their parts; a hidden slide says so, and the list tells where the user is', async ({ page }) => {
	await page.goto('');
	await open(page, await deckChanged(source(), reordered, hiddenSlide(1)));
	await expect(page.locator('.anyview-pptx-slide option')).toHaveText(['1：丙', '2：甲', '3：乙（已隐藏）']);
	await expect(thumbnails(page)).toHaveCount(3);
	await expect(thumbnails(page).nth(2)).toHaveAttribute('aria-label', '第 3 页：乙（已隐藏）');
	await expect(thumbnails(page).nth(2).locator('.anyview-pptx-mark')).toHaveText('已隐藏');
	await expect(status(page)).toHaveText('第 1 / 3 页：丙');
	// The list is a way to another slide.
	await page.locator('.anyview-pptx-slide').selectOption('2');
	await expect(status(page)).toHaveText('第 2 / 3 页：甲');
	expect(await current(page)).toBe(2);
});

test('P01.3 丙 before 甲, 乙 copied with notes of its own and the first 乙 hidden: four slides in the editor, a show that steps over the hidden one, and a saved file that says the same', async ({ page }) => {
	await page.goto('');
	await open(page, source());
	await expect(thumbnails(page)).toHaveCount(3);
	// 丙 dragged onto the top half of 甲: it goes before 甲.
	await dragSlide(page, 2, 0, 'top');
	await expect(listed(page)).toHaveText(['1：丙', '2：甲', '3：乙']);
	await expect(status(page)).toHaveText('把第 3 页移到了第 1 页');
	// 乙 is copied; the copy is shown, and its notes are its own.
	await page.locator('.anyview-pptx-slide').selectOption('3');
	await tool(page, '复制当前幻灯片').click();
	await expect(listed(page)).toHaveText(['1：丙', '2：甲', '3：乙', '4：乙']);
	await expect(status(page)).toHaveText('复制了第 3 页幻灯片');
	expect(await current(page)).toBe(4);
	await tool(page, '修改当前幻灯片的演讲者备注').click();
	const dialog = page.locator('.anyview-dialog');
	await expect(dialog).toBeVisible();
	await dialog.locator('textarea[name="notes"]').fill('副本的备注');
	await dialog.locator('button', { hasText: '应用' }).click();
	await expect(page.locator('[data-testid="pptx-notes-textarea"]')).toHaveValue('副本的备注');
	let slides = await read(page);
	expect(slides.map((one) => one.notes)).toEqual(['', '甲页备注', '乙页备注', '副本的备注']);
	// The first 乙 is hidden: the list and its thumbnail say so, and the show steps over it.
	await page.locator('.anyview-pptx-slide').selectOption('3');
	await tool(page, '隐藏当前幻灯片').click();
	await expect(listed(page)).toHaveText(['1：丙', '2：甲', '3：乙（已隐藏）', '4：乙']);
	await expect(status(page)).toHaveText('第 3 页幻灯片已隐藏');
	await expect(thumbnails(page)).toHaveCount(4);
	await expect(thumbnails(page).nth(2)).toHaveAttribute('data-hidden', 'true');
	await expect(tool(page, '隐藏当前幻灯片')).toHaveText('取消隐藏');
	await expect(thumbnails(page).nth(3)).toHaveAttribute('data-hidden', 'false');
	// A show from the first slide: three slides are shown, and the hidden one is never one of them.
	await tool(page, '从第一页开始放映').click();
	const show = page.locator('[data-testid="anyview-pptx-show"]');
	await expect(show).toBeVisible();
	const counter = page.locator('[data-testid="anyview-pptx-show-page"]');
	await expect(counter).toHaveText('1 / 3');
	const seen: number[] = [await current(page)];
	for (const expected of ['2 / 3', '3 / 3', '3 / 3']) {
		await page.locator('[data-testid="anyview-pptx-show-next"]').click();
		await expect(counter).toHaveText(expected);
		seen.push(await current(page));
	}
	await page.locator('[data-testid="anyview-pptx-show-prev"]').click();
	await expect(counter).toHaveText('2 / 3');
	seen.push(await current(page));
	expect(seen).toEqual([1, 2, 4, 4, 2]);
	await page.locator('[data-testid="anyview-pptx-show-exit"]').click();
	await expect(show).toHaveCount(0);
	// The show ended, the slide the user was on when it began is shown again: 乙, the third.
	await expect.poll(() => current(page)).toBe(3);
	// The saved file, read apart: the order, the one hidden slide, and the two notes.
	const saved = await told(new Uint8Array(await page.evaluate(() => window.__anyviewHarness.officeExport())));
	expect(saved.order).toEqual([[258, '丙', false], [256, '甲', false], [257, '乙', true], [259, '乙', false]]);
	expect(saved.notes).toEqual(['', '甲页备注', '乙页备注', '副本的备注']);
	expect(saved.problems).toEqual([]);
	// One undo takes back the hiding alone; the order and the notes stay as they were.
	await tool(page, '撤销上一步').click();
	await expect(listed(page)).toHaveText(['1：丙', '2：甲', '3：乙', '4：乙']);
	slides = await read(page);
	expect(slides.map((one) => [one.title, one.hidden, one.notes])).toEqual([['丙', false, ''], ['甲', false, '甲页备注'], ['乙', false, '乙页备注'], ['乙', false, '副本的备注']]);
	await expect(tool(page, '隐藏当前幻灯片')).toHaveText('隐藏');
	await tool(page, '重做一步').click();
	await expect(listed(page)).toHaveText(['1：丙', '2：甲', '3：乙（已隐藏）', '4：乙']);
	slides = await read(page);
	expect(slides.map((one) => one.hidden)).toEqual([false, false, true, false]);
});

test('P01.3 a slide that a custom show, a section and a link still name is taken away with each of them cleaned up, and the file stands its check', async ({ page }) => {
	await page.goto('');
	await open(page, await deckChanged(source(), withReferences));
	await page.locator('.anyview-pptx-slide').selectOption('3');
	await tool(page, '删除当前幻灯片').click();
	const dialog = page.locator('.anyview-dialog');
	await expect(dialog).toBeVisible();
	await expect(dialog.locator('.anyview-dialog-title')).toHaveText('删除第 3 页幻灯片？');
	// Not deleted: the question is closed, and nothing changes.
	await dialog.locator('button', { hasText: '不删除' }).click();
	await expect(listed(page)).toHaveText(['1：甲', '2：乙', '3：丙']);
	await tool(page, '删除当前幻灯片').click();
	await page.locator('.anyview-dialog button', { hasText: /^删除$/ }).click();
	await expect(status(page)).toHaveText('删除了第 3 页幻灯片，并清理了自定义放映「简短放映」、节「第二节」、指向它的超链接');
	await expect(listed(page)).toHaveText(['1：甲', '2：乙']);
	const pkg = await DocxPackage.open(new Uint8Array(await page.evaluate(() => window.__anyviewHarness.officeExport())));
	const presentation = pkg.text('ppt/presentation.xml').replace(/>\s+</g, '><');
	expect(slidesIn(pkg).map((one) => [one.id, one.part])).toEqual([[256, SLIDES[0]], [257, SLIDES[1]]]);
	expect(presentation).not.toContain('custShow');
	expect(presentation).toMatch(/<p14:sldIdLst><p14:sldId id="256"\/><p14:sldId id="257"\/><\/p14:sldIdLst><\/p14:section><\/p14:sectionLst>/);
	expect(pkg.text(SLIDES[0])).not.toContain('hlinkClick');
	for (const gone of [SLIDES[2], 'ppt/notesSlides/notesSlide3.xml']) expect(pkg.has(gone), gone).toBe(false);
	for (const kept of ['ppt/media/image-1-1.png', 'ppt/charts/chart1.xml', 'ppt/notesSlides/notesSlide1.xml']) expect(pkg.has(kept), kept).toBe(true);
	expect(deckProblems(pkg)).toEqual([]);
	// One undo brings the slide back, with everything that named it.
	await tool(page, '撤销上一步').click();
	await expect(listed(page)).toHaveText(['1：甲', '2：乙', '3：丙']);
	const again = await DocxPackage.open(new Uint8Array(await page.evaluate(() => window.__anyviewHarness.officeExport())));
	expect(again.text('ppt/presentation.xml')).toContain('简短放映');
	expect(again.text(SLIDES[0])).toContain('hlinkClick');
});

test('P01.2 on a phone the slides are a strip along the top to swipe, and what is used least stands behind one button', async ({ page }) => {
	await page.goto('');
	await open(page, source());
	await page.setViewportSize({ width: 390, height: 844 });
	await page.waitForTimeout(400);
	const strip = await page.evaluate(() => {
		const aside = document.querySelector('#office-host .anyview-office-shadow-host')!.shadowRoot!.querySelector('aside')!;
		const style = getComputedStyle(aside);
		const box = aside.getBoundingClientRect();
		const canvas = aside.querySelector('canvas')!.getBoundingClientRect();
		return { direction: style.flexDirection, overflow: style.overflowX, width: box.width, height: box.height, picture: canvas.width };
	});
	// The strip lies across the top: wider than high, its pictures in a row, scrolling sideways when they do not fit.
	expect([strip.direction, strip.overflow]).toEqual(['row', 'auto']);
	expect(strip.width).toBeGreaterThan(strip.height);
	// Each picture is smaller than on a desktop, where it is 128 pixels wide, and keeps its shape.
	expect(strip.picture).toBeGreaterThanOrEqual(72);
	expect(strip.picture).toBeLessThan(128);
	await expect(thumbnails(page)).toHaveCount(3);
	const toggle = page.locator('.anyview-pptx-toggle');
	await expect(toggle).toBeVisible();
	await expect(page.locator('.anyview-pptx-more')).toBeHidden();
	await toggle.click();
	await expect(page.locator('.anyview-pptx-more')).toBeVisible();
	await expect(tool(page, '从第一页开始放映')).toBeVisible();
	await toggle.click();
	await expect(page.locator('.anyview-pptx-more')).toBeHidden();
	// What is done to the slide the user is on stays in reach.
	for (const title of ['复制当前幻灯片', '隐藏当前幻灯片', '删除当前幻灯片', '从当前幻灯片开始放映']) await expect(tool(page, title)).toBeVisible();
});

test('P01.1 Chinese under a Latin face is laid out with glyphs of its own: a word is not drawn on top of itself', async ({ page }) => {
	await page.goto('');
	await open(page, source());
	// How the slide of 乙 is laid out: each run's text, the id of its font, and of each glyph its id and its advance.
	const laidOut = (): Promise<unknown[][]> =>
		page.evaluate(async () => {
			const list = (await window.__anyviewHarness.officeHandle('layoutSlide', [1])) as { primitives: Array<{ lines?: Array<{ runs: Array<{ text: string; fontId: number; glyphs: Array<{ glyphId: number; advance: number }> }> }> }> };
			return list.primitives.flatMap((one) => (one.lines ?? []).flatMap((line) => line.runs.map((run) => [run.text, run.fontId, run.glyphs.map((glyph) => glyph.glyphId), run.glyphs.map((glyph) => Math.round(glyph.advance))])));
		});
	// The face is registered a moment after the deck is on screen: until then the text is laid out as the editor does it of its own.
	await expect.poll(() => laidOut().then((runs) => runs[1]?.[3])).toEqual([24, 24]);
	const runs = await laidOut();
	// 「正文」 is 18pt here, 24 display pixels: each glyph has an id of its own and advances by its size, not half of it.
	expect(runs[1]).toEqual(['正文', expect.any(Number), [expect.any(Number), expect.any(Number)], [24, 24]]);
	expect((runs[1]![2] as number[]).every((one) => one !== 0)).toBe(true);
	expect(runs[0]![3]).toEqual([37]);
});

test('P01.3 a deck only viewed has no control that changes it, and its thumbnails take no drag', async ({ page }) => {
	await page.goto('');
	await open(page, source(), true);
	for (const title of ['复制当前幻灯片', '隐藏当前幻灯片', '删除当前幻灯片', '撤销上一步', '修改当前幻灯片的演讲者备注']) await expect(tool(page, title)).toHaveCount(0);
	await expect(thumbnails(page).first()).not.toHaveAttribute('draggable', 'true');
	const slides = await read(page);
	const refused = await page.evaluate(async (id) => {
		try {
			await window.__anyviewHarness.officeDeck('setHidden', [id, true]);
			return 'done';
		} catch (error) {
			return (error as Error).message;
		}
	}, slides[0]!.id);
	expect(refused).toContain('只读显示不能隐藏幻灯片');
	expect((await read(page)).map((one) => one.hidden)).toEqual([false, false, false]);
});

/** The objects of the slide in view as the deck holds them. */
const objects = (page: Page): Promise<Placed[]> => page.evaluate(() => window.__anyviewHarness.officeDeck('shapes', [])) as Promise<Placed[]>;
/** The objects of a slide as the file holds them. */
const held = async (bytes: Uint8Array, part: string = SLIDES[0]): Promise<Placed[]> =>
	shapesIn(await DocxPackage.open(bytes), part).map((one) => ({ sourceId: one.id, kind: one.kind, x: one.x, y: one.y, width: one.width, height: one.height, rotationDeg: one.rotationDeg, text: one.text, name: one.name }));
/** The slide's canvas on the screen: where its corner is and how much of an EMU a pixel is. */
async function frame(page: Page): Promise<{ left: number; top: number; across: number; down: number }> {
	const box = await page.evaluate(() => {
		const one = document.querySelector('#office-host .anyview-office-shadow-host')!.shadowRoot!.querySelector<HTMLElement>('[data-testid="pptx-slide-canvas"]')!.getBoundingClientRect();
		return { left: one.left, top: one.top, width: one.width, height: one.height };
	});
	return { left: box.left, top: box.top, across: box.width / SLIDE_WIDTH, down: box.height / SLIDE_HEIGHT };
}
/** A place on the slide, in EMU, as a point on the screen. */
const spot = (at: Awaited<ReturnType<typeof frame>>, x: number, y: number): { x: number; y: number } => ({ x: at.left + x * at.across, y: at.top + y * at.down });
/** The middle of an object. */
const middle = (one: Placed): { x: number; y: number } => ({ x: one.x + one.width / 2, y: one.y + one.height / 2 });
/** The picture of 甲, the third object of the first slide. */
const picture = (ones: Placed[]): Placed => ones.find((one) => one.kind === 'picture')!;
/** A tap on the slide, in EMU. */
async function tap(page: Page, x: number, y: number, hold: 'shift' | null = null): Promise<void> {
	const at = spot(await frame(page), x, y);
	if (hold) await page.keyboard.down('Shift');
	await page.mouse.click(at.x, at.y);
	if (hold) await page.keyboard.up('Shift');
	await page.waitForTimeout(250);
}
/** A drag on the slide from one place to another, in EMU, in a few steps; what the layer over the canvas shows just before the end is given back. */
async function drag(page: Page, from: { x: number; y: number }, to: { x: number; y: number }, midway?: (shown: string[]) => Promise<void>): Promise<void> {
	const at = await frame(page);
	const start = spot(at, from.x, from.y);
	const end = spot(at, to.x, to.y);
	await page.mouse.move(start.x, start.y);
	await page.mouse.down();
	await page.mouse.move(start.x + (end.x - start.x) * 0.5, start.y + (end.y - start.y) * 0.5, { steps: 5 });
	await page.mouse.move(start.x + (end.x - start.x) * 0.975, start.y + (end.y - start.y) * 0.975, { steps: 4 });
	if (midway) {
		await midway(await page.evaluate(() => Array.from(document.querySelector('#office-host .anyview-office-shadow-host')!.shadowRoot!.querySelectorAll<HTMLElement>('.anyview-pptx-layer > div')).map((one) => one.style.cssText)));
	}
	await page.mouse.move(end.x, end.y, { steps: 3 });
	await page.mouse.up();
	await page.waitForTimeout(350);
}
/** Waits for the editor to have said which slide it shows, and for the deck to have its objects at hand. */
async function settle(page: Page): Promise<void> {
	await expect.poll(() => page.evaluate(async () => (await window.__anyviewHarness.officeDeck('view.snapshot.layout', [])) !== null)).toBe(true);
	await objects(page);
}
/** How far an object's middle is from a place, as a share of the slide: across and down. */
const offBy = (one: Placed, at: { x: number; y: number }): [number, number] => [Math.abs(middle(one).x - at.x) / SLIDE_WIDTH, Math.abs(middle(one).y - at.y) / SLIDE_HEIGHT];
/** What is chosen, as the deck holds it. */
const chosen = (page: Page): Promise<string[]> => page.evaluate(async () => ((await window.__anyviewHarness.officeDeck('selection', [])) as { shapes: string[] }).shapes);
/** What the first story of the deck says, read from the editor. */
const story = (page: Page, at: number): Promise<string> => page.evaluate(async (index) => ((await window.__anyviewHarness.officeCall('readContent', [])) as { stories: Array<{ text: string }> }).stories[index]?.text ?? '', at);
/** Answers a dialog of the deck's tools by what to write in its fields and the word on its button. */
async function answer(page: Page, fields: Record<string, string>, button: string): Promise<void> {
	const dialog = page.locator('.anyview-dialog');
	await expect(dialog).toBeVisible();
	for (const [name, value] of Object.entries(fields)) await dialog.locator(`[name="${name}"]`).fill(value);
	await dialog.locator('button', { hasText: button }).click();
	await expect(dialog).toHaveCount(0);
}

/** The zoom the deck is drawn at, as the editor holds it: a number, 1 for 100%, or `fit`. */
const theZoom = (page: Page): Promise<number | string> => page.evaluate(async () => ((await window.__anyviewHarness.officeDeck('zoom', [])) as number | string | null) ?? 'none');
/** Sets the zoom and waits for the editor to hold it. */
async function zoomTo(page: Page, scale: number | 'fit'): Promise<void> {
	await page.evaluate((by) => window.__anyviewHarness.officeDeck('setZoom', [by]), scale);
	await expect.poll(() => theZoom(page)).toBe(scale);
}

test('P02.1 a picture dragged to the middle of the slide lands there at every zoom — half, whole, fit, and a phone on its side — and no further off than half a percent once reopened', async ({ page }) => {
	await page.goto('');
	await page.setViewportSize({ width: 1500, height: 1100 });
	await open(page, source());
	await settle(page);
	const middleOf = { x: SLIDE_WIDTH / 2, y: SLIDE_HEIGHT / 2 };
	for (const [name, scale] of [['half', 0.5], ['whole', 1], ['fit', 'fit']] as const) {
		await zoomTo(page, scale);
		// At a number the slide is drawn at just that share of its display size: 640 pixels across at half, 1280 at whole.
		const drawn = await frame(page);
		if (scale !== 'fit') expect(Math.abs(drawn.across * SLIDE_WIDTH - 1280 * scale)).toBeLessThan(2);
		await tap(page, 9_500_000, 6_000_000);
		const ones = await objects(page);
		await tap(page, ...Object.values(middle(picture(ones))) as [number, number]);
		// Dragged to the middle: a line shows what it snaps to just before the end, and it is let go there.
		let shown: string[] = [];
		await drag(page, middle(picture(ones)), middleOf, async (what) => { shown = what; });
		expect(shown.some((one) => one.includes('border-left: 1px solid')) && shown.some((one) => one.includes('border-top: 1px solid'))).toBe(true);
		expect(offBy(picture(await objects(page)), middleOf)).toEqual([0, 0]);
		// Dragged to a place nothing lines up with: it lands where it was let go.
		await drag(page, middle(picture(await objects(page))), { x: 7_345_670, y: 5_123_450 });
		const [across, down] = offBy(picture(await objects(page)), { x: 7_345_670, y: 5_123_450 });
		expect([across < WITHIN / 10, down < WITHIN / 10, name]).toEqual([true, true, name]);
	}
	// A phone on its side: the slide fits the width that is left, and the drag is a touch's. The canvas is brought into view first, as the user
	// scrolls the editor to it.
	await page.setViewportSize({ width: 844, height: 390 });
	await zoomTo(page, 'fit');
	await page.waitForTimeout(600);
	await page.locator('[data-testid="pptx-slide-canvas"]').scrollIntoViewIfNeeded();
	await page.waitForTimeout(300);
	const phone = await frame(page);
	expect([phone.across < 0.0001, phone.left >= 0, phone.top >= 0, phone.top + SLIDE_HEIGHT * phone.down <= 390]).toEqual([true, true, true, true]);
	await tap(page, 9_500_000, 6_000_000);
	await tap(page, ...Object.values(middle(picture(await objects(page)))) as [number, number]);
	let onThePhone: string[] = [];
	await drag(page, middle(picture(await objects(page))), middleOf, async (what) => { onThePhone = what; });
	// The drag shows the object where it is being taken, on a phone as on a desktop.
	expect(onThePhone.some((one) => one.includes('background: rgba(47, 111, 228, 0.16)'))).toBe(true);
	expect(offBy(picture(await objects(page)), middleOf)).toEqual([0, 0]);
	// The saved file, opened again: the picture is where it was let go, within half a percent of the slide.
	const saved = new Uint8Array(await page.evaluate(() => window.__anyviewHarness.officeExport()));
	await page.evaluate(() => window.__anyviewHarness.officeDispose());
	await open(page, saved);
	const again = picture(await objects(page));
	const [across, down] = offBy(again, middleOf);
	expect([across <= WITHIN, down <= WITHIN]).toEqual([true, true]);
	expect(offBy(picture(await held(saved)), middleOf).every((one) => one <= WITHIN)).toBe(true);
});

test('P02.2 two objects grouped, turned and taken apart stay where the turn left them; what they hold in the file says the same', async ({ page }) => {
	await page.goto('');
	await open(page, source());
	await settle(page);
	let ones = await objects(page);
	const [title, , image] = ones;
	// Chosen together: a tap, then a tap with Shift held.
	await tap(page, ...Object.values(middle(title!)) as [number, number]);
	await tap(page, ...Object.values(middle(image!)) as [number, number], 'shift');
	expect((await chosen(page)).length).toBe(2);
	// Dragged together: both move by the same distance — the drag may snap to a line, and then it snaps as a whole — and one step of undo takes both back.
	await drag(page, middle(image!), { x: middle(image!).x + 600_000, y: middle(image!).y + 200_000 });
	ones = await objects(page);
	expect([ones[0]!.x - title!.x, ones[0]!.y - title!.y]).toEqual([ones[2]!.x - image!.x, ones[2]!.y - image!.y]);
	expect(ones[0]!.x - title!.x).toBeGreaterThan(0);
	await page.keyboard.press('Meta+z');
	await page.waitForTimeout(300);
	ones = await objects(page);
	expect([ones[0]!.x, ones[2]!.x]).toEqual([title!.x, image!.x]);
	expect((await chosen(page)).length).toBe(2);
	// Grouped: one object stands where the two stood, and it is chosen.
	await tool(page, '把两个以上的所选对象合成一组').click();
	await expect(status(page)).toHaveText('把所选对象组合起来了');
	ones = await objects(page);
	expect(ones.map((one) => one.kind)).toEqual(['group', 'shape']);
	const group = ones[0]!;
	expect([group.x, group.y, group.width, group.height]).toEqual([Math.min(title!.x, image!.x), Math.min(title!.y, image!.y), Math.max(title!.x + title!.width, image!.x + image!.width) - Math.min(title!.x, image!.x), Math.max(title!.y + title!.height, image!.y + image!.height) - Math.min(title!.y, image!.y)]);
	// Turned a quarter clockwise: it turns about its own middle.
	await tool(page, '把所选对象向右转四分之一圈').click();
	await expect(status(page)).toHaveText('把对象向右转了 90°');
	expect((await objects(page))[0]!.rotationDeg).toBe(90);
	// Taken apart: each object stands where the turn left it — its middle turned a quarter about the group's middle, and turned a quarter itself.
	await tool(page, '把所选的组拆开').click();
	await expect(status(page)).toHaveText('取消了组合');
	ones = await objects(page);
	expect(ones.map((one) => one.name).sort()).toEqual(['Image 0', 'Shape 1', 'Text 0']);
	const centre = middle(group);
	// Where a quarter turn about the group's middle takes the middle of an object that stood at `before`.
	const turned = (before: Placed): { x: number; y: number } => {
		const dx = middle(before).x - centre.x;
		const dy = middle(before).y - centre.y;
		return { x: centre.x - dy, y: centre.y + dx };
	};
	// The picture and the title, each where the turn left it: its middle turned a quarter about the group's middle, and turned a quarter itself.
	const places: Record<string, { x: number; y: number }> = { [title!.name]: turned(title!), [image!.name]: turned(image!) };
	for (const one of ones.filter((it) => it.name !== 'Shape 1')) {
		const where = places[one.name]!;
		expect([Math.abs(middle(one).x - where.x), Math.abs(middle(one).y - where.y), one.rotationDeg]).toEqual([0, 0, 90]);
	}
	// Undoing crosses the reopening: the group is back, turned as it was.
	await tool(page, '撤销上一步').click();
	await expect.poll(async () => (await objects(page)).map((one) => one.kind)).toEqual(['group', 'shape']);
	ones = await objects(page);
	expect(ones[0]!.rotationDeg).toBe(90);
	// The file says what the editor does.
	const saved = await held(new Uint8Array(await page.evaluate(() => window.__anyviewHarness.officeExport())));
	expect([saved.length, saved[0]!.kind, saved[0]!.rotationDeg]).toEqual([2, 'group', 90]);
});

test('P02.3 what is keyed on the canvas goes in whole — no space put in by the tools, nothing doubled — and Chinese goes in by the dialog; the keys are the editor\'s own while text is edited', async ({ page }) => {
	await page.goto('');
	await open(page, source());
	await settle(page);
	const ones = await objects(page);
	const title = ones[0]!;
	// A double click on the title starts editing it, and the caret is where the pointer was, at the end of 「甲」.
	const at = spot(await frame(page), ...Object.values(middle(title)) as [number, number]);
	await page.mouse.dblclick(at.x + 12, at.y);
	await page.waitForTimeout(300);
	await page.keyboard.press('End');
	// A space, letters and a figure: each goes in once — the space neither doubled nor dropped.
	await page.keyboard.type(' Bb 12');
	await page.waitForTimeout(300);
	expect(await story(page, 0)).toBe('甲 Bb 12');
	// Keys that would move or take away objects are the editor's while text is edited: the arrow moves the caret, and nothing moves.
	await page.keyboard.press('ArrowLeft');
	await page.keyboard.press('Backspace');
	await page.waitForTimeout(200);
	expect(await story(page, 0)).toBe('甲 Bb 2');
	expect((await objects(page)).map((one) => one.x)).toEqual(ones.map((one) => one.x));
	// Out of the text by a tap on an empty place: what was keyed stays whole.
	await tap(page, 9_500_000, 6_000_000);
	expect(await story(page, 0)).toBe('甲 Bb 2');
	// Chinese written in the dialog, a line for each paragraph: the size and the colour of what was there stay.
	await tap(page, ...Object.values(middle(title)) as [number, number]);
	await tool(page, '修改所选对象的文字').click();
	await answer(page, { text: '第一季度\n销量：一二三' }, '应用');
	await expect(status(page)).toHaveText('改了「Text 0」的文字');
	expect(await story(page, 0)).toBe('第一季度\n销量：一二三');
	const saved = new Uint8Array(await page.evaluate(() => window.__anyviewHarness.officeExport()));
	expect((await held(saved))[0]!.text).toBe('第一季度\n销量：一二三');
	const pkg = await DocxPackage.open(saved);
	expect(pkg.text(SLIDES[0]).replace(/>\s+</g, '><')).toMatch(/sz="3200"[^>]*><a:solidFill><a:srgbClr val="000000"\/><\/a:solidFill><\/a:rPr><a:t>第一季度<\/a:t>/);
	// What an input method composes on the canvas is for a real device to try: the engine's text takes keys, and nothing set in for it.
	// After all of that, on the deck as it stands, a double click still starts the editing of a text.
	const again = spot(await frame(page), ...Object.values(middle((await objects(page))[0]!)) as [number, number]);
	await page.mouse.dblclick(again.x + 12, again.y);
	await page.waitForTimeout(300);
	await page.keyboard.press('End');
	await page.keyboard.type('x');
	await page.waitForTimeout(300);
	expect(await story(page, 0)).toBe('第一季度\n销量：一二三x');
});

test('P02.4 objects chosen in a frame and lined up, spread, moved a step at a time and copied onto another slide: the file says what the screen shows', async ({ page }) => {
	await page.goto('');
	await open(page, source());
	await settle(page);
	// A frame drawn from an empty place holds all three objects, and they are chosen — the last as the one the editor shows as chosen.
	await drag(page, { x: 100_000, y: 50_000 }, { x: 9_000_000, y: 3_500_000 });
	expect((await chosen(page)).length).toBe(3);
	// Lined up on their left edges: all three stand at the left edge of the leftmost.
	await tool(page, '所选对象互相对齐到左边').click();
	await expect(status(page)).toHaveText('把所选对象对齐了');
	let ones = await objects(page);
	expect(ones.every((one) => one.x === 457_200)).toBe(true);
	// Spread down: the middles of the three are an even distance apart.
	await tool(page, '把三个以上的所选对象从上到下均匀排开').click();
	ones = await objects(page);
	const downs = ones.map((one) => middle(one).y).sort((one, other) => one - other);
	expect(Math.abs(downs[1]! - downs[0]! - (downs[2]! - downs[1]!))).toBeLessThan(2);
	// One alone, lined up with the slide: the picture's middle is the slide's middle.
	await tap(page, ...Object.values(middle(picture(ones))) as [number, number]);
	await tool(page, '所选对象互相对齐到竖直中线').click();
	ones = await objects(page);
	expect(middle(picture(ones)).x).toBe(SLIDE_WIDTH / 2);
	// Moved a step at a time by the arrow keys — with the picture tapped again first, as the keys go to the slide and not to the button just used:
	// two points right, one point up with Shift.
	await tap(page, ...Object.values(middle(picture(ones))) as [number, number]);
	const before = middle(picture(await objects(page)));
	await page.keyboard.press('ArrowRight');
	await page.keyboard.press('Shift+ArrowUp');
	await page.waitForTimeout(300);
	ones = await objects(page);
	expect([middle(picture(ones)).x - before.x, middle(picture(ones)).y - before.y]).toEqual([25_400, -12_700]);
	// Copied and pasted onto 乙: the copy leads to the same picture part there, a step down and to the right.
	await page.keyboard.press('Meta+c');
	await page.locator('.anyview-pptx-slide').selectOption('2');
	await page.waitForTimeout(400);
	await page.keyboard.press('Meta+v');
	await expect(status(page)).toHaveText('粘贴了对象');
	const second = (await objects(page)).map((one) => one.kind);
	expect(second).toContain('picture');
	const saved = new Uint8Array(await page.evaluate(() => window.__anyviewHarness.officeExport()));
	const pkg = await DocxPackage.open(saved);
	const onSecond = await held(saved, SLIDES[1]);
	const copy = onSecond.find((one) => one.kind === 'picture')!;
	const first = picture(await held(saved));
	expect([copy.x - first.x, copy.y - first.y, copy.name]).toEqual([256_000, 256_000, 'Image 0 副本']);
	// One picture part serves both slides; nothing is wrong with the file.
	const pictureParts = [...pkg.parts.keys()].filter((one) => one.startsWith('ppt/media/'));
	expect(pictureParts.length).toBe(1);
	expect(pkg.relationshipsOfType(SLIDES[1], 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image').map((one) => one.target)).toEqual(['../media/image-1-1.png']);
	expect(deckProblems(pkg)).toEqual([]);
});

test('P02.5 taken away, a picture takes its part with it; a shape is made see-through, given bullets and a line spacing, and a picture cropped, as the file keeps each', async ({ page }) => {
	await page.goto('');
	await open(page, source());
	await settle(page);
	// Deleted by the key: the picture's part goes with it, and nothing else does.
	await tap(page, ...Object.values(middle(picture(await objects(page)))) as [number, number]);
	await page.keyboard.press('Backspace');
	await expect(status(page)).toHaveText('删除了「Image 0」');
	expect((await objects(page)).map((one) => one.name)).toEqual(['Text 0', 'Shape 1']);
	let saved = new Uint8Array(await page.evaluate(() => window.__anyviewHarness.officeExport()));
	let pkg = await DocxPackage.open(saved);
	expect([...pkg.parts.keys()].filter((one) => one.startsWith('ppt/media/'))).toEqual([]);
	expect(pkg.has('ppt/notesSlides/notesSlide1.xml')).toBe(true);
	// One undo across the reopening brings it back.
	await page.keyboard.press('Meta+z');
	await expect.poll(async () => (await objects(page)).map((one) => one.name)).toEqual(['Text 0', 'Shape 1', 'Image 0']);
	// The shape: see-through, and what it says given bullets and a line spacing.
	const ones = await objects(page);
	const title = ones[0]!;
	await tap(page, ...Object.values(middle(ones[1]!)) as [number, number]);
	await tool(page, '对象的其他操作').click();
	await page.locator('.anyview-dialog button', { hasText: /^透明度…$/ }).click();
	await answer(page, { alpha: '40' }, '应用');
	await expect(status(page)).toHaveText('填充透明度设为 40%');
	await tap(page, ...Object.values(middle(title)) as [number, number]);
	await tool(page, '对象的其他操作').click();
	await page.locator('.anyview-dialog button', { hasText: /^项目符号…$/ }).click();
	await page.locator('.anyview-dialog button', { hasText: /^圆点 •$/ }).click();
	await expect(status(page)).toHaveText('设置了项目符号');
	await tap(page, ...Object.values(middle(title)) as [number, number]);
	await tool(page, '对象的其他操作').click();
	await page.locator('.anyview-dialog button', { hasText: /^行距…$/ }).click();
	await answer(page, { lines: '150' }, '应用');
	await expect(status(page)).toHaveText('行距设为 150%');
	// The picture: cropped, a tenth off its left and a fifth off its bottom.
	await tap(page, ...Object.values(middle(picture(await objects(page)))) as [number, number]);
	await tool(page, '对象的其他操作').click();
	await page.locator('.anyview-dialog button', { hasText: /^裁剪…$/ }).click();
	await answer(page, { left: '10', bottom: '20' }, '裁剪');
	await expect(status(page)).toHaveText('裁剪了图片');
	saved = new Uint8Array(await page.evaluate(() => window.__anyviewHarness.officeExport()));
	pkg = await DocxPackage.open(saved);
	const text = pkg.text(SLIDES[0]).replace(/>\s+</g, '><');
	expect(text).toContain('<a:alpha val="60000"/>');
	expect(text).toContain('marL="342900"');
	expect(text).toContain('<a:buChar char="•"/>');
	expect(text).toMatch(/<a:lnSpc><a:spcPct val="150000"\/><\/a:lnSpc>/);
	expect(text).toMatch(/<a:srcRect l="10000" b="20000"\/>/);
	expect(deckProblems(pkg)).toEqual([]);
});

test('P02.6 rows and columns of a table are added and taken away by the engine, then its cells are merged and its style set from the file; a picture is replaced by one picked from the host; a picture keeps its shape when resized by its corner', async ({ page }) => {
	await page.goto('');
	await open(page, await deckChanged(new Uint8Array(fixtureBytes('表格.pptx')), numberedIds));
	await settle(page);
	let ones = await objects(page);
	// A tap on a cell chooses the table.
	let table = ones.find((one) => one.kind === 'table')!;
	await tap(page, ...Object.values(middle(table)) as [number, number]);
	// A row added after the first by the engine, with the table chosen, saying what is given; and the last column taken away.
	await page.evaluate(() => window.__anyviewHarness.officeDeck('insertTableRow', [1, 'after', ['新增', '新增', '新增']]));
	await page.waitForTimeout(400);
	let saved = new Uint8Array(await page.evaluate(() => window.__anyviewHarness.officeRawExport()));
	let pkg = await DocxPackage.open(saved);
	expect((pkg.text(SLIDES[0]).match(/<a:tr[ >]/g) ?? []).length).toBe(4);
	expect(shapesIn(pkg, SLIDES[0]).find((one) => one.kind === 'table')!.text.split('\n').filter((one) => one === '新增').length).toBe(3);
	await page.evaluate(() => window.__anyviewHarness.officeDeck('deleteTableColumn', [3]));
	await page.waitForTimeout(400);
	pkg = await DocxPackage.open(new Uint8Array(await page.evaluate(() => window.__anyviewHarness.officeRawExport())));
	expect((pkg.text(SLIDES[0]).match(/<a:gridCol[ >/]/g) ?? []).length).toBe(2);
	// The cells of its first row merged by a rectangle named in the dialog — the engine edits no table with a cell spanning others, so this
	// is done in the file, after the engine's own edits — and a style given it.
	ones = await objects(page);
	table = ones.find((one) => one.kind === 'table')!;
	await tap(page, ...Object.values(middle(table)) as [number, number]);
	await tool(page, '对象的其他操作').click();
	await page.locator('.anyview-dialog button', { hasText: /^合并单元格…$/ }).click();
	await answer(page, { firstRow: '1', firstColumn: '1', lastRow: '1', lastColumn: '2' }, '合并');
	await expect(status(page)).toHaveText('合并了单元格');
	await tool(page, '对象的其他操作').click();
	await page.locator('.anyview-dialog button', { hasText: /^表格样式…$/ }).click();
	await page.locator('.anyview-dialog button', { hasText: /^带状样式$/ }).click();
	await expect(status(page)).toHaveText('设置了表格样式');
	saved = new Uint8Array(await page.evaluate(() => window.__anyviewHarness.officeExport()));
	pkg = await DocxPackage.open(saved);
	const text = pkg.text(SLIDES[0]).replace(/>\s+</g, '><');
	expect(text).toContain('<a:tc gridSpan="2">');
	expect(text).toContain('<a:tableStyleId>{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}</a:tableStyleId>');
	expect(deckProblems(pkg)).toEqual([]);
	// The picture replaced by one the host gives: its box stays, and the part is its own.
	await page.evaluate(() => window.__anyviewHarness.officePick([137, 80, 78, 71, 13, 10, 26, 10, 1]));
	await tap(page, ...Object.values(middle(picture(await objects(page)))) as [number, number]);
	await tool(page, '对象的其他操作').click();
	await page.locator('.anyview-dialog button', { hasText: /^替换图片…$/ }).click();
	await expect(status(page)).toHaveText('替换了图片');
	saved = new Uint8Array(await page.evaluate(() => window.__anyviewHarness.officeExport()));
	pkg = await DocxPackage.open(saved);
	const after = picture(await held(saved));
	expect([after.x, after.y, after.width, after.height]).toEqual([8_778_240, 1_828_800, 2_194_560, 2_194_560]);
	expect([...pkg.parts.keys()].filter((one) => one.startsWith('ppt/media/')).length).toBe(2);
	// Resized by its south-east handle — the editor's own —: the picture keeps its shape.
	await tap(page, ...Object.values(middle(after)) as [number, number]);
	const at = await frame(page);
	const corner = spot(at, after.x + after.width, after.y + after.height);
	const handles = await page.evaluate(() => Array.from(document.querySelector('#office-host .anyview-office-shadow-host')!.shadowRoot!.querySelectorAll<HTMLElement>('[data-testid^="pptx-resize"]')).map((one) => ({ testid: one.getAttribute('data-testid'), x: one.getBoundingClientRect().left + one.offsetWidth / 2, y: one.getBoundingClientRect().top + one.offsetHeight / 2 })));
	const southEast = handles.find((one) => one.testid === 'pptx-resize-se')!;
	await page.mouse.move(southEast.x, southEast.y);
	await page.mouse.down();
	await page.mouse.move(corner.x + 60, corner.y + 20, { steps: 8 });
	await page.mouse.up();
	await page.waitForTimeout(400);
	const resized = picture(await objects(page));
	expect([Math.abs(resized.width / resized.height - 1) < 0.01, resized.width > after.width]).toEqual([true, true]);
});

test('P02.7 a deck only viewed takes no pointer and no key on its canvas: a tap is the editor\'s own and nothing is chosen to change', async ({ page }) => {
	await page.goto('');
	await open(page, source(), true);
	await settle(page);
	const ones = await objects(page);
	await tap(page, ...Object.values(middle(picture(ones))) as [number, number]);
	// The engine's own selection shows the picture; the deck chooses nothing and refuses to move it.
	const moving = await page.evaluate(async (id) => {
		try {
			await window.__anyviewHarness.officeDeck('moveBy', [1000, 0, [id]]);
			return 'done';
		} catch (error) {
			return (error as Error).message;
		}
	}, (await objects(page)).find((one) => one.kind === 'picture')!.id);
	expect(moving).toContain('只读显示不能移动对象');
	expect((await objects(page)).find((one) => one.kind === 'picture')!.x).toBe(ones[2]!.x);
	for (const title of ['复制所选对象', '删除所选对象', '修改所选对象的文字']) await expect(tool(page, title)).toHaveCount(0);
});

/*
 * Masters, layouts and themes (P03). The sample's titles and bodies are placeholders of a master that has a title and a body placeholder
 * of its own; what a page shows of them is read off the canvas, as the user sees it — by counting the pixels of the colours in question.
 */
type Holder = Placed & { own: { x: number; y: number; width: number; height: number } | null; placeholder: { type: string; index: number | null } | null };
type Paint = { red: number; blue: number; green: number; dark: number; corner: number[] };
const MASTER = 'ppt/slideMasters/slideMaster1.xml';
const LAYOUT = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout';
const IMAGE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
/** Where the master's title and body placeholders stand, in EMU. */
const TITLE_BOX = { x: 838200, y: 365125, width: 10515600, height: 1325563 };
const BODY_BOX = { x: 838200, y: 1825625, width: 10515600, height: 4608013 };
/** A picture of one pixel, blue and half see-through: over white it reads as a light blue. */
const PNG = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=='), (one) => one.charCodeAt(0));
const masters = (): Uint8Array => new Uint8Array(fixtureBytes('母版.pptx'));
const holders = (page: Page): Promise<Holder[]> => page.evaluate(() => window.__anyviewHarness.officeDeck('shapes', [])) as Promise<Holder[]>;
/** The pixels of the slide's canvas: how many are of each colour in question, and what the corner where a shared icon stands shows. Nothing is counted while the canvas is not there, between two openings of the deck. */
const painted = (page: Page): Promise<Paint> => page.evaluate(() => {
	const canvas = document.querySelector('#office-host .anyview-office-shadow-host')!.shadowRoot!.querySelector<HTMLCanvasElement>('[data-testid="pptx-slide-canvas"]');
	if (!canvas) return { red: 0, blue: 0, green: 0, dark: 0, corner: [255, 255, 255] };
	const context = canvas.getContext('2d')!;
	const { width, height } = canvas;
	const data = context.getImageData(0, 0, width, height).data;
	const count = (test: (r: number, g: number, b: number) => boolean): number => {
		let found = 0;
		for (let at = 0; at < data.length; at += 4) if (test(data[at]!, data[at + 1]!, data[at + 2]!)) found += 1;
		return found;
	};
	// The slide is 12192000 by 6858000 EMU; the icon stands at its corner, an inch in.
	return {
		red: count((r, g, b) => r > 200 && g < 80 && b < 80),
		blue: count((r, g, b) => b > 200 && r < 80 && g < 80),
		green: count((r, g, b) => g > 150 && r < 60 && b < 60),
		dark: count((r, g, b) => r < 70 && g < 70 && b < 70),
		corner: Array.from(context.getImageData(Math.round(width * (10820400 / 12192000)), Math.round(height * (5486400 / 6858000)), 1, 1).data.slice(0, 3)),
	};
});
/** Whether the corner shows the shared icon: light blue, not the white of a page without it. */
const showsIcon = (corner: number[]): boolean => corner[2]! > 200 && corner[0]! < 200 && corner[2]! > corner[0]! + 40;
const panel = (page: Page) => page.locator('.anyview-masters-panel');
const asked = (page: Page, what: string) => panel(page).locator('.anyview-masters-row', { has: page.locator('.anyview-masters-ask', { hasText: new RegExp(`^${what}$`) }) });
const said = (page: Page) => panel(page).locator('[role="status"]');
async function openMasters(page: Page): Promise<void> {
	await tool(page, '查看这一页所用的布局').click();
	await expect(panel(page)).toBeVisible();
	await expect(panel(page).locator('.anyview-masters-chain')).toContainText('母版「');
}
async function closeMasters(page: Page): Promise<void> {
	await panel(page).locator('button', { hasText: '关闭' }).click();
	await expect(panel(page)).toHaveCount(0);
}
/** Waits for the deck to have finished what it was doing. */
const idle = (page: Page): Promise<void> => expect.poll(() => page.evaluate(async () => (await window.__anyviewHarness.officeDeck('busy', [])) === true)).toBe(false);
async function show(page: Page, number: number): Promise<void> {
	await page.locator('.anyview-pptx-slide').selectOption(String(number));
	await expect(status(page)).toHaveText(new RegExp(`^第 ${number} / 3 页`));
	await page.waitForTimeout(300);
}

test('P03.1 a picture in the corner of the master 甲 and 乙 share, the title of 乙 made red on its page, and the master title made blue: 甲 turns blue, 乙 stays red, both carry the picture, and 乙 takes the blue again once reset', async ({ page }) => {
	await page.goto('');
	await open(page, masters());
	await settle(page);
	// The chain of the page, and what a change on the master would reach, said before anything is done.
	await openMasters(page);
	await expect(panel(page).locator('.anyview-masters-chain')).toContainText('第 1 页 → 布局「标题和内容」（3 页在用）→ 母版「母版」（主题「Office Theme」，共 3 页）');
	await expect(panel(page).locator('.anyview-masters-chain')).toContainText('「仅标题」0 页');
	await expect(panel(page).locator('input[value="master"]')).toBeChecked();
	// A picture on the master: every page shows it, and it is the master's — not a copy on each page.
	await page.evaluate((bytes) => window.__anyviewHarness.officePick(bytes), [...PNG]);
	await panel(page).locator('button', { hasText: '选择图片，放到每页右下角…' }).click();
	await expect(said(page)).toHaveText('已应用');
	await expect.poll(async () => showsIcon((await painted(page)).corner)).toBe(true);
	expect((await holders(page)).map((one) => one.name)).toEqual(['Title 1', 'Shape 1', 'Image 0']);
	await closeMasters(page);
	// 乙: its title made red, of the page's own.
	await show(page, 2);
	await openMasters(page);
	await panel(page).locator('input[value="page"]').check();
	await expect(panel(page).locator('.anyview-masters-table')).toContainText('000000（继承自主题）');
	const painting = asked(page, '文字颜色');
	await painting.locator('input[type="color"]').fill('#ff0000');
	await painting.locator('select').selectOption({ label: '标题' });
	await painting.locator('button', { hasText: '应用' }).click();
	await expect(said(page)).toHaveText('已应用');
	let paint = await painted(page);
	expect([paint.red > 0, paint.blue]).toEqual([true, 0]);
	await expect(panel(page).locator('.anyview-masters-table tr', { hasText: '标题' })).toContainText('FF0000（本页）');
	// The master's title made blue: 乙 keeps its red.
	await panel(page).locator('input[value="master"]').check();
	const titles = asked(page, '标题样式');
	await titles.locator('input[type="color"]').fill('#0000ff');
	await titles.locator('button', { hasText: '应用' }).click();
	await expect(said(page)).toHaveText('已应用');
	// The deck was reopened to show the master's change; 乙 keeps its red and the picture.
	await expect.poll(async () => {
		const now = await painted(page);
		return [now.red > 0, now.blue, showsIcon(now.corner)];
	}).toEqual([true, 0, true]);
	await closeMasters(page);
	// 甲 turns blue, and carries the picture too.
	await show(page, 1);
	await expect.poll(async () => {
		const now = await painted(page);
		return [now.blue > 0, now.red, showsIcon(now.corner)];
	}).toEqual([true, 0, true]);
	// 乙 reset: it takes the master's blue again.
	await show(page, 2);
	await openMasters(page);
	await panel(page).locator('input[value="page"]').check();
	const row = panel(page).locator('.anyview-masters-table tr', { hasText: '标题' });
	await expect(row).toContainText('FF0000（本页）');
	await row.locator('button', { hasText: '重置' }).click();
	await expect(said(page)).toHaveText('已应用');
	await expect.poll(async () => {
		const now = await painted(page);
		return [now.red, now.blue > 0];
	}).toEqual([0, true]);
	// The master's style is a colour of its own now, no longer the theme's.
	await expect(panel(page).locator('.anyview-masters-table tr', { hasText: '标题' })).toContainText('0000FF（继承自母版）');
	await expect(panel(page).locator('.anyview-masters-table tr', { hasText: '正文' }).locator('button', { hasText: '重置' })).toBeDisabled();
	await closeMasters(page);
	// The saved file, read apart: the master has the picture and the blue title style; neither page sets a colour of its own.
	const saved = new Uint8Array(await page.evaluate(() => window.__anyviewHarness.officeExport()));
	const pkg = await DocxPackage.open(saved);
	const masterText = pkg.text(MASTER).replace(/>\s+</g, '><');
	expect(masterText).toContain('<a:defRPr sz="4400" kern="1200"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill>');
	expect(masterText).toContain('<p:cNvPr id="4" name="');
	expect(pkg.relationshipsOfType(MASTER, IMAGE).map((one) => one.target)).toEqual(['../media/image1.png']);
	for (const part of SLIDES) expect(pkg.text(part)).not.toContain('FF0000');
	expect(deckProblems(pkg)).toEqual([]);
	// One undo takes back the reset alone: 乙 is red again, and the master keeps its blue.
	await tool(page, '撤销上一步').click();
	await expect.poll(async () => (await painted(page)).red).toBeGreaterThan(0);
});

test('P03.2 a slide moved to a layout with no body keeps its body as an object of its own, standing where it stood — and is told so before it is done', async ({ page }) => {
	await page.goto('');
	await open(page, masters());
	await settle(page);
	await show(page, 2);
	let ones = await holders(page);
	expect(ones.map((one) => [one.name, one.placeholder?.type ?? null, one.own, one.x, one.y])).toEqual([['Title 1', 'title', null, TITLE_BOX.x, TITLE_BOX.y], ['Content 2', 'obj', null, BODY_BOX.x, BODY_BOX.y]]);
	await openMasters(page);
	const changing = asked(page, '切换布局');
	await expect(changing.locator('.anyview-masters-preview')).toHaveText('这就是当前布局');
	await changing.locator('select').selectOption('ppt/slideLayouts/slideLayout2.xml');
	await expect(changing.locator('.anyview-masters-preview')).toHaveText('切换后：标题找到对应的占位符；「Content 2」在新布局里没有对应的占位符，将保留为本页的独立对象');
	await changing.locator('button', { hasText: '切换' }).click();
	await expect(said(page)).toHaveText('已应用');
	await expect(panel(page).locator('.anyview-masters-chain')).toContainText('第 2 页 → 布局「仅标题」（1 页在用）');
	await expect(panel(page).locator('.anyview-masters-chain')).toContainText('「标题和内容」2 页');
	await closeMasters(page);
	// The title is a placeholder still; the body is the page's own object, where the layout had it.
	ones = await holders(page);
	expect(ones.map((one) => [one.name, one.placeholder?.type ?? null, one.x, one.y, one.width, one.height, one.text])).toEqual([['Title 1', 'title', TITLE_BOX.x, TITLE_BOX.y, TITLE_BOX.width, TITLE_BOX.height, '乙'], ['Content 2', null, BODY_BOX.x, BODY_BOX.y, BODY_BOX.width, BODY_BOX.height, '正文']]);
	// The canvas still shows the body where it stood.
	expect((await painted(page)).dark).toBeGreaterThan(20);
	const pkg = await DocxPackage.open(new Uint8Array(await page.evaluate(() => window.__anyviewHarness.officeExport())));
	expect(pkg.relationshipsOfType(SLIDES[1], LAYOUT).map((one) => one.target)).toEqual(['../slideLayouts/slideLayout2.xml']);
	const text = pkg.text(SLIDES[1]).replace(/>\s+</g, '><');
	expect([text.includes('<p:ph type="title"/>'), text.includes('<p:ph type="obj"'), text.includes('<a:off x="838200" y="1825625"/><a:ext cx="10515600" cy="4608013"/>'), text.includes('<a:t>正文</a:t>')]).toEqual([true, false, true, true]);
	// The master is as the file held it: a change of layout writes the slide alone.
	expect(pkg.text(MASTER)).toBe((await DocxPackage.open(masters())).text(MASTER));
	expect(deckProblems(pkg)).toEqual([]);
});

test('P03.3 a master copied for one page: a style set on the copy reaches that page alone, and going back takes the copy away', async ({ page }) => {
	await page.goto('');
	await open(page, masters());
	await settle(page);
	await show(page, 2);
	await openMasters(page);
	await asked(page, '独立样式').locator('button', { hasText: '为这一页复制一份母版…' }).click();
	const asking = page.locator('.anyview-dialog:not(.anyview-masters-panel)');
	await expect(asking).toContainText('其它 2 页不受影响');
	await asking.locator('button', { hasText: '复制' }).click();
	await expect(said(page)).toHaveText('已应用');
	await expect(panel(page).locator('label', { hasText: '母版：影响 1 页' })).toBeVisible();
	await expect(panel(page).locator('.anyview-masters-chain')).toContainText('母版「母版 副本」');
	// A green title on the copy: 乙 turns green, 甲 stays as it was.
	await panel(page).locator('input[value="master"]').check();
	const titles = asked(page, '标题样式');
	await titles.locator('input[type="color"]').fill('#00aa00');
	await titles.locator('button', { hasText: '应用' }).click();
	await expect(said(page)).toHaveText('已应用');
	await closeMasters(page);
	await expect.poll(async () => (await painted(page)).green).toBeGreaterThan(0);
	await show(page, 1);
	let paint = await painted(page);
	expect([paint.green, paint.dark > 0]).toEqual([0, true]);
	const pkg = await DocxPackage.open(new Uint8Array(await page.evaluate(() => window.__anyviewHarness.officeExport())));
	const copies = [...pkg.parts.keys()].filter((one) => /^ppt\/slideMasters\/slideMaster\d+\.xml$/.test(one)).sort();
	expect(copies).toEqual(['ppt/slideMasters/slideMaster1.xml', 'ppt/slideMasters/slideMaster2.xml']);
	expect(pkg.text(copies[1]!).replace(/>\s+</g, '><')).toContain('<a:srgbClr val="00AA00"/>');
	expect(pkg.text(copies[0]!).replace(/>\s+</g, '><')).toContain('<a:schemeClr val="tx1"/>');
	expect(pkg.relationshipsOfType(SLIDES[0], LAYOUT).map((one) => one.target)).toEqual(['../slideLayouts/slideLayout1.xml']);
	expect(deckProblems(pkg)).toEqual([]);
	// Back twice: past the green, and past the copy. Each undo is let to finish before the next, and while the deck is being reopened it
	// says it is busy, which is not an answer yet.
	await tool(page, '撤销上一步').click();
	await expect.poll(async () => (await painted(page)).green).toBe(0);
	await idle(page);
	await tool(page, '撤销上一步').click();
	await expect.poll(() => page.evaluate(async () => {
		try {
			return ((await window.__anyviewHarness.officeDeck('masters', [])) as unknown[]).length;
		} catch {
			return -1;
		}
	})).toBe(1);
});

test('P03.4 where a placeholder stands: the layout\'s place reaches the pages that use it, the master\'s place is hidden behind the layout\'s, and a page that moves its title says so', async ({ page }) => {
	await page.goto('');
	await open(page, masters());
	await settle(page);
	expect(await holders(page).then((ones) => [ones[0]!.x, ones[0]!.own, ones[0]!.placeholder])).toEqual([TITLE_BOX.x, null, { type: 'title', index: null }]);
	// A real tap on the title chooses it — in the engine too, whose text tools come on.
	await tap(page, TITLE_BOX.x + 300000, TITLE_BOX.y + 662000);
	expect(await page.evaluate(() => window.__anyviewHarness.officeCommandState('textColor', { color: '#ff0000' }))).toMatchObject({ enabled: true });
	// The layout moves its title: every page that uses it shows the title there.
	await openMasters(page);
	await panel(page).locator('input[value="layout"]').check();
	await expect(panel(page).locator('label', { hasText: '布局：影响 3 页' })).toBeVisible();
	let placing = asked(page, '标题位置');
	expect(await placing.locator('input[type="number"]').evaluateAll((ones) => ones.map((one) => (one as HTMLInputElement).value))).toEqual(['2.33', '1.01', '29.21', '3.68']);
	await placing.locator('input[type="number"]').nth(0).fill('2');
	await placing.locator('button', { hasText: '应用' }).click();
	await expect(said(page)).toHaveText('已应用');
	await closeMasters(page);
	expect((await holders(page))[0]!.x).toBe(720000);
	// The master moves its title: the layout's place stands in front of it, so the page does not move.
	await openMasters(page);
	await panel(page).locator('input[value="master"]').check();
	await expect(panel(page).locator('label', { hasText: '母版：影响 3 页' })).toBeVisible();
	placing = asked(page, '标题位置');
	expect(await placing.locator('input[type="number"]').evaluateAll((ones) => ones.map((one) => (one as HTMLInputElement).value))).toEqual(['2.33', '1.01', '29.21', '3.68']);
	await placing.locator('input[type="number"]').nth(0).fill('4');
	await placing.locator('button', { hasText: '应用' }).click();
	await expect(said(page)).toHaveText('已应用');
	await closeMasters(page);
	expect((await holders(page))[0]!.x).toBe(720000);
	// The page moves its own title on the canvas; the workspace says the place is the page's now, and offers to reset it.
	const before = (await holders(page))[0]!;
	await drag(page, middle(before), { x: before.x + before.width / 2 + 400000, y: before.y + before.height / 2 });
	const moved = (await holders(page))[0]!;
	expect([moved.own !== null, Math.abs(moved.x - before.x - 400000) < 60000]).toEqual([true, true]);
	await openMasters(page);
	await panel(page).locator('input[value="page"]').check();
	const row = panel(page).locator('.anyview-masters-table tr', { hasText: '标题' });
	await expect(row).toContainText('（本页）');
	await row.locator('button', { hasText: '重置' }).click();
	await expect(said(page)).toHaveText('已应用');
	await closeMasters(page);
	expect(await holders(page).then((ones) => [ones[0]!.x, ones[0]!.own])).toEqual([720000, null]);
});

test('P03.5 a deck only viewed has no way into its masters, and none of their changes can be made', async ({ page }) => {
	await page.goto('');
	await open(page, masters(), true);
	await settle(page);
	await expect(tool(page, '查看这一页所用的布局')).toHaveCount(0);
	const refused = await page.evaluate(async () => {
		try {
			await window.__anyviewHarness.officeDeck('setMasterText', ['title', { colour: '0000FF' }]);
			return 'done';
		} catch (error) {
			return (error as Error).message;
		}
	});
	expect(refused).toContain('只读显示不能');
});

test('P03.6 on a phone the scope of a change is chosen first, and only then is what may be changed shown; a change made on the page alone reaches that page alone', async ({ page }) => {
	await page.goto('');
	await open(page, masters());
	await page.setViewportSize({ width: 390, height: 844 });
	await page.waitForTimeout(400);
	// On a phone the row of the masters stands behind the one button.
	const more = page.locator('.anyview-pptx-toggle');
	const openPanel = async (): Promise<void> => {
		if ((await more.getAttribute('aria-expanded')) !== 'true') await more.click();
		await openMasters(page);
	};
	await openPanel();
	// The scope is the first thing, and it fits the phone; what the master offers is shown for the master alone.
	const scope = panel(page).locator('.anyview-masters-scope');
	const box = await scope.boundingBox();
	expect(box !== null && box.x >= 0 && box.x + box.width <= 391).toBe(true);
	await expect(asked(page, '标题样式')).toHaveCount(1);
	await expect(asked(page, '文字颜色')).toHaveCount(0);
	await closeMasters(page);
	// 乙, on the second page: the page's own title made red.
	await show(page, 2);
	await openPanel();
	await panel(page).locator('input[value="page"]').check();
	await expect(asked(page, '标题样式')).toHaveCount(0);
	await expect(asked(page, '文字颜色')).toHaveCount(1);
	const painting = asked(page, '文字颜色');
	await painting.scrollIntoViewIfNeeded();
	await painting.locator('input[type="color"]').fill('#ff0000');
	await painting.locator('button', { hasText: '应用' }).click();
	await expect(said(page)).toHaveText('已应用');
	await expect.poll(async () => (await painted(page)).red).toBeGreaterThan(0);
	await closeMasters(page);
	// 甲 is as it was.
	await show(page, 1);
	const paint = await painted(page);
	expect([paint.red, paint.dark > 0]).toEqual([0, true]);
});

/*
 * Animations and transitions (P04). What the file holds of them is read apart from the editor, from the saved file; what plays is read off the
 * canvas over the editor's, as the user sees it — by counting the pixels of the colours in question and where they are.
 */
const animated = (): Uint8Array => new Uint8Array(fixtureBytes('动画.pptx'));
/** The deck as the host would save it. */
const exported = (page: Page): Promise<Uint8Array> => page.evaluate(() => window.__anyviewHarness.officeExport()).then((bytes) => new Uint8Array(bytes));
type Shown = { present: boolean; ink: number; lightBlue: number; rect: number; blueAt: number };
/** What the canvas playing the slide shows: how many pixels are the text's grey-to-black, the picture's light blue and the rectangle's blue — and, as a share of the slide across, where the picture's colour is centred. */
const played = (page: Page): Promise<Shown> =>
	page.evaluate(() => {
		const canvas = document.querySelector('#office-host .anyview-office-shadow-host')!.shadowRoot!.querySelector<HTMLCanvasElement>('[data-testid="anyview-pptx-play"]');
		if (!canvas) return { present: false, ink: 0, lightBlue: 0, rect: 0, blueAt: -1 };
		const context = canvas.getContext('2d')!;
		const { width, height } = canvas;
		const data = context.getImageData(0, 0, width, height).data;
		let ink = 0;
		let lightBlue = 0;
		let rect = 0;
		let across = 0;
		for (let at = 0; at < data.length; at += 4) {
			const r = data[at]!;
			const g = data[at + 1]!;
			const b = data[at + 2]!;
			if (Math.abs(r - g) < 12 && Math.abs(g - b) < 12 && r < 240) ink += 1;
			// The picture is a blue half see-through, the same red and green: a pale edge of the rectangle, which has more green than red, is not it.
			else if (Math.abs(r - g) < 6 && r > 100 && r < 160 && b > 200) {
				lightBlue += 1;
				across += (at / 4) % width;
			} else if (Math.abs(r - 68) < 8 && Math.abs(g - 114) < 8 && Math.abs(b - 196) < 8) rect += 1;
		}
		return { present: true, ink, lightBlue, rect, blueAt: lightBlue > 0 ? Number((across / lightBlue / width).toFixed(3)) : -1 };
	});
const motion = (page: Page) => page.locator('.anyview-motion-panel');
const motionSaid = (page: Page) => motion(page).locator('[role="status"]');
const effects = (page: Page) => motion(page).locator('[data-testid="anyview-motion-effect"]');
/** The animations of a slide as the saved file holds them, read apart from the editor. */
const timed = async (bytes: Uint8Array, part: string) => effectsIn(await DocxPackage.open(bytes), part).map((one) => [one.target, one.name, one.trigger, one.delay, one.duration, one.click] as [number, string, string, number, number, number]);
/** A click on the slide while it plays: the canvas over the editor's takes it. */
async function clickTheSlide(page: Page): Promise<void> {
	const at = spot(await frame(page), 0.6 * SLIDE_WIDTH, 0.55 * SLIDE_HEIGHT);
	await page.mouse.click(at.x, at.y);
}
async function openMotion(page: Page): Promise<void> {
	await tool(page, '查看和修改这一页的动画').click();
	await expect(motion(page)).toBeVisible();
}
/** Waits for the preview to be prepared: the canvas over the editor's is there, and what the slide shows on entering it is drawn. */
async function previewing(page: Page): Promise<void> {
	await motion(page).locator('[data-testid="anyview-motion-preview"]').click();
	await expect(motion(page)).toHaveClass(/anyview-motion-playing/);
	await expect.poll(async () => (await played(page)).present, { timeout: 15_000 }).toBe(true);
	await expect(motionSaid(page)).toContainText('单击幻灯片继续');
}

test('P04.1 the animations of a slide play over the canvas from its time tree: the text fades in on a click, the picture flies in 200 ms after it, and nothing of the file moves', async ({ page }) => {
	await page.goto('');
	await open(page, animated());
	await settle(page);
	const atRest = await objects(page);
	await openMotion(page);
	// The list says what the file holds, in its order.
	await expect(effects(page)).toHaveCount(2);
	await expect(effects(page).nth(0)).toContainText('淡入 · 第 1 次单击');
	await expect(effects(page).nth(1)).toContainText('飞入 · 第 1 次单击');
	// Before anything plays, the editor's canvas shows the slide as it stands: the text is there.
	expect((await painted(page)).dark).toBeGreaterThan(0);
	await previewing(page);
	// On entering the slide, what the effects bring in is not there yet; what no effect moves is.
	const entered = await played(page);
	expect([entered.ink, entered.lightBlue, entered.rect > 0]).toEqual([0, 0, true]);
	// The card stepped aside: what it offered is out of the way while the slide is played.
	await expect(effects(page).first()).toBeHidden();
	// A click on the slide starts the first click: the text fades in over 500 ms.
	await clickTheSlide(page);
	await expect(motionSaid(page)).toContainText('第 1 / 1 次');
	await expect.poll(async () => (await played(page)).ink, { timeout: 3_000 }).toBeGreaterThan(0);
	// The picture starts only when the text is all there and 200 ms more have passed, from half the slide away to the left.
	let firstSeen = -1;
	await expect
		.poll(async () => {
			const one = await played(page);
			if (one.lightBlue === 0) return false;
			firstSeen = one.blueAt;
			return true;
		})
		.toBe(true);
	expect(firstSeen).toBeLessThan(0.25);
	await expect.poll(async () => (await played(page)).blueAt).toBeGreaterThan(0.33);
	// It rests where the file has it, a little past the third of the slide.
	const rested = await played(page);
	expect(Math.abs(rested.blueAt - (middle(picture(atRest)).x / SLIDE_WIDTH))).toBeLessThan(0.01);
	expect(rested.ink).toBeGreaterThan(0);
	// Every click was made and everything has come to rest: another click says so, and changes nothing.
	await clickTheSlide(page);
	await expect(motionSaid(page)).toHaveText('这一页的动画已经播完');
	expect((await played(page)).lightBlue).toBe(rested.lightBlue);
	// Esc ends the preview: the editor's canvas is the slide again, and the card is back.
	await page.keyboard.press('Escape');
	await expect.poll(async () => (await played(page)).present).toBe(false);
	await expect(motion(page)).not.toHaveClass(/anyview-motion-playing/);
	await expect(effects(page)).toHaveCount(2);
	await motion(page).locator('button', { hasText: '关闭' }).click();
	await expect(motion(page)).toHaveCount(0);
	// Playing moved nothing: the file is as it was.
	const after = await objects(page);
	expect(after.map((one) => [one.sourceId, one.x, one.y])).toEqual(atRest.map((one) => [one.sourceId, one.x, one.y]));
	expect(await timed(await exported(page), SLIDES[0])).toEqual([
		[2, 'fade', 'click', 0, 500, 1],
		[4, 'fly', 'after', 200, 500, 1],
	]);
});

/** The controls of one effect in the list: how it starts, how long it waits and runs. */
const way = (page: Page, at: number) => motion(page).locator('[data-testid="anyview-motion-effect"]').nth(at);
const adding = (page: Page) => motion(page).locator('.anyview-motion-effect[aria-label="添加动画"]');
/** Changes how an effect starts, waits or runs, and waits for the file to say so. */
async function change(page: Page, at: number, fields: { way?: string; delay?: string; duration?: string }): Promise<void> {
	const row = way(page, at);
	if (fields.way) await row.locator('select[aria-label="开始方式"]').selectOption(fields.way);
	if (fields.delay !== undefined) await row.locator('input[aria-label="延迟（毫秒）"]').fill(fields.delay);
	if (fields.duration !== undefined) await row.locator('input[aria-label="时长（毫秒）"]').fill(fields.duration);
	await row.locator('button', { hasText: '应用' }).click();
	await expect(motionSaid(page)).toHaveText('已应用');
	await idle(page);
	await expect(effects(page)).toHaveCount(2);
}

test('P04.2 what an effect is is changed from the list — how it starts, how long it waits and runs, where it stands — and effects are taken away and added; the file says the same, and one undo takes back one change', async ({ page }) => {
	await page.goto('');
	await open(page, animated());
	await settle(page);
	await openMotion(page);
	const rest = [2, 'fade', 'click', 0, 500, 1] as [number, string, string, number, number, number];
	// The picture waits 400 ms after the text, not 200.
	await change(page, 1, { delay: '400' });
	expect(await timed(await exported(page), SLIDES[0])).toEqual([rest, [4, 'fly', 'after', 400, 500, 1]]);
	// It starts on a click of its own now.
	await change(page, 1, { way: 'click' });
	expect(await timed(await exported(page), SLIDES[0])).toEqual([rest, [4, 'fly', 'click', 400, 500, 2]]);
	// Moved to the front: it opens the slide's animations, and the text — on a click of its own before — starts with it.
	await way(page, 1).locator('button[aria-label="向前移动第 2 条动画"]').click();
	await expect(motionSaid(page)).toHaveText('已应用');
	await idle(page);
	await expect(effects(page).nth(0)).toContainText('飞入 · 第 1 次单击');
	expect(await timed(await exported(page), SLIDES[0])).toEqual([
		[4, 'fly', 'click', 400, 500, 1],
		[2, 'fade', 'with', 0, 500, 1],
	]);
	// And back.
	await way(page, 0).locator('button[aria-label="向后移动第 1 条动画"]').click();
	await expect(motionSaid(page)).toHaveText('已应用');
	await idle(page);
	expect(await timed(await exported(page), SLIDES[0])).toEqual([rest, [4, 'fly', 'click', 400, 500, 2]]);
	// The text takes 800 ms to fade in.
	await change(page, 0, { duration: '800' });
	expect(await timed(await exported(page), SLIDES[0])).toEqual([[2, 'fade', 'click', 0, 800, 1], [4, 'fly', 'click', 400, 500, 2]]);
	// The picture's effect is taken away; the picture stays.
	await way(page, 1).locator('button[aria-label="删除第 2 条动画"]').click();
	await expect(motionSaid(page)).toHaveText('已应用');
	await idle(page);
	await expect(effects(page)).toHaveCount(1);
	expect(await timed(await exported(page), SLIDES[0])).toEqual([[2, 'fade', 'click', 0, 800, 1]]);
	expect((await objects(page)).map((one) => one.sourceId)).toEqual([2, 3, 4]);
	// The rectangle grows on a click of its own.
	const rectangle = String((await objects(page)).find((one) => one.kind === 'shape')!.sourceId);
	await adding(page).locator('select[aria-label="给哪个对象添加动画"]').selectOption(rectangle);
	await adding(page).locator('select[aria-label="动画效果"]').selectOption('grow');
	await adding(page).locator('input[aria-label="时长（毫秒）"]').fill('1000');
	await adding(page).locator('[data-testid="anyview-motion-add"]').click();
	await expect(motionSaid(page)).toHaveText('已应用');
	await idle(page);
	await expect(effects(page)).toHaveCount(2);
	expect(await timed(await exported(page), SLIDES[0])).toEqual([
		[2, 'fade', 'click', 0, 800, 1],
		[Number(rectangle), 'grow', 'click', 0, 1000, 2],
	]);
	// Each change is one step back across the reopening: the last takes back the effect added, the one before the deletion.
	await page.evaluate(() => window.__anyviewHarness.officeDeck('undo', []));
	await idle(page);
	expect(await timed(await exported(page), SLIDES[0])).toEqual([[2, 'fade', 'click', 0, 800, 1]]);
	await page.evaluate(() => window.__anyviewHarness.officeDeck('undo', []));
	await idle(page);
	expect(await timed(await exported(page), SLIDES[0])).toEqual([[2, 'fade', 'click', 0, 800, 1], [4, 'fly', 'click', 400, 500, 2]]);
	// The list follows the file.
	await motion(page).locator('button', { hasText: '关闭' }).click();
	await openMotion(page);
	await expect(effects(page)).toHaveCount(2);
	await expect(effects(page).nth(1)).toContainText('飞入 · 第 2 次单击');
});

test('P04.3 how the slide changes to the next is set — a fade, a push and its way, its speed, by a click or by itself after a time — and is played from the slide before it', async ({ page }) => {
	await page.goto('');
	await open(page, animated());
	await settle(page);
	await show(page, 2);
	await openMotion(page);
	await motion(page).locator('button[role="tab"]', { hasText: '切换' }).click();
	const panelBox = motion(page);
	await expect(panelBox.locator('select[aria-label="切换效果"]')).toHaveValue('fade');
	// A push upwards, slowly, by itself after three seconds and not at a click.
	await panelBox.locator('select[aria-label="切换效果"]').selectOption('push');
	await expect(panelBox.locator('select[aria-label="推进的方向"]')).toBeVisible();
	await panelBox.locator('select[aria-label="推进的方向"]').selectOption('u');
	await panelBox.locator('select[aria-label="切换速度"]').selectOption('slow');
	await panelBox.locator('input[aria-label="单击鼠标时换片"]').uncheck();
	await panelBox.locator('input[aria-label="自动换片"]').check();
	await panelBox.locator('input[aria-label="多少秒后自动换片"]').fill('3');
	await panelBox.locator('button', { hasText: '应用' }).click();
	await expect(motionSaid(page)).toHaveText('已应用');
	await idle(page);
	expect(await transitioned(await exported(page), SLIDES[1])).toEqual({ kind: 'push', direction: 'u', speed: 'slow', advanceAfter: 3000, onClick: false });
	// None at all, by a click, waits for the user.
	await panelBox.locator('select[aria-label="切换效果"]').selectOption('none');
	await panelBox.locator('input[aria-label="自动换片"]').uncheck();
	await panelBox.locator('input[aria-label="单击鼠标时换片"]').check();
	await panelBox.locator('button', { hasText: '应用' }).click();
	await expect(motionSaid(page)).toHaveText('已应用');
	await idle(page);
	expect(await transitioned(await exported(page), SLIDES[1])).toEqual({ kind: 'none', direction: null, speed: 'med', advanceAfter: null, onClick: true });
	// A fade again, and played: the slide before shows first, then this one comes over it. What the canvas shows is written down frame by
	// frame from the moment the canvas is there, for the transition is over in three quarters of a second: how bright the middle of the
	// rectangle of 甲 gets as 乙 comes over it, and that its own text is there at the end.
	await panelBox.locator('select[aria-label="切换效果"]').selectOption('fade');
	await panelBox.locator('button', { hasText: '应用' }).click();
	await expect(motionSaid(page)).toHaveText('已应用');
	await idle(page);
	await page.evaluate(() => {
		const samples: Array<{ at: number; rectRed: number; ink: number }> = [];
		(window as unknown as { __watch: typeof samples }).__watch = samples;
		const began = performance.now();
		const tick = (): void => {
			const canvas = document.querySelector('#office-host .anyview-office-shadow-host')!.shadowRoot!.querySelector<HTMLCanvasElement>('[data-testid="anyview-pptx-play"]');
			if (canvas) {
				const { width, height } = canvas;
				const context = canvas.getContext('2d')!;
				// The rectangle of 甲: from an inch and a fifth across, two inches down, a tenth of the way in.
				const rectRed = context.getImageData(Math.round(width * 0.13), Math.round(height * 0.35), 1, 1).data[0]!;
				const data = context.getImageData(0, 0, width, height).data;
				let ink = 0;
				for (let at = 0; at < data.length; at += 4) {
					const r = data[at]!;
					const g = data[at + 1]!;
					const b = data[at + 2]!;
					// The rectangle is blue with more blue than red; the text is grey to black.
					if (b > r + 40) continue;
					if (Math.abs(r - g) < 12 && Math.abs(g - b) < 12 && r < 240) ink += 1;
				}
				samples.push({ at: Math.round(performance.now() - began), rectRed, ink });
			}
			if (performance.now() - began < 25_000 && !(samples.length > 0 && !canvas)) window.requestAnimationFrame(tick);
		};
		window.requestAnimationFrame(tick);
	});
	await panelBox.locator('[data-testid="anyview-motion-transition-preview"]').click();
	await expect(motion(page)).toHaveClass(/anyview-motion-playing/);
	await expect(motionSaid(page)).toContainText('预览中：这一页没有动画', { timeout: 15_000 });
	await expect
		.poll(async () => ((await page.evaluate(() => (window as unknown as { __watch?: unknown[] }).__watch?.length ?? 0)) > 5 && (await page.evaluate(() => (window as unknown as { __watch?: Array<{ rectRed: number }> }).__watch?.at(-1)?.rectRed ?? 0)) > 250), { timeout: 6_000 })
		.toBe(true);
	const frames = await page.evaluate(() => (window as unknown as { __watch: Array<{ at: number; rectRed: number; ink: number }> }).__watch);
	// 甲 is the slide before: its rectangle, blue, is on the canvas while 乙 comes on — ever paler, over frames — until it is gone and 乙 is there.
	expect(frames[0]!.rectRed).toBeLessThan(90);
	expect(frames[0]!.ink).toBeGreaterThan(0);
	const blended = frames.filter((one) => one.rectRed > 100 && one.rectRed < 240);
	expect(blended.length).toBeGreaterThan(2);
	const last = frames[frames.length - 1]!;
	expect([last.rectRed > 250, last.ink > 0]).toEqual([true, true]);
	const come = await played(page);
	expect([come.ink > 0, come.lightBlue]).toEqual([true, 0]);
	await page.keyboard.press('Escape');
	await expect.poll(async () => (await played(page)).present).toBe(false);
	await motion(page).locator('button', { hasText: '关闭' }).click();
	expect(await transitioned(await exported(page), SLIDES[1])).toEqual({ kind: 'fade', direction: null, speed: 'med', advanceAfter: null, onClick: true });
});

/** How a slide changes to the next, as the saved file holds it. */
const transitioned = async (bytes: Uint8Array, part: string) => transitionIn(await DocxPackage.open(bytes), part);

test('P04.4 taken as a whole: a title fades in on a click over 500 ms, the picture flies in 200 ms after it, the second slide comes on by a fade; the picture is moved and the deck saved twice, and the file keeps the order and the objects of the animations', async ({ page }) => {
	await page.goto('');
	await open(page, source());
	await settle(page);
	const before = await objects(page);
	// The title is chosen; its effect is added from the panel.
	await tap(page, middle(before[0]!).x, middle(before[0]!).y);
	await openMotion(page);
	await expect(effects(page)).toHaveCount(0);
	await expect(adding(page).locator('select[aria-label="给哪个对象添加动画"]')).toHaveValue('2');
	await adding(page).locator('select[aria-label="动画效果"]').selectOption('fade');
	await adding(page).locator('input[aria-label="时长（毫秒）"]').fill('500');
	await adding(page).locator('[data-testid="anyview-motion-add"]').click();
	await expect(motionSaid(page)).toHaveText('已应用');
	await idle(page);
	// The picture, chosen on the canvas, flies in after it.
	await motion(page).locator('button', { hasText: '关闭' }).click();
	await tap(page, middle(picture(before)).x, middle(picture(before)).y);
	await openMotion(page);
	await expect(adding(page).locator('select[aria-label="给哪个对象添加动画"]')).toHaveValue('4');
	await adding(page).locator('select[aria-label="动画效果"]').selectOption('fly');
	await adding(page).locator('select[aria-label="开始方式"]').selectOption('after');
	await adding(page).locator('input[aria-label="延迟（毫秒）"]').fill('200');
	await adding(page).locator('[data-testid="anyview-motion-add"]').click();
	await expect(motionSaid(page)).toHaveText('已应用');
	await idle(page);
	const wanted: Array<[number, string, string, number, number, number]> = [
		[2, 'fade', 'click', 0, 500, 1],
		[4, 'fly', 'after', 200, 500, 1],
	];
	expect(await timed(await exported(page), SLIDES[0])).toEqual(wanted);
	// Played as the sample was.
	await previewing(page);
	expect((await played(page)).lightBlue).toBe(0);
	await clickTheSlide(page);
	await expect.poll(async () => (await played(page)).blueAt).toBeGreaterThan(0.33);
	expect((await played(page)).ink).toBeGreaterThan(0);
	await page.keyboard.press('Escape');
	await motion(page).locator('button', { hasText: '关闭' }).click();
	// The second slide comes on by a fade.
	await show(page, 2);
	await openMotion(page);
	await motion(page).locator('button[role="tab"]', { hasText: '切换' }).click();
	await motion(page).locator('select[aria-label="切换效果"]').selectOption('fade');
	await motion(page).locator('button', { hasText: '应用' }).click();
	await expect(motionSaid(page)).toHaveText('已应用');
	await idle(page);
	await motion(page).locator('button', { hasText: '关闭' }).click();
	expect((await transitioned(await exported(page), SLIDES[1])).kind).toBe('fade');
	// The picture is moved, and the deck saved.
	await show(page, 1);
	await drag(page, middle(picture(before)), { x: 2_000_000, y: 5_000_000 });
	const first = await exported(page);
	const moved = (await held(first)).find((one) => one.sourceId === 4)!;
	expect(offBy(moved, { x: 2_000_000, y: 5_000_000 }).every((one) => one < WITHIN)).toBe(true);
	expect(await timed(first, SLIDES[0])).toEqual(wanted);
	// An unrelated text is changed, and the deck saved again.
	const text = (await objects(page)).find((one) => one.sourceId === 2)!;
	await page.evaluate(([id]) => window.__anyviewHarness.officeDeck('setText', [id, ['甲，改过']]), [text.id] as [string]);
	await idle(page);
	const second = await exported(page);
	expect(await timed(second, SLIDES[0])).toEqual(wanted);
	expect((await held(second)).find((one) => one.sourceId === 4)!).toEqual(moved);
	expect((await transitioned(second, SLIDES[1])).kind).toBe('fade');
	// Read once more apart from the editor: each effect is on the object it was put on, and they stand in their order.
	const pkg = await DocxPackage.open(second);
	const tree = pkg.xml(SLIDES[0])!;
	const PRESENTATION = 'http://schemas.openxmlformats.org/presentationml/2006/main';
	expect(elementsIn(tree, PRESENTATION, 'spTgt').map((one) => one.getAttribute('spid')).filter((one): one is string => one === '2' || one === '4')).toEqual(['2', '2', '4', '4', '4']);
	expect(elementsIn(tree, PRESENTATION, 'cTn').filter((one) => one.hasAttribute('presetID')).map((one) => [one.getAttribute('presetClass'), one.getAttribute('nodeType'), childIn(childIn(one, PRESENTATION, 'stCondLst'), PRESENTATION, 'cond')?.getAttribute('delay')])).toEqual([
		['entr', 'clickEffect', '0'],
		['entr', 'afterEffect', '700'],
	]);
	expect(deckProblems(pkg)).toEqual([]);
});

test('P04.5 an object that an effect moves is not taken away without the effect being listed first; kept, the object and its effect stay', async ({ page }) => {
	await page.goto('');
	await open(page, animated());
	await settle(page);
	const before = await objects(page);
	await tap(page, middle(before[0]!).x, middle(before[0]!).y);
	await tool(page, '删除所选对象').click();
	const asking = page.locator('.anyview-dialog');
	await expect(asking).toContainText('动画会一并删除');
	await expect(asking).toContainText('淡入');
	// Not this time.
	await asking.locator('button', { hasText: '取消' }).click();
	await expect(asking).toHaveCount(0);
	expect((await objects(page)).map((one) => one.sourceId)).toEqual([2, 3, 4]);
	expect(await timed(await exported(page), SLIDES[0])).toHaveLength(2);
	// Taken, with its effect; the picture's effect stays.
	await tool(page, '删除所选对象').click();
	await expect(asking).toContainText('动画会一并删除');
	await asking.locator('button', { hasText: '连同动画一起删除' }).click();
	await expect(asking).toHaveCount(0);
	await idle(page);
	expect((await objects(page)).map((one) => one.sourceId)).toEqual([3, 4]);
	// What is left opens the slide's animations now, keeping the delay it was asked for.
	expect(await timed(await exported(page), SLIDES[0])).toEqual([[4, 'fly', 'click', 200, 500, 1]]);
	// And back, effect and all.
	await page.evaluate(() => window.__anyviewHarness.officeDeck('undo', []));
	await idle(page);
	expect((await objects(page)).map((one) => one.sourceId)).toEqual([2, 3, 4]);
	expect(await timed(await exported(page), SLIDES[0])).toEqual([
		[2, 'fade', 'click', 0, 500, 1],
		[4, 'fly', 'after', 200, 500, 1],
	]);
	// An object no effect moves goes without being asked.
	await tap(page, middle(before[1]!).x, middle(before[1]!).y);
	await tool(page, '删除所选对象').click();
	await expect(asking).toHaveCount(0);
	await idle(page);
	expect((await objects(page)).map((one) => one.sourceId)).toEqual([2, 4]);
});

test('P04.6 an object keeps its animations when it is moved; a copy of it is a new object, with none', async ({ page }) => {
	await page.goto('');
	await open(page, animated());
	await settle(page);
	const before = await objects(page);
	const wanted: Array<[number, string, string, number, number, number]> = [
		[2, 'fade', 'click', 0, 500, 1],
		[4, 'fly', 'after', 200, 500, 1],
	];
	// The picture is moved: its effect is on it still, where the file now has it.
	await tap(page, middle(picture(before)).x, middle(picture(before)).y);
	await drag(page, middle(picture(before)), { x: 2_000_000, y: 5_000_000 });
	const moved = await exported(page);
	expect(await timed(moved, SLIDES[0])).toEqual(wanted);
	const place = (await held(moved)).find((one) => one.sourceId === 4)!;
	expect(offBy(place, { x: 2_000_000, y: 5_000_000 }).every((one) => one < WITHIN)).toBe(true);
	// A copy of it stands beside it; no effect is on the copy, and the picture's is where it was.
	await tap(page, place.x + place.width / 2, place.y + place.height / 2);
	await page.evaluate(() => window.__anyviewHarness.officeDeck('duplicateShapes', []));
	await idle(page);
	expect((await objects(page)).map((one) => one.sourceId)).toEqual([2, 3, 4, 5]);
	expect(await timed(await exported(page), SLIDES[0])).toEqual(wanted);
});

test('P04.7 a deck only viewed has no way into its animations; on a phone the panel is behind the one button, and its preview plays', async ({ page }) => {
	await page.goto('');
	await open(page, animated(), true);
	await settle(page);
	await expect(tool(page, '查看和修改这一页的动画')).toHaveCount(0);
	await page.evaluate(() => window.__anyviewHarness.officeDispose());
	await open(page, animated());
	await settle(page);
	await page.setViewportSize({ width: 390, height: 844 });
	await page.waitForTimeout(400);
	const more = page.locator('.anyview-pptx-toggle');
	if ((await more.getAttribute('aria-expanded')) !== 'true') await more.click();
	await openMotion(page);
	await expect(effects(page)).toHaveCount(2);
	const box = await motion(page).locator('.anyview-motion-tabs').boundingBox();
	expect(box !== null && box.x >= 0 && box.x + box.width <= 391).toBe(true);
	await previewing(page);
	expect((await played(page)).rect).toBeGreaterThan(0);
	await page.keyboard.press('Escape');
	await expect.poll(async () => (await played(page)).present).toBe(false);
});

/*
 * A show (P05): the deck shown from the first slide or the one the user is on, with what is still to play on a slide played before it turns.
 */
const showLayer = (page: Page) => page.locator('[data-testid="anyview-pptx-show"]');
const counter = (page: Page) => page.locator('[data-testid="anyview-pptx-show-page"]');
/** What the canvas playing the slide shows at a place, as red, green and blue. */
const shadeAt = (page: Page, x: number, y: number): Promise<number[]> =>
	page.evaluate(
		([x, y]) => {
			const canvas = document.querySelector('#office-host .anyview-office-shadow-host')!.shadowRoot!.querySelector<HTMLCanvasElement>('[data-testid="anyview-pptx-play"]');
			if (!canvas) return [-1, -1, -1];
			return Array.from(canvas.getContext('2d')!.getImageData(Math.round(canvas.width * x), Math.round(canvas.height * y), 1, 1).data).slice(0, 3);
		},
		[x, y] as [number, number],
	);
/** Waits until the show has the slide on its canvas and is not preparing the next: the counter says where it is. */
async function shownAs(page: Page, text: string): Promise<void> {
	await expect(counter(page)).toHaveText(text, { timeout: 15_000 });
	await expect.poll(async () => (await played(page)).present, { timeout: 5_000 }).toBe(true);
}
/** Waits for a slide's transition to be over — the longest takes a second — so that a press goes on to the next slide and does not only end the transition. */
const transitionedAway = (page: Page): Promise<void> => page.waitForTimeout(1_200);

test('P05.1 a show from the slide the user is on: a key plays what is still to play on the slide before it turns, then the slides turn, go back and are gone to by number; the notes can be shown; nothing of the deck may change meanwhile; at the end the slide, the choice and the zoom are as they were', async ({ page }) => {
	await page.goto('');
	await open(page, animated());
	await settle(page);
	const before = await objects(page);
	// The title is chosen and the zoom set to half: both are to be back when the show ends.
	await tap(page, middle(before[0]!).x, middle(before[0]!).y);
	const picked = await chosen(page);
	expect(picked).toHaveLength(1);
	await zoomTo(page, 0.5);
	await tool(page, '从当前幻灯片开始放映').click();
	await expect(showLayer(page)).toBeVisible();
	await shownAs(page, '1 / 3');
	// Entering the first slide: what its effects bring in is not there yet — a stray grey pixel of an edge at most; the text, shown, is a hundred.
	expect((await played(page)).ink).toBeLessThan(20);
	expect(await page.evaluate(() => window.__anyviewHarness.officeDeck('isLocked', []))).toBe(true);
	// A key to the right plays the slide's animations — the counter stays — and only when they are at rest does the next one turn the slide.
	await page.keyboard.press('ArrowRight');
	await expect.poll(async () => (await played(page)).blueAt, { timeout: 4_000 }).toBeGreaterThan(0.33);
	await expect(counter(page)).toHaveText('1 / 3');
	await page.keyboard.press('ArrowRight');
	await shownAs(page, '2 / 3');
	// 乙 comes on by a fade over 甲 — its rectangle goes as 乙 comes — and has no rectangle of its own; its text is there. A press while a
	// transition is under way ends the transition and no more, so it is waited for.
	await expect.poll(async () => (await played(page)).rect, { timeout: 4_000 }).toBe(0);
	await transitionedAway(page);
	expect((await played(page)).ink).toBeGreaterThan(0);
	// While the show is on nothing of the deck may change: by the deck's own operations, or by a key on the canvas that would take an
	// object away — it takes nothing, and the show goes on. (Whether it did is read once the show is over.)
	await expect(page.evaluate(() => window.__anyviewHarness.officeDeck('setNotes', ['', '放映中']) as Promise<never>)).rejects.toThrow('放映中');
	await page.keyboard.press('Delete');
	await expect(counter(page)).toHaveText('2 / 3');
	// A key goes on turning after a turn: the editor takes the focus back to itself in drawing each slide, and the keys are still the show's.
	await page.keyboard.press('ArrowRight');
	await shownAs(page, '3 / 3');
	// On by the controls: past the last slide the show stays there; back goes to the one before.
	await page.locator('[data-testid="anyview-pptx-show-next"]').click();
	await shownAs(page, '3 / 3');
	await page.locator('[data-testid="anyview-pptx-show-next"]').click();
	await page.waitForTimeout(600);
	await expect(counter(page)).toHaveText('3 / 3');
	await page.locator('[data-testid="anyview-pptx-show-prev"]').click();
	await shownAs(page, '2 / 3');
	// Gone to by its number.
	const jump = page.locator('[data-testid="anyview-pptx-show-jump"]');
	await jump.fill('1');
	await jump.press('Enter');
	await shownAs(page, '1 / 3');
	// The notes of the slide, when they are wanted.
	await expect(page.locator('[data-testid="anyview-pptx-show-notes"]')).toBeHidden();
	await page.locator('[data-testid="anyview-pptx-show-notes-toggle"]').click();
	await expect(page.locator('[data-testid="anyview-pptx-show-notes"]')).toHaveText('甲页备注');
	// Esc ends the show: the slide the user was on, the choice on it and the zoom are back, and the deck may be changed again.
	await page.keyboard.press('Escape');
	await expect(showLayer(page)).toHaveCount(0);
	await expect.poll(() => current(page)).toBe(1);
	await expect.poll(() => chosen(page)).toEqual(picked);
	await expect.poll(() => theZoom(page)).toBe(0.5);
	expect(await page.evaluate(() => window.__anyviewHarness.officeDeck('isLocked', []))).toBe(false);
	// The file is as it was.
	expect(await timed(await exported(page), SLIDES[0])).toEqual([
		[2, 'fade', 'click', 0, 500, 1],
		[4, 'fly', 'after', 200, 500, 1],
	]);
	expect((await objects(page)).map((one) => one.sourceId)).toEqual([2, 3, 4]);
});

test('P05.2 a slide goes on by itself after the time the file gives, and comes on by its transition from the slide before; a show begun at the first slide turns through a fade and a push', async ({ page }) => {
	await page.goto('');
	await open(page, animated());
	await settle(page);
	// 乙 goes on by itself 800 ms after it is at rest; 丙 is pushed up from below.
	await show(page, 2);
	await page.evaluate(() => window.__anyviewHarness.officeDeck('setTransition', [{ kind: 'fade', direction: null, speed: 'med', advanceAfter: 800, onClick: true }]));
	await idle(page);
	await tool(page, '从当前幻灯片开始放映').click();
	await expect(showLayer(page)).toBeVisible();
	await shownAs(page, '2 / 3');
	// Written down frame by frame from before 丙 comes on: whether the chart of 丙 — right of the middle, a little above it — is on the canvas, and where.
	await page.evaluate(() => {
		const samples: Array<{ at: number; chart: number[]; low: number[] }> = [];
		(window as unknown as { __frames: typeof samples }).__frames = samples;
		const began = performance.now();
		const tick = (): void => {
			const canvas = document.querySelector('#office-host .anyview-office-shadow-host')!.shadowRoot!.querySelector<HTMLCanvasElement>('[data-testid="anyview-pptx-play"]');
			if (canvas) {
				const context = canvas.getContext('2d')!;
				const { width, height } = canvas;
				const at = (x: number, y: number): number[] => Array.from(context.getImageData(Math.round(width * x), Math.round(height * y), 1, 1).data).slice(0, 3);
				samples.push({ at: Math.round(performance.now() - began), chart: at(0.62, 0.45), low: at(0.08, 0.12) });
			}
			if (performance.now() - began < 12_000) window.requestAnimationFrame(tick);
		};
		window.requestAnimationFrame(tick);
	});
	// Nobody touches it: 800 ms after the slide is at rest it goes on to 丙.
	await expect(counter(page)).toHaveText('3 / 3', { timeout: 8_000 });
	// 丙 is a chart to the right of its text: once it has come on, the place right of the middle is no longer white.
	await expect.poll(async () => (await shadeAt(page, 0.62, 0.45)).every((one) => one < 250), { timeout: 5_000 }).toBe(true);
	const frames = await page.evaluate(() => (window as unknown as { __frames: Array<{ chart: number[]; low: number[] }> }).__frames);
	// Before 丙 came on that place was 乙's white; the push brought 丙 up from below, so the low place — where 丙's title is — was still 乙's white while the chart, higher, had come up already.
	const first = frames.findIndex((one) => one.chart.every((part) => part < 250));
	expect(first).toBeGreaterThan(0);
	expect(frames[first - 1]!.chart.every((part) => part > 250)).toBe(true);
	const midway = frames.slice(0, first + 40).filter((one) => one.chart.every((part) => part < 250) && one.low.every((part) => part > 250));
	expect(midway.length).toBeGreaterThan(0);
	await page.locator('[data-testid="anyview-pptx-show-exit"]').click();
	await expect(showLayer(page)).toHaveCount(0);
	// From the first slide, 甲 turns to 乙 by the fade the file holds: 乙's text comes over 甲's rectangle.
	await show(page, 1);
	await tool(page, '从第一页开始放映').click();
	await expect(showLayer(page)).toBeVisible();
	await shownAs(page, '1 / 3');
	// 甲 has its two effects still to play: the first press on the control plays them and the counter stays, as a key does; the second turns the slide.
	await page.locator('[data-testid="anyview-pptx-show-next"]').click();
	await expect.poll(async () => (await played(page)).blueAt, { timeout: 4_000 }).toBeGreaterThan(0.33);
	await expect(counter(page)).toHaveText('1 / 3');
	// The effects take 1,200 ms from the press; a press while they still move would only bring them to rest.
	await page.waitForTimeout(1_300);
	// Written down frame by frame while 乙 comes on: the colour at one place inside 甲's rectangle — the middle of its pixels, found while 甲
	// is still there — before the turn and at every frame of it.
	await page.evaluate(() => {
		const root = document.querySelector('#office-host .anyview-office-shadow-host')!.shadowRoot!;
		const canvas = root.querySelector<HTMLCanvasElement>('[data-testid="anyview-pptx-play"]')!;
		const context = canvas.getContext('2d')!;
		const { width, height } = canvas;
		const data = context.getImageData(0, 0, width, height).data;
		let across = 0;
		let down = 0;
		let many = 0;
		for (let at = 0; at < data.length; at += 4) {
			if (Math.abs(data[at]! - 68) < 8 && Math.abs(data[at + 1]! - 114) < 8 && Math.abs(data[at + 2]! - 196) < 8) {
				across += (at / 4) % width;
				down += Math.floor(at / 4 / width);
				many += 1;
			}
		}
		const place: [number, number] = many > 0 ? [Math.round(across / many), Math.round(down / many)] : [Math.round(width / 2), Math.round(height / 2)];
		const colour = (of: CanvasRenderingContext2D): number[] => Array.from(of.getImageData(place[0], place[1], 1, 1).data).slice(0, 3);
		const samples: Array<{ page: string; at: number[] }> = [{ page: 'before', at: colour(context) }];
		const held = window as unknown as { __fade: typeof samples; __shade: number[] };
		held.__fade = samples;
		held.__shade = samples[0]!.at;
		const began = performance.now();
		const tick = (): void => {
			const playing = document.querySelector('#office-host .anyview-office-shadow-host')!.shadowRoot!.querySelector<HTMLCanvasElement>('[data-testid="anyview-pptx-play"]');
			if (playing) {
				const at = colour(playing.getContext('2d')!);
				samples.push({ page: document.querySelector('[data-testid="anyview-pptx-show-page"]')?.textContent ?? '', at });
				held.__shade = at;
			}
			if (performance.now() - began < 6_000) window.requestAnimationFrame(tick);
		};
		window.requestAnimationFrame(tick);
	});
	await page.locator('[data-testid="anyview-pptx-show-next"]').click();
	await shownAs(page, '2 / 3');
	// Waited for the fade to be over — the place is 乙's white — and before 乙 goes on to 丙 by itself.
	await expect.poll(() => page.evaluate(() => (window as unknown as { __shade: number[] }).__shade.every((one) => one > 245)), { timeout: 4_000, intervals: [50] }).toBe(true);
	await page.keyboard.press('Escape');
	await expect(showLayer(page)).toHaveCount(0);
	// The place was the rectangle's own colour under 甲, still nearly so as 乙 began to come over it, and grew paler frame by frame — never
	// darker — until it is 乙's white: a fade.
	const taken = await page.evaluate(() => (window as unknown as { __fade: Array<{ page: string; at: number[] }> }).__fade);
	expect(Math.abs(taken[0]!.at[0]! - 68)).toBeLessThan(10);
	const fade = taken.filter((one) => one.page === '2 / 3');
	expect(fade.length).toBeGreaterThan(10);
	expect(fade[0]!.at[0]!).toBeLessThan(180);
	expect(fade.some((one) => one.at[0]! > 100 && one.at[0]! < 235)).toBe(true);
	expect(fade.at(-1)!.at.every((one) => one > 245)).toBe(true);
	for (let at = 1; at < fade.length; at += 1) expect(fade[at]!.at[0]!).toBeGreaterThanOrEqual(fade[at - 1]!.at[0]! - 2);
});

test('P05.3 on a phone the show is begun from behind the one button, and a tap, a swipe to the left and a swipe to the right do what the keys do', async ({ page }) => {
	await page.goto('');
	await open(page, animated());
	await settle(page);
	await page.setViewportSize({ width: 390, height: 844 });
	await page.waitForTimeout(400);
	const more = page.locator('.anyview-pptx-toggle');
	if ((await more.getAttribute('aria-expanded')) !== 'true') await more.click();
	await tool(page, '从当前幻灯片开始放映').click();
	await expect(showLayer(page)).toBeVisible();
	await shownAs(page, '1 / 3');
	const bar = await page.locator('.anyview-pptx-show-bar').boundingBox();
	const at = await frame(page);
	const x = at.left + at.across * SLIDE_WIDTH * 0.5;
	const y = at.top + at.down * SLIDE_HEIGHT * 0.4;
	expect(bar !== null && bar.y >= 844 - 60).toBe(true);
	// A tap on the slide plays what is still to play.
	await page.mouse.click(x, y);
	await expect.poll(async () => (await played(page)).ink, { timeout: 4_000 }).toBeGreaterThan(0);
	await expect(counter(page)).toHaveText('1 / 3');
	// A swipe to the left turns to the next slide; one to the right goes back.
	await page.waitForTimeout(1_500);
	await page.mouse.move(x + 80, y);
	await page.mouse.down();
	await page.mouse.move(x - 80, y, { steps: 8 });
	await page.mouse.up();
	await shownAs(page, '2 / 3');
	await page.mouse.move(x - 80, y);
	await page.mouse.down();
	await page.mouse.move(x + 80, y, { steps: 8 });
	await page.mouse.up();
	await shownAs(page, '1 / 3');
	await page.locator('[data-testid="anyview-pptx-show-exit"]').click();
	await expect(showLayer(page)).toHaveCount(0);
});

test('P05.4 the whole deck read once more apart from the editor after a theme change and a notes change: the animations are kept through the theme change, and the masters and the animations through the notes change', async ({ page }) => {
	await page.goto('');
	await open(page, animated());
	await settle(page);
	const animatedSlide: Array<[number, string, string, number, number, number]> = [
		[2, 'fade', 'click', 0, 500, 1],
		[4, 'fly', 'after', 200, 500, 1],
	];
	// The theme's fonts are changed, which is made in the file and reopened in the editor.
	await openMasters(page);
	const fonts = asked(page, '主题字体');
	await fonts.locator('input[aria-label="标题字体"]').fill('Noto Sans CJK SC');
	await fonts.locator('button', { hasText: '应用' }).click();
	await expect(said(page)).toHaveText('已应用');
	await idle(page);
	await closeMasters(page);
	await openMotion(page);
	await expect(effects(page)).toHaveCount(2);
	expect(await timed(await exported(page), SLIDES[0])).toEqual(animatedSlide);
	await motion(page).locator('button', { hasText: '关闭' }).click();
	// The notes of the animated slide are changed, which is the editor's own.
	const slides = await read(page);
	await page.evaluate(([id]) => window.__anyviewHarness.officeDeck('setNotes', [id, '改过的备注']), [slides[0]!.id] as [string]);
	await idle(page);
	// Read apart: the pages, the notes, the media, the layout each page uses, the time tree, the hidden pages and where the objects stand.
	const saved = await exported(page);
	const pkg = await DocxPackage.open(saved);
	const pages = slidesIn(pkg);
	expect(pages.map((one) => [one.part, one.hidden, one.layout])).toEqual([
		['ppt/slides/slide1.xml', false, 'ppt/slideLayouts/slideLayout1.xml'],
		['ppt/slides/slide2.xml', false, 'ppt/slideLayouts/slideLayout1.xml'],
		['ppt/slides/slide3.xml', false, 'ppt/slideLayouts/slideLayout1.xml'],
	]);
	expect(pages.map((one) => notesTextIn(pkg, one.part) ?? '')).toEqual(['改过的备注', '乙页备注', '']);
	// What the pictures of the first slide lead to is in the package, whatever the engine named the parts.
	const pictures = pkg.relationshipsOfType(SLIDES[0], IMAGE).map((one) => pkg.targetOf(SLIDES[0], one.id));
	expect(pictures.length).toBeGreaterThan(0);
	for (const one of pictures) expect(one !== null && pkg.has(one)).toBe(true);
	expect(await timed(saved, SLIDES[0])).toEqual(animatedSlide);
	expect((await timed(saved, SLIDES[1])).length).toBe(0);
	expect(await transitioned(saved, SLIDES[0])).toMatchObject({ kind: 'none' });
	expect(await transitioned(saved, SLIDES[1])).toMatchObject({ kind: 'fade' });
	expect(await transitioned(saved, SLIDES[2])).toMatchObject({ kind: 'push', direction: 'u', advanceAfter: 3000 });
	expect((await held(saved)).map((one) => [one.sourceId, one.x, one.y])).toEqual((await held(animated())).map((one) => [one.sourceId, one.x, one.y]));
	// The theme change is in the file, where the master leads to it, and the master is still there.
	const MASTER_PART = 'ppt/slideMasters/slideMaster1.xml';
	const themePart = joinPart(MASTER_PART, pkg.relationshipsOfType(MASTER_PART, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme')[0]!.target);
	expect(pkg.text(themePart)).toContain('Noto Sans CJK SC');
	expect(pkg.has(MASTER_PART)).toBe(true);
	expect(deckProblems(pkg)).toEqual([]);
	// And the editor still has them: the masters panel reads the chain, the motion panel the effects.
	await openMasters(page);
	await expect(panel(page).locator('.anyview-masters-chain')).toContainText('母版「');
	await closeMasters(page);
	await openMotion(page);
	await expect(effects(page)).toHaveCount(2);
});

test("P05.5 where the browser allows no full screen — a phone's — the show fills the tab instead; when it ends the deck is where the embed put it, and what was changed before it and saved nowhere is still there", async ({ page }) => {
	await page.goto('');
	// The way into a full screen is taken from the page before the deck is opened.
	await page.evaluate(() => Object.defineProperty(Element.prototype, 'requestFullscreen', { value: undefined, configurable: true }));
	await open(page, animated());
	await settle(page);
	await page.setViewportSize({ width: 390, height: 844 });
	await page.waitForTimeout(400);
	const room = (): Promise<{ box: number[]; view: number[]; styled: string | null; tools: string; drawn: number }> =>
		page.evaluate(() => {
			const box = document.querySelector('#office-host')!.getBoundingClientRect();
			const canvas = document.querySelector('#office-host .anyview-office-shadow-host')!.shadowRoot!.querySelector<HTMLCanvasElement>('[data-testid="pptx-slide-canvas"]')!;
			return { box: [box.x, box.y, box.width, box.height], view: [window.innerWidth, window.innerHeight], styled: document.querySelector('#office-host')!.getAttribute('style'), tools: getComputedStyle(document.querySelector('#office-host .anyview-pptx-tools')!).display, drawn: canvas.getBoundingClientRect().width };
		});
	const before = await room();
	const more = page.locator('.anyview-pptx-toggle');
	if ((await more.getAttribute('aria-expanded')) !== 'true') await more.click();
	// Changed before the show and in no file yet: the notes of 甲.
	const slides = await read(page);
	await page.evaluate(([id]) => window.__anyviewHarness.officeDeck('setNotes', [id, '放映前写下的备注']), [slides[0]!.id] as [string]);
	await tool(page, '从当前幻灯片开始放映').click();
	await expect(showLayer(page)).toBeVisible();
	await shownAs(page, '1 / 3');
	// In no full screen — and the editor's own container, not the show's layer alone, is over the whole tab: the slide is drawn to the tab.
	const during = await room();
	expect(await page.evaluate(() => document.fullscreenElement === null)).toBe(true);
	expect(during.box).toEqual([0, 0, during.view[0]!, during.view[1]!]);
	expect(during.tools).toBe('none');
	expect(during.drawn).toBeGreaterThan(during.view[0]! * 0.8);
	// A tap plays what is still to play, the editor being under the show.
	const at = await frame(page);
	await tap(page, at.left + at.across * SLIDE_WIDTH * 0.5, at.top + at.down * SLIDE_HEIGHT * 0.5);
	await expect.poll(async () => (await played(page)).blueAt, { timeout: 4_000 }).toBeGreaterThan(0.33);
	await page.locator('[data-testid="anyview-pptx-show-exit"]').click();
	await expect(showLayer(page)).toHaveCount(0);
	// The deck is where the embed put it — styled as it was — and what was changed is still there.
	const after = await room();
	expect([after.box, after.styled]).toEqual([before.box, before.styled]);
	expect((await read(page)).map((one) => one.notes)).toEqual(['放映前写下的备注', '乙页备注', '']);
});
