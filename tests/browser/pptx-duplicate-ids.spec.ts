/**
 * Scribe S14, as the report made it: the table sample with the numbers its file gives, opened as a tab does. Its title and its table
 * have one number; a merge asked of the table is refused, which ones share the number is said, and the file is not changed. The same
 * sample with numbers of its own — in a copy made here, not in the sample on the disk — merges as asked.
 */
import type { Page } from '@playwright/test';
import { DocxPackage } from '../../src/office/docx/package';
import { deckProblems } from '../../src/office/pptx/slides';
import { shapesIn } from '../../src/office/pptx/shapes';
import { expect, test, fixtureBytes } from './xlsx-harness';
import { SLIDES, deckChanged, numberedIds } from './pptx-samples';

type Placed = { id?: string; sourceId: number; kind: string; x: number; y: number; width: number; height: number; text: string; name: string };

const SLIDE_WIDTH = 12_192_000;
const SLIDE_HEIGHT = 6_858_000;
/** The sample as it is: its generator gave the title and the table the same number. */
const sample = (): Uint8Array => new Uint8Array(fixtureBytes('表格.pptx'));

async function open(page: Page, data: Uint8Array): Promise<void> {
	const made = await page.evaluate(([text]) => window.__anyviewHarness.createOffice('pptx', text, false), [btoa(String.fromCharCode(...data))] as [string]);
	expect(made.ready, made.error).toBe(true);
	await page.evaluate(() => window.__anyviewHarness.officeCall('whenHydrated', []));
	await expect.poll(() => page.evaluate(async () => (await window.__anyviewHarness.officeDeck('view.snapshot.layout', [])) !== null)).toBe(true);
}
const objects = (page: Page): Promise<Placed[]> => page.evaluate(() => window.__anyviewHarness.officeDeck('shapes', [])) as Promise<Placed[]>;
const tool = (page: Page, title: string) => page.locator(`.anyview-pptx-tools button[title^="${title}"]`);
const status = (page: Page) => page.locator('.anyview-pptx-tools .anyview-word-status');
/** What each object is as the deck holds it, without its engine id: kind, number, name, place and text. */
const held = (ones: Placed[]): string[] => ones.map((one) => `${one.kind} ${one.sourceId} ${one.name} ${JSON.stringify([one.x, one.y, one.width, one.height])} ${one.text}`);

async function tapMiddle(page: Page, one: Placed): Promise<void> {
	const frame = await page.evaluate(([width, height]) => {
		const box = document.querySelector('#office-host .anyview-office-shadow-host')!.shadowRoot!.querySelector<HTMLElement>('[data-testid="pptx-slide-canvas"]')!.getBoundingClientRect();
		return { left: box.left, top: box.top, across: box.width / width, down: box.height / height };
	}, [SLIDE_WIDTH, SLIDE_HEIGHT] as const);
	await page.mouse.click(frame.left + (one.x + one.width / 2) * frame.across, frame.top + (one.y + one.height / 2) * frame.down);
}

/** Asks for the merge of the first row's first two cells of the table chosen. */
async function askMerge(page: Page): Promise<void> {
	await tool(page, '对象的其他操作').click();
	await page.locator('.anyview-dialog button', { hasText: /^合并单元格…$/ }).click();
	const dialog = page.locator('.anyview-dialog');
	await expect(dialog).toBeVisible();
	for (const [name, value] of Object.entries({ firstRow: '1', firstColumn: '1', lastRow: '1', lastColumn: '2' })) await dialog.locator(`[name="${name}"]`).fill(value);
	await dialog.locator('button', { hasText: /^合并$/ }).click();
	await expect(dialog).toHaveCount(0);
}

const saved = async (page: Page) => DocxPackage.open(new Uint8Array(await page.evaluate(() => window.__anyviewHarness.officeExport())));

test.describe('objects that share a number (Scribe S14)', () => {
	test('S14.1 the sample as it is: the merge asked of the table is refused and said; the title, the table and the file are not changed', async ({ page }) => {
		await page.goto('');
		await open(page, sample());
		const before = held(await objects(page));
		expect(before.filter((one) => one.startsWith('shape 2')).length).toBe(1);
		expect(before.filter((one) => one.startsWith('table 2')).length).toBe(1);
		// The table is chosen by a tap on a cell, as the report did.
		await tapMiddle(page, (await objects(page)).find((one) => one.kind === 'table')!);
		await askMerge(page);
		// Said which ones share the number, by name; nothing else is claimed.
		await expect(status(page)).toHaveText(/编号同为 2/);
		expect(await status(page).getAttribute('data-tone')).toBe('error');
		const said = (await status(page).textContent()) ?? '';
		for (const one of (await objects(page)).filter((item) => item.sourceId === 2)) expect(said).toContain(one.name);
		// The deck still holds what it held, and the file has no merge in it.
		expect(held(await objects(page))).toEqual(before);
		const pkg = await saved(page);
		expect(pkg.text(SLIDES[0])).not.toMatch(/gridSpan/);
		expect(shapesIn(pkg, SLIDES[0]).filter((one) => one.id === 2).map((one) => one.kind).sort()).toEqual(['shape', 'table']);
		expect(deckProblems(pkg)).toEqual([]);
	});

	test('S14.2 the same sample with numbers of its own, in a copy made here: the merge is done to the table', async ({ page }) => {
		await page.goto('');
		await open(page, await deckChanged(sample(), numberedIds));
		await tapMiddle(page, (await objects(page)).find((one) => one.kind === 'table')!);
		await askMerge(page);
		await expect(status(page)).toHaveText('合并了单元格');
		const pkg = await saved(page);
		expect(pkg.text(SLIDES[0]).replace(/>\s+</g, '><')).toContain('<a:tc gridSpan="2">');
		const ones = shapesIn(pkg, SLIDES[0]);
		expect(new Set(ones.map((one) => one.id)).size).toBe(ones.length);
		expect(ones.find((one) => one.kind === 'shape')!.text).toBe(shapesIn(await DocxPackage.open(sample()), SLIDES[0]).find((one) => one.kind === 'shape')!.text);
		expect(deckProblems(pkg)).toEqual([]);
	});
});
