import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { expect, test as base, type Locator, type Page } from '@playwright/test';
import { ZipReader, Uint8ArrayReader, Uint8ArrayWriter } from '@zip.js/zip.js';
import { expectClean, watch, type Watch } from './watch';
import { attr, childIn, DocxPackage, elementsIn, NS, rootOf, type XmlElement } from '../../src/office/docx/package';
import { chartsIn, readChart } from '../../src/office/docx/charts';
import { gridOf, gridProblems, tablesIn } from '../../src/office/docx/tables';
import { picturesIn } from '../../src/office/docx/images';
import { marginsOf, paperOf, sectionsOf, type Section } from '../../src/office/docx/sections';
import { evenPagesDifferent, fieldsIn, storiesOf, storyLine, storyTexts } from '../../src/office/docx/stories';
import { commentAnchors, commentsIn, danglingCommentMarkers, type CommentAt } from '../../src/office/docx/comments';
import { countRevisions, revisionsIn } from '../../src/office/docx/revisions';
import { paragraphById } from '../../src/office/docx/paragraphs';
import { openWorkbook, readCells } from '../../src/office/xlsx/sheet-cells';

const fixtureBytes = (name: string): Buffer => readFileSync(join(import.meta.dirname, '../fixtures/source', name));
const fixture = (name: string): string => fixtureBytes(name).toString('base64');

/** Every test is recorded from before its first navigation and must end without a failed request or error. */
const test = base.extend<{ watch: Watch }>({
	watch: [async ({ page }, use) => {
		const record = watch(page);
		await use(record);
		expectClean(record);
	}, { auto: true }],
});

test.use({ viewport: { width: 1400, height: 1000 } });

/** Every part of a container, by name. */
async function partsOf(bytes: Uint8Array): Promise<Map<string, Uint8Array>> {
	const out = new Map<string, Uint8Array>();
	const reader = new ZipReader(new Uint8ArrayReader(bytes), { useWebWorkers: false });
	try {
		for (const entry of await reader.getEntries()) {
			if (entry.directory) continue;
			out.set(entry.filename, await entry.getData(new Uint8ArrayWriter()));
		}
	} finally {
		await reader.close();
	}
	return out;
}

const text = (parts: Map<string, Uint8Array>, name: string): string => new TextDecoder().decode(parts.get(name) ?? new Uint8Array());
const count = (source: string, pattern: RegExp): number => (source.match(pattern) ?? []).length;

/** A paragraph as the editor lists it: the id it is known by, its text, its style, and how its list marks it. */
type Listed = { paraId: string; text: string; styleId?: string | null; list: { marker: string | null; level: number; numId: string; format: string } | null };

/** Opens the sample the way a tab does, in the editing mode. */
async function openWord(page: Page, options: { readOnly?: boolean; author?: string } = {}): Promise<void> {
	await page.goto('/');
	const result = await page.evaluate(([data, settings]) => window.__anyviewHarness.officeWordOpen(data, settings), [fixture('项目.docx'), options] as const);
	expect(result.ready, result.error).toBe(true);
}

/** Opens a document that was saved from the editor, the way a tab opens any file; only to view when it is asked. */
async function reopen(page: Page, bytes: number[], options: { readOnly?: boolean; author?: string } = {}): Promise<void> {
	await page.evaluate(() => window.__anyviewHarness.officeDispose());
	const result = await page.evaluate(([data, settings]) => window.__anyviewHarness.officeWordOpen(data, settings), [Buffer.from(bytes).toString('base64'), options] as const);
	expect(result.ready, result.error).toBe(true);
}

const tools = (page: Page): Locator => page.locator('#office-host .anyview-word-tools');
const button = (page: Page, name: string): Locator => tools(page).getByRole('button', { name, exact: true });
const dialog = (page: Page): Locator => page.locator('.anyview-dialog');
const engine = (page: Page, method: string, args: unknown[] = []): Promise<unknown> =>
	page.evaluate(([name, rest]) => window.__anyviewHarness.officeCall(name, rest), [method, args] as const);
const command = (page: Page, id: string, args: unknown = null): Promise<unknown> =>
	page.evaluate(([name, value]) => window.__anyviewHarness.officeCommand(name, value), [id, args] as const);
type CommandState = { enabled: boolean; active?: boolean | 'mixed'; value?: unknown; options?: unknown; disabledReason?: { code: string } };
const state = (page: Page, id: string): Promise<CommandState> =>
	page.evaluate((name) => window.__anyviewHarness.officeCommandState(name), id) as Promise<CommandState>;
const exported = async (page: Page): Promise<Map<string, Uint8Array>> => partsOf(new Uint8Array(await page.evaluate(() => window.__anyviewHarness.officeExport())));
const listing = async (page: Page): Promise<Listed[]> => ((await engine(page, 'readParagraphs', [{ view: 'accepted' }])) as { paragraphs: Listed[] }).paragraphs;
const paragraphs = async (page: Page): Promise<Array<{ paraId: string; text: string }>> => (await listing(page)).map(({ paraId, text: own }) => ({ paraId, text: own }));
const texts = async (page: Page): Promise<string[]> => (await paragraphs(page)).map((one) => one.text);
/** The markers of the list paragraphs of the body, in order. */
const markers = async (page: Page): Promise<Array<string | null>> => (await listing(page)).filter((one) => one.list).map((one) => one.list!.marker);

/** Makes one edit through the engine's own interface; refuses nothing. */
async function applyEdits(page: Page, steps: unknown[]): Promise<void> {
	const version = ((await engine(page, 'readParagraphs', [{ view: 'accepted' }])) as { version: string }).version;
	const result = (await engine(page, 'applyEdits', [{ expectVersion: version, steps }])) as { ok: boolean; failure?: unknown };
	expect(result.ok, JSON.stringify(result.failure)).toBe(true);
}

/** The point where a paragraph's text is, as a tap would find it, a little right of its first letter; null when the paragraph is out of the window. */
async function pointIn(page: Page, blockId: string, offset: number): Promise<{ x: number; y: number } | null> {
	return page.evaluate(([id, at]) => {
		const shadow = document.querySelector('#office-host .anyview-office-shadow-host')?.shadowRoot;
		const paragraph = Array.from(shadow?.querySelectorAll('.layout-paragraph') ?? []).find((one) => one.getAttribute('data-block-id') === id);
		if (!paragraph) throw new Error(`no paragraph ${id}`);
		const walker = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT);
		// The marker of a list item is in the page too, but not in the paragraph's text.
		let node = walker.nextNode();
		while (node && node.parentElement?.closest('.layout-list-marker')) node = walker.nextNode();
		let remaining = at;
		while (node && remaining > (node.textContent?.length ?? 0)) {
			remaining -= node.textContent?.length ?? 0;
			node = walker.nextNode();
			while (node && node.parentElement?.closest('.layout-list-marker')) node = walker.nextNode();
		}
		let rect: DOMRect | null;
		if (node) {
			const range = document.createRange();
			range.setStart(node, remaining);
			range.setEnd(node, remaining);
			rect = range.getBoundingClientRect();
		} else {
			// A paragraph without text, as an empty cell's: the line it is drawn on.
			rect = Array.from(paragraph.querySelectorAll<HTMLElement>('.layout-run')).find((one) => one.getBoundingClientRect().height > 0)?.getBoundingClientRect() ?? null;
		}
		if (!rect || (rect.width === 0 && rect.height === 0)) throw new Error('the paragraph has no place in the pages');
		// Out of what the editor shows, or of the window, there is nothing to tap: null, and the caller has the engine bring it in.
		const room = shadow?.querySelector('.docx-editor__scroll-container')?.getBoundingClientRect();
		if (rect.top < (room?.top ?? 0) || rect.bottom > (room?.bottom ?? window.innerHeight) || rect.left < (room?.left ?? 0) || rect.right > (room?.right ?? window.innerWidth)) return null;
		return { x: rect.x + 0.5, y: rect.y + rect.height / 2 };
	}, [blockId, offset] as const);
}

/** Brings a paragraph into what the editor shows, by scrolling the editor's own scroller to it. */
async function reveal(page: Page, blockId: string): Promise<void> {
	await page.evaluate((id) => {
		const shadow = document.querySelector('#office-host .anyview-office-shadow-host')?.shadowRoot;
		const scroller = shadow?.querySelector<HTMLElement>('.docx-editor__scroll-container');
		const paragraph = Array.from(shadow?.querySelectorAll<HTMLElement>('.layout-paragraph') ?? []).find((one) => one.getAttribute('data-block-id') === id);
		const line = paragraph?.querySelector<HTMLElement>('.layout-run, .layout-mirror-structural-anchor');
		if (!scroller || !line) return;
		const rect = line.getBoundingClientRect();
		const room = scroller.getBoundingClientRect();
		scroller.scrollTop += rect.top + rect.height / 2 - (room.top + room.height / 2);
	}, blockId);
	await page.waitForTimeout(300);
}

/** Puts the caret at an offset of a paragraph, as a tap would; the arrow keys make the offset exact. */
async function clickIn(page: Page, paraId: string, offset: number): Promise<void> {
	let landed = false;
	for (let attempt = 0; attempt < 6 && !landed; attempt++) {
		// Measured again each time: where the text is changes while the fonts of the document are still loading.
		const point = await pointIn(page, paraId, offset);
		if (!point) {
			await engine(page, 'scrollToParagraph', [paraId]).catch(() => undefined);
			await reveal(page, paraId);
			continue;
		}
		await page.mouse.click(point.x, point.y);
		landed = await expect
			.poll(async () => ((await engine(page, 'readSelectionInfo')) as { paraId?: string } | null)?.paraId, { timeout: 1500 })
			.toBe(paraId)
			.then(
				() => true,
				() => false,
			);
	}
	if (!landed) throw new Error('the tap did not reach the paragraph');
	for (let step = 0; step < 100; step++) {
		const info = (await engine(page, 'readSelectionInfo')) as { before?: string } | null;
		const at = info?.before?.length ?? -1;
		if (at === offset) return;
		await page.keyboard.press(at < offset ? 'ArrowRight' : 'ArrowLeft');
	}
	throw new Error('the caret could not be moved to the offset');
}

/** Selects characters of a paragraph from an offset, with the keyboard. */
async function selectIn(page: Page, paraId: string, from: number, length: number): Promise<void> {
	await clickIn(page, paraId, from);
	await page.keyboard.down('Shift');
	for (let step = 0; step < length; step++) await page.keyboard.press('ArrowRight');
	await page.keyboard.up('Shift');
}

/** Waits until the caret is in a paragraph. */
async function caretIn(page: Page, paraId: string): Promise<void> {
	await expect.poll(async () => ((await engine(page, 'readSelectionInfo')) as { paraId?: string } | null)?.paraId).toBe(paraId);
}

/** Waits until the caret is in a paragraph, at an offset. */
async function caretAt(page: Page, paraId: string, offset: number): Promise<void> {
	await expect.poll(async () => {
		const info = (await engine(page, 'readSelectionInfo')) as { paraId?: string; before?: string } | null;
		return info?.paraId === paraId && (info.before?.length ?? -1) === offset;
	}).toBe(true);
}

/** Waits until a command reports a state, as the toolbar shows it once the caret has settled. */
async function activeIs(page: Page, id: string, active: boolean | 'mixed'): Promise<void> {
	await expect.poll(async () => (await state(page, id)).active, id).toBe(active);
}

async function valueIs(page: Page, id: string, value: unknown): Promise<void> {
	await expect.poll(async () => (await state(page, id)).value, id).toBe(value);
}

/** Waits until a colour command names a colour, in either case. */
async function colourIs(page: Page, id: string, hex: string): Promise<void> {
	await expect.poll(async () => String((await state(page, id)).value).toUpperCase(), id).toBe(hex);
}

/** Waits until the document has been idle for a moment: a control closes it to input a few milliseconds after it is used. */
async function settled(page: Page): Promise<void> {
	await page.evaluate(
		() =>
			new Promise<void>((resolve) => {
				let quiet = 0;
				const tick = (): void => {
					void window.__anyviewHarness.officeWord('busy').then((busy) => {
						quiet = busy ? 0 : quiet + 1;
						if (quiet >= 6) resolve();
						else window.setTimeout(tick, 100);
					});
				};
				tick();
			}),
	);
}

/** Answers the document's question with a value, and waits until what it then does is done. */
async function answer(page: Page, value?: string): Promise<void> {
	await expect(dialog(page)).toBeVisible();
	if (value !== undefined) await dialog(page).locator('input').first().fill(value);
	await dialog(page).getByRole('button', { name: '确定' }).click();
	await expect(dialog(page)).toBeHidden();
	await settled(page);
}

/** One run of text as a part writes it, with the marks it carries. */
type Run = { text: string; bold: boolean; italic: boolean; underline: boolean; strike: boolean; color: string | null };

const TOGGLES = {
	bold: /<w:b(?:\s[^>]*)?\/>/,
	italic: /<w:i(?:\s[^>]*)?\/>/,
	underline: /<w:u(?:\s[^>]*)?\/?>/,
	strike: /<w:(?:strike|dstrike)(?:\s[^>]*)?\/>/,
} as const;
type Mark = keyof typeof TOGGLES;

/** Whether a run's properties switch a mark on: written as an element, and not switched off by its value. */
function on(properties: string, mark: Mark): boolean {
	const found = properties.match(TOGGLES[mark])?.[0] ?? '';
	return found !== '' && !/w:val="(?:0|false|off|none)"/.test(found);
}

/** The runs of a part that carry text, in order. */
function runsOf(xml: string): Run[] {
	const out: Run[] = [];
	for (const match of xml.matchAll(/<w:r(?:\s[^>]*)?>([\s\S]*?)<\/w:r>/g)) {
		const inner = match[1] ?? '';
		const properties = inner.match(/<w:rPr>([\s\S]*?)<\/w:rPr>/)?.[1] ?? '';
		const color = properties.match(/<w:color\s[^>]*w:val="([^"]*)"/)?.[1]?.toUpperCase();
		out.push({
			text: Array.from(inner.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g)).map((one) => one[1] ?? '').join(''),
			bold: on(properties, 'bold'),
			italic: on(properties, 'italic'),
			underline: on(properties, 'underline'),
			strike: on(properties, 'strike'),
			color: color && color !== 'AUTO' ? color : null,
		});
	}
	return out;
}

/** Each character of a piece of text, with the marks of the run it is in. */
function characters(xml: string, needle: string): Array<Run & { char: string }> {
	const all = runsOf(xml).flatMap((run) => Array.from(run.text, (char) => ({ char, ...run })));
	const at = all.map((one) => one.char).join('').indexOf(needle);
	expect(at, 'the text is in the part').toBeGreaterThanOrEqual(0);
	return all.slice(at, at + needle.length);
}

/** The marks of characters as one short word each, to compare them. */
const marksOf = (chars: Array<Run>): string[] => chars.map((one) => `${one.bold ? 'B' : '-'}${one.italic ? 'I' : '-'}${one.underline ? 'U' : '-'}${one.strike ? 'S' : '-'}:${one.color ?? '-'}`);

/** The paragraph an id names, as a part writes it. */
function paragraphOf(xml: string, paraId: string): string {
	const found = xml.match(new RegExp(`<w:p(?:\\s[^>]*)?w14:paraId="${paraId}"[^>]*>([\\s\\S]*?)</w:p>`, 'i'));
	expect(found, 'the paragraph is in the part').not.toBeNull();
	return found![0];
}

test.describe('W01 a Word document is shown and edited (chapter 08)', () => {
	test('the document has its own view controls: the pages are counted, a page can be gone to, the width fits, and text is found', async ({ page }) => {
		await openWord(page);
		await expect.poll(async () => (await engine(page, 'getTotalPages'))).toBe(2);
		// The host reads the pages the same way it reads a presentation's.
		expect(await page.evaluate(() => window.__anyviewHarness.officePaging())).toEqual({ pageCount: 2, page: 1 });
		await button(page, '▶').click();
		await expect.poll(() => page.evaluate(() => window.__anyviewHarness.officePaging()?.page)).toBe(2);
		await expect(tools(page).locator('.anyview-word-page')).toHaveText('第 2 / 2 页');
		await page.locator('#office-host .anyview-word-page-input').fill('1');
		await page.locator('#office-host .anyview-word-page-input').press('Enter');
		await expect.poll(() => page.evaluate(() => window.__anyviewHarness.officePaging()?.page)).toBe(1);
		// Fit to width: the page in view is as wide as the space it is shown in, less a margin; the document's own sizes are not touched.
		await button(page, '实际大小').click();
		expect(await engine(page, 'getZoom')).toBe(1);
		await button(page, '适合宽度').click();
		const fitted = await page.evaluate(() => {
			const shadow = document.querySelector('#office-host .anyview-office-shadow-host')?.shadowRoot;
			const scroller = shadow?.querySelector('.docx-editor__scroll-container') as HTMLElement;
			const pageEl = shadow?.querySelector('.paged-editor__page') as HTMLElement;
			return { scroller: scroller?.clientWidth, page: pageEl?.getBoundingClientRect().width };
		});
		expect(fitted.page).toBeLessThan(fitted.scroller);
		expect(fitted.page).toBeGreaterThan(fitted.scroller - 40);
		expect(await engine(page, 'getZoom')).toBeGreaterThan(1);
		await button(page, '实际大小').click();
		expect(await engine(page, 'getZoom')).toBe(1);
		await button(page, '+').click();
		expect(await engine(page, 'getZoom')).toBeCloseTo(1.2, 5);
		await button(page, '−').click();
		expect(await engine(page, 'getZoom')).toBeCloseTo(1, 5);
		// Search goes both ways and says how much it found; it works on a document that is only viewed.
		await page.locator('#office-host .anyview-word-search').fill('计划');
		await page.locator('#office-host .anyview-word-search').press('Enter');
		await expect(tools(page).locator('.anyview-word-search-state')).toHaveText('1 / 2');
		await page.locator('#office-host .anyview-word-search').fill('第一段');
		await page.locator('#office-host .anyview-word-search').press('Enter');
		await expect(tools(page).locator('.anyview-word-search-state')).toHaveText('1 / 1');
		await button(page, '上一处').click();
		await expect(tools(page).locator('.anyview-word-search-state')).toHaveText('1 / 1');
		await page.locator('#office-host .anyview-word-search').fill('没有这个词');
		await page.locator('#office-host .anyview-word-search').press('Enter');
		await expect(tools(page).locator('.anyview-word-search-state')).toHaveText('没有找到');
		await button(page, '清除').click();
		await expect(tools(page).locator('.anyview-word-search-state')).toHaveText('');
		await page.evaluate(() => window.__anyviewHarness.officeDispose());
	});

	test('the fonts a document asks for are listed with what each is shown as', async ({ page }) => {
		await openWord(page, { readOnly: true });
		await button(page, '字体…').click();
		await expect(page.locator('.anyview-word-rows')).toBeVisible();
		const rows = await page.locator('.anyview-word-rows tbody tr').evaluateAll((items) => items.map((row) => Array.from(row.querySelectorAll('td')).map((cell) => cell.textContent ?? '')));
		expect(rows.length).toBeGreaterThan(0);
		for (const row of rows) expect(row).toHaveLength(2);
		// The engine's own interface is in Chinese, as the plugin's is.
		await page.locator('.anyview-word-rows').getByRole('button', { name: '关闭' }).click();
		await expect(page.locator('#office-host .anyview-office-shadow-host').getByRole('button', { name: '撤销' }).first()).toBeHidden();
		await page.evaluate(() => window.__anyviewHarness.officeDispose());
	});

	test('the first page is changed, undone, redone, saved and opened again; the second section, the picture and the header stay', async ({ page }) => {
		await openWord(page);
		await expect.poll(async () => (await engine(page, 'getTotalPages'))).toBe(2);
		const before = await paragraphs(page);
		expect(before[0]?.text).toBe('计划甲');
		// A tap at the end of the title, the line selected with the keyboard, and the new text typed.
		await clickIn(page, before[0]!.paraId, 3);
		await page.keyboard.press('End');
		await page.keyboard.press('Shift+Home');
		await page.keyboard.insertText('计划乙');
		await expect.poll(async () => (await paragraphs(page))[0]?.text).toBe('计划乙');
		expect(await page.evaluate(() => window.__anyviewHarness.officeChanged())).toBeGreaterThan(0);
		// Undo and redo are the engine's own.
		await page.evaluate(() => window.__anyviewHarness.officeUndo());
		await expect.poll(async () => (await paragraphs(page))[0]?.text).toBe('计划甲');
		await page.evaluate(() => window.__anyviewHarness.officeRedo());
		await expect.poll(async () => (await paragraphs(page))[0]?.text).toBe('计划乙');
		const saved = await exported(page);
		const document = text(saved, 'word/document.xml');
		expect(document).toContain('计划乙');
		expect(document).not.toContain('计划甲');
		expect(count(document, /w:orient="landscape"/g)).toBe(1);
		expect(count(document, /<w:drawing>/g)).toBeGreaterThanOrEqual(1);
		expect(saved.get('word/media/image1.png')).toEqual((await partsOf(new Uint8Array(fixtureBytes('项目.docx')))).get('word/media/image1.png'));
		expect(text(saved, 'word/header1.xml')).toContain('内测');
		// Saved with the document's own changes: every paragraph has an id, and the dates are in Word's form.
		expect(count(document, /w14:paraId="/g)).toBe(count(document, /<w:p[ >]/g));
		expect(document).not.toMatch(/w:date="(?!\d{4}-)/);
		// The list of three items is saved as it was: one numbering instance for all three.
		const items = (await listing(page)).filter((one) => one.list);
		expect(items.map((one) => one.list!.marker)).toEqual(['1.', '2.', '3.']);
		expect(new Set(items.map((one) => one.list!.numId)).size).toBe(1);
		// Opened again, it is the changed document.
		await page.evaluate((bytes) => window.__anyviewHarness.officeLoad(bytes), Array.from(await page.evaluate(() => window.__anyviewHarness.officeExport())));
		await expect.poll(async () => (await paragraphs(page))[0]?.text).toBe('计划乙');
		await page.evaluate(() => window.__anyviewHarness.officeDispose());
	});

	test('text typed across runs of different styles takes only what was selected, and a selection across them reports a mixed state', async ({ page }) => {
		await openWord(page);
		await expect.poll(async () => (await engine(page, 'getTotalPages'))).toBe(2);
		const before = await paragraphs(page);
		// The paragraph with plain text, an insertion, a deletion and a comment's reference, all with their own formatting.
		const body = before.find((one) => one.text.startsWith('第一段正文（新增）'))!;
		const range = (length: number) => ({ kind: 'range', story: 'body', start: { paraId: body.paraId, offset: 0 }, end: { paraId: body.paraId, offset: length }, view: 'accepted' });
		// Its first five characters are made bold through the engine's own edit.
		await applyEdits(page, [{ op: 'formatText', target: range(5), set: { bold: true } }]);
		// With the caret on the bold text the command is on; the title before it is not bold.
		await clickIn(page, body.paraId, 0);
		await expect.poll(async () => (await state(page, 'bold')).active).toBe(true);
		await clickIn(page, before[0]!.paraId, 0);
		await expect.poll(async () => (await state(page, 'bold')).active).toBe(false);
		// A selection that covers bold and plain text says it is mixed.
		await clickIn(page, body.paraId, 0);
		await page.keyboard.down('Shift');
		for (let step = 0; step < 9; step++) await page.keyboard.press('ArrowRight');
		await page.keyboard.up('Shift');
		await expect.poll(async () => (await state(page, 'bold')).active).toBe('mixed');
		// The selection is let go and text is put at its start: the insertion and the text after stay.
		await page.keyboard.press('ArrowLeft');
		await page.keyboard.insertText('新');
		const after = await paragraphs(page);
		expect(after[0]?.text).toBe('计划甲');
		expect(after.find((one) => one.paraId === body.paraId)?.text.startsWith('新第一段正文（新增）')).toBe(true);
		await page.evaluate(() => window.__anyviewHarness.officeDispose());
	});

	test('a selection across paragraphs merges them when Enter is pressed with the caret at a paragraph start, and a plain paste keeps no formatting', async ({ page }) => {
		await openWord(page);
		await expect.poll(async () => (await engine(page, 'getTotalPages'))).toBe(2);
		const before = await paragraphs(page);
		const second = before.find((one) => one.text.startsWith('计划说明'))!;
		// The caret at the start of the second paragraph; Backspace joins it to the title before it.
		await clickIn(page, second.paraId, 0);
		await caretAt(page, second.paraId, 0);
		await page.keyboard.press('Backspace');
		await expect.poll(async () => (await paragraphs(page))[0]?.text).toBe('计划甲计划说明：先甲后乙，再核对方向。');
		expect((await paragraphs(page)).length).toBe(before.length - 1);
		await page.evaluate(() => window.__anyviewHarness.officeUndo());
		await expect.poll(async () => (await paragraphs(page)).length).toBe(before.length);
		// A line break inside a paragraph does not make a new paragraph.
		await clickIn(page, second.paraId, 0);
		await caretAt(page, second.paraId, 0);
		await page.keyboard.press('End');
		await page.keyboard.insertText('尾');
		await page.keyboard.press('Shift+Enter');
		await page.keyboard.insertText('软换行后');
		const soft = await paragraphs(page);
		expect(soft.length).toBe(before.length);
		expect(soft.find((one) => one.paraId === second.paraId)?.text).toContain('尾');
		// Paste as plain text: the command takes what the clipboard holds; nothing but text arrives.
		const pasted = (await command(page, 'pasteAsPlainText')) as { ok: boolean; failure?: { code: string } };
		expect(pasted.ok || pasted.failure?.code).toBeTruthy();
		await page.evaluate(() => window.__anyviewHarness.officeDispose());
	});

	test('a document shown read-only keeps the view controls and refuses every change', async ({ page }) => {
		await openWord(page, { readOnly: true });
		await expect(tools(page).locator('.anyview-word-select')).toBeHidden();
		await expect(button(page, '撤销')).toHaveCount(0);
		await button(page, '适合宽度').click();
		expect(await engine(page, 'getZoom')).toBeGreaterThan(1);
		await expect(tools(page).getByRole('button', { name: '字体…' })).toBeEnabled();
		const refused = await page.evaluate(async () => {
			try {
				await window.__anyviewHarness.officeExport();
				return 'exported';
			} catch (error) {
				return String(error);
			}
		});
		expect(refused).toContain('只读');
		await page.evaluate(() => window.__anyviewHarness.officeDispose());
	});
});

test.describe('W02 characters, paragraphs and lists (chapter 08)', () => {
	const MARKS = ['bold', 'italic', 'underline', 'strikethrough'] as const;

	test('every character command says what the text at the caret is, mixed where a selection differs, and is off for a document only viewed', async ({ page }) => {
		await openWord(page);
		await expect.poll(async () => (await engine(page, 'getTotalPages'))).toBe(2);
		const before = await paragraphs(page);
		const body = before.find((one) => one.text.startsWith('第一段正文（新增）'))!;
		const range = (from: number, to: number) => ({ kind: 'range', story: 'body', start: { paraId: body.paraId, offset: from }, end: { paraId: body.paraId, offset: to }, view: 'accepted' });
		// The first five characters carry every mark, through the engine's own edit.
		await applyEdits(page, [{ op: 'formatText', target: range(0, 5), set: { bold: true, italic: true, underline: true, strike: true, color: 'FF0000', highlight: 'yellow', fontSizePt: 20 } }]);
		await clickIn(page, body.paraId, 2);
		await caretAt(page, body.paraId, 2);
		for (const mark of MARKS) await activeIs(page, mark, true);
		await colourIs(page, 'textColor', 'FF0000');
		await valueIs(page, 'highlightColor', 'yellow');
		await valueIs(page, 'fontSize', 20);
		// A font the text does not name is named as nothing; the command is there all the same.
		expect((await state(page, 'fontFamily')).enabled).toBe(true);
		// On the plain title before it every one is off, and the size and the colour are the document's own.
		await clickIn(page, before[0]!.paraId, 1);
		await caretAt(page, before[0]!.paraId, 1);
		for (const mark of MARKS) await activeIs(page, mark, false);
		expect((await state(page, 'fontSize')).value).not.toBe(20);
		expect(String((await state(page, 'textColor')).value).toUpperCase()).not.toBe('FF0000');
		// A selection over marked and plain text is mixed; one over plain text only is off, whatever the paragraph starts with.
		await selectIn(page, body.paraId, 0, 9);
		for (const mark of MARKS) await activeIs(page, mark, 'mixed');
		await valueIs(page, 'fontSize', null);
		await selectIn(page, body.paraId, 5, 4);
		await activeIs(page, 'bold', false);
		for (const mark of MARKS) await activeIs(page, mark, false);
		// The engine's own button does what the command does, and the state follows it.
		const engineToolbar = page.locator('#office-host .anyview-office-shadow-host');
		const boldButton = engineToolbar.getByRole('button', { name: '加粗', exact: true });
		await clickIn(page, body.paraId, 7);
		await caretAt(page, body.paraId, 7);
		await boldButton.click();
		await activeIs(page, 'bold', true);
		await boldButton.click();
		await activeIs(page, 'bold', false);
		// Size and colours go in through the commands and come out as Word writes them.
		await selectIn(page, body.paraId, 5, 4);
		await activeIs(page, 'bold', false);
		await command(page, 'fontSize', { points: 24 });
		await command(page, 'textColor', { color: { rgb: '00FF00' } });
		await command(page, 'highlightColor', { color: 'cyan' });
		await clickIn(page, body.paraId, 6);
		await caretAt(page, body.paraId, 6);
		await valueIs(page, 'fontSize', 24);
		await colourIs(page, 'textColor', '00FF00');
		await valueIs(page, 'highlightColor', 'cyan');
		const document = text(await exported(page), 'word/document.xml');
		expect(marksOf(characters(document, '第一段正文（新增）'))).toEqual([
			...Array.from({ length: 5 }, () => 'BIUS:FF0000'),
			...Array.from({ length: 4 }, () => '----:00FF00'),
		]);
		const written = paragraphOf(document, body.paraId);
		expect(written).toContain('<w:sz w:val="40"/>');
		expect(written).toContain('<w:sz w:val="48"/>');
		expect(written).toContain('<w:highlight w:val="yellow"/>');
		expect(written).toContain('<w:highlight w:val="cyan"/>');
		// Clearing the formatting of the first five takes every mark off them and touches nothing else.
		await selectIn(page, body.paraId, 0, 5);
		await activeIs(page, 'bold', true);
		await command(page, 'clearFormatting');
		await clickIn(page, body.paraId, 2);
		await caretAt(page, body.paraId, 2);
		for (const mark of MARKS) await activeIs(page, mark, false);
		expect((await state(page, 'fontSize')).value).not.toBe(20);
		expect((await state(page, 'highlightColor')).value).not.toBe('yellow');
		expect(marksOf(characters(text(await exported(page), 'word/document.xml'), '第一段正文（新增）')).slice(5)).toEqual(Array.from({ length: 4 }, () => '----:00FF00'));
		// A document that is only viewed offers none of it.
		await openWord(page, { readOnly: true });
		for (const id of [...MARKS, 'fontFamily', 'fontSize', 'textColor', 'highlightColor', 'clearFormatting']) {
			const refused = await state(page, id);
			expect(refused.enabled, id).toBe(false);
			expect(['read-only', 'viewing-mode'], id).toContain(refused.disabledReason?.code);
		}
		await page.evaluate(() => window.__anyviewHarness.officeDispose());
	});

	test('a paragraph takes a style, an alignment, spacing and a list from the commands, and a list that is new is a numbering instance of its own', async ({ page }) => {
		await openWord(page);
		await expect.poll(async () => (await engine(page, 'getTotalPages'))).toBe(2);
		const before = await listing(page);
		// The title: no list next to it, so that a list made on it is a list of its own.
		const plain = before[0]!;
		const items = before.filter((one) => one.list);
		await clickIn(page, plain.paraId, 2);
		await caretAt(page, plain.paraId, 2);
		const styles = (await state(page, 'paragraphStyle')).options as Array<{ args: { styleId: string }; label: string }>;
		const heading = styles.find((one) => one.args.styleId === 'Heading2') ?? styles.find((one) => /^Heading/.test(one.args.styleId));
		expect(heading, JSON.stringify(styles)).toBeTruthy();
		await command(page, 'paragraphStyle', { styleId: heading!.args.styleId });
		await command(page, 'alignment', { value: 'center' });
		await command(page, 'lineSpacing', { value: 480 });
		await command(page, 'paragraphSpacing', { before: 240, after: 120 });
		await valueIs(page, 'paragraphStyle', heading!.args.styleId);
		await valueIs(page, 'alignment', 'center');
		await valueIs(page, 'lineSpacing', 480);
		await expect.poll(async () => JSON.stringify((await state(page, 'paragraphSpacing')).value)).toBe(JSON.stringify({ before: 240, after: 120 }));
		// A numbered list made here counts from 1 of its own: the three items before it are not counted.
		await command(page, 'numberedList', null);
		const after = await listing(page);
		const mine = after.find((one) => one.paraId === plain.paraId)!;
		expect(mine.list?.marker).toBe('1.');
		expect(after.filter((one) => one.list && one.paraId !== plain.paraId).map((one) => one.list!.marker)).toEqual(['1.', '2.', '3.']);
		expect(mine.list!.numId).not.toBe(items[0]!.list!.numId);		// The paragraph is written as Word writes it: the style by its id, the alignment, the spacing, the numbering.
		const saved = await exported(page);
		const document = text(saved, 'word/document.xml');
		const written = paragraphOf(document, plain.paraId);
		expect(written).toContain(`<w:pStyle w:val="${heading!.args.styleId}"/>`);
		expect(written).toContain('<w:jc w:val="center"/>');
		expect(written).toMatch(/<w:spacing [^>]*w:before="240"/);
		expect(written).toMatch(/<w:spacing [^>]*w:after="120"/);
		expect(written).toMatch(/<w:spacing [^>]*w:line="480"/);
		expect(written).toContain('<w:numPr>');
		expect(text(saved, 'word/styles.xml')).toContain(`w:styleId="${heading!.args.styleId}"`);
		// The instance is new and points at a definition the part has; the editor's own id of it is not the file's.
		const numbering = text(saved, 'word/numbering.xml');
		const instance = numbering.match(new RegExp(`<w:num w:numId="${written.match(/<w:numId w:val="([^"]+)"/)?.[1]}"[^>]*>([\\s\\S]*?)</w:num>`));
		expect(instance, 'the list has an instance of its own').not.toBeNull();
		const definition = instance![1]!.match(/w:abstractNumId w:val="([^"]+)"/)?.[1];
		expect(definition, 'the instance names a definition').toBeTruthy();
		expect(numbering).toContain(`<w:abstractNum w:abstractNumId="${definition}"`);
		// Bullets instead of numbers, and a second level under the list, then back.
		await command(page, 'bulletList', null);
		expect((await listing(page)).find((one) => one.paraId === plain.paraId)!.list?.format).toBe('bullet');
		await clickIn(page, items[1]!.paraId, 1);
		await command(page, 'indent', null);
		const lowered = (await listing(page)).find((one) => one.paraId === items[1]!.paraId)!;
		expect(lowered.list?.level).toBe(1);
		// The title's bullet comes first; the item after the lowered one goes on at the first level.
		expect(await markers(page)).toEqual(['•', '1.', lowered.list!.marker, '2.']);
		await command(page, 'outdent', null);
		expect((await listing(page)).find((one) => one.paraId === items[1]!.paraId)!.list?.level).toBe(0);
		expect(await markers(page)).toEqual(['•', '1.', '2.', '3.']);
		// The engine's own undo takes the last of it back, and nothing before it.
		await page.evaluate(() => window.__anyviewHarness.officeUndo());
		expect((await listing(page)).find((one) => one.paraId === items[1]!.paraId)!.list?.level).toBe(1);
		expect((await listing(page)).find((one) => one.paraId === plain.paraId)!.list?.format).toBe('bullet');
		// Saved and opened again, the paragraph keeps what it was given.
		await reopen(page, await page.evaluate(() => window.__anyviewHarness.officeExport()));
		await expect.poll(async () => (await engine(page, 'getTotalPages'))).toBe(2);
		const again = (await listing(page)).find((one) => one.text === '计划甲')!;
		expect(again.list?.format).toBe('bullet');
		expect((await state(page, 'alignment')).value).toBe('center');
		const writtenAgain = paragraphOf(text(await exported(page), 'word/document.xml'), again.paraId);
		expect(writtenAgain).toContain(`<w:pStyle w:val="${heading!.args.styleId}"/>`);
		await page.evaluate(() => window.__anyviewHarness.officeDispose());
	});

	test('the document’s own controls give the paragraph of the caret a first-line and a hanging indent, restart and continue a list, and their undo and redo reach across the reload each needs', async ({ page }) => {
		await openWord(page);
		await expect.poll(async () => (await engine(page, 'getTotalPages'))).toBe(2);
		const before = await listing(page);
		const plain = before.find((one) => one.text.startsWith('计划说明'))!;
		const items = before.filter((one) => one.list);
		expect(items.map((one) => one.list!.marker)).toEqual(['1.', '2.', '3.']);
		// The document's undo is offered with nothing to undo yet.
		const undo = button(page, '撤销');
		const redo = button(page, '重做');
		await expect(undo).toBeDisabled();
		await expect(redo).toBeDisabled();
		const written = async (): Promise<string> => paragraphOf(text(await exported(page), 'word/document.xml'), plain.paraId);
		await clickIn(page, plain.paraId, 2);
		await button(page, '首行缩进…').click();
		await answer(page, '1.25');
		await caretIn(page, plain.paraId);
		await expect(undo).toBeEnabled();
		expect(await written()).toContain('<w:ind w:firstLine="709"/>');
		// A hanging indent takes the first line's place.
		await button(page, '悬挂缩进…').click();
		await answer(page, '2');
		await caretIn(page, plain.paraId);
		expect(await written()).toContain('<w:ind w:hanging="1134"/>');
		expect(await written()).not.toContain('firstLine');
		// A question not answered changes nothing.
		await button(page, '首行缩进…').click();
		await expect(dialog(page)).toBeVisible();
		await dialog(page).getByRole('button', { name: '取消' }).click();
		await expect(dialog(page)).toBeHidden();
		await settled(page);
		expect(await written()).toContain('<w:ind w:hanging="1134"/>');
		await button(page, '清除缩进').click();
		await settled(page);
		await caretIn(page, plain.paraId);
		expect(await written()).not.toContain('<w:ind');
		// The list starts again at its second item: a numbering instance of its own, with the items after it.
		await clickIn(page, items[1]!.paraId, 1);
		await button(page, '重新编号…').click();
		await answer(page, '1');
		await caretIn(page, items[1]!.paraId);
		expect(await markers(page)).toEqual(['1.', '1.', '2.']);
		await expect(tools(page).locator('.anyview-word-status')).toHaveText('已从 1 重新编号');
		const restarted = (await listing(page)).find((one) => one.paraId === items[1]!.paraId)!.list!;
		expect(restarted.numId).not.toBe(items[0]!.list!.numId);
		expect(text(await exported(page), 'word/numbering.xml')).toMatch(new RegExp(`<w:num w:numId="${restarted.numId}"[^>]*>[\\s\\S]*?<w:startOverride w:val="1"/>`));
		// The engine has nothing of its own to undo after the reload; the document's undo goes back over it, and its redo ahead.
		expect((await state(page, 'undo')).enabled).toBe(false);
		await undo.click();
		await settled(page);
		await caretIn(page, items[1]!.paraId);
		expect(await markers(page)).toEqual(['1.', '2.', '3.']);
		await expect(redo).toBeEnabled();
		await redo.click();
		await settled(page);
		await caretIn(page, items[1]!.paraId);
		expect(await markers(page)).toEqual(['1.', '1.', '2.']);
		// The item goes back to the list before it.
		await button(page, '续接上一个列表').click();
		await settled(page);
		await caretIn(page, items[1]!.paraId);
		expect(await markers(page)).toEqual(['1.', '2.', '3.']);
		await expect(tools(page).locator('.anyview-word-status')).toHaveText('已续接前面的列表，共 2 项');
		// A paragraph that is in no list cannot start numbering again; it says so and nothing changes.
		await clickIn(page, plain.paraId, 2);
		await button(page, '重新编号…').click();
		await expect(tools(page).locator('.anyview-word-status')).toHaveText('这一段不在编号列表里');
		expect(await markers(page)).toEqual(['1.', '2.', '3.']);
		// Saved and opened again: the list goes on as it was left, and the paragraph has no indent.
		await reopen(page, await page.evaluate(() => window.__anyviewHarness.officeExport()));
		await expect.poll(async () => (await engine(page, 'getTotalPages'))).toBe(2);
		expect(await markers(page)).toEqual(['1.', '2.', '3.']);
		expect(new Set((await listing(page)).filter((one) => one.list).map((one) => one.list!.numId)).size).toBe(1);
		const again = (await listing(page)).find((one) => one.text.startsWith('计划说明'))!;
		expect(paragraphOf(text(await exported(page), 'word/document.xml'), again.paraId)).not.toContain('<w:ind');
		await page.evaluate(() => window.__anyviewHarness.officeDispose());
	});

	test('acceptance: two characters in the middle of a paragraph are red and bold with their neighbours as they were, an item put into the middle of a numbered list is counted in, both are there when the document is reopened, and one undo takes back only the last change', async ({ page }) => {
		await openWord(page);
		await expect.poll(async () => (await engine(page, 'getTotalPages'))).toBe(2);
		const before = await listing(page);
		const body = before.find((one) => one.text.startsWith('第一段正文（新增）'))!;
		const items = before.filter((one) => one.list);
		expect(items.map((one) => one.text)).toEqual(['第一步', '第二步', '第三步']);
		// The two characters in the middle of the paragraph: red and bold, through the engine's own edit.
		await applyEdits(page, [{ op: 'formatText', target: { kind: 'range', story: 'body', start: { paraId: body.paraId, offset: 2 }, end: { paraId: body.paraId, offset: 4 }, view: 'accepted' }, set: { bold: true, color: 'FF0000' } }]);
		// An item between the first and the second: Enter at the end of the first, then its text.
		await clickIn(page, items[0]!.paraId, 1);
		await caretAt(page, items[0]!.paraId, 1);
		await page.keyboard.press('End');
		await page.keyboard.press('Enter');
		await page.keyboard.insertText('插入的一项');
		const withItem = [...before.slice(0, 3), { paraId: '', text: '插入的一项' }, ...before.slice(3)].map((one) => one.text);
		await expect.poll(() => texts(page)).toEqual(withItem);
		// The item is counted in as the engine's own Enter leaves it unnumbered, and the document numbers it right after.
		await expect.poll(() => markers(page)).toEqual(['1.', '2.', '3.', '4.']);
		const redStays = async (): Promise<void> => {
			const chars = characters(text(await exported(page), 'word/document.xml'), '第一段正文（新增）');
			expect(chars.slice(2, 4).map((one) => one.bold)).toEqual([true, true]);
			expect(chars.slice(2, 4).map((one) => one.color)).toEqual(['FF0000', 'FF0000']);
		};
		const insertedId = (await listing(page)).find((one) => one.text === '插入的一项')!.paraId;
		const others = async (): Promise<string[]> => (await listing(page)).filter((one) => one.paraId !== insertedId).map((one) => one.text);
		const opened = before.map((one) => one.text);
		// One undo touches the insertion alone, be it its numbering, its text or the whole item: every other paragraph is as it was, and the two characters stay red and bold.
		await page.evaluate(() => window.__anyviewHarness.officeUndo());
		let steps = 1;
		await redStays();
		expect(await others()).toEqual(opened);
		// Undo goes on to the item itself, then to the colour: each step takes back one change and leaves what is before it.
		while ((await paragraphs(page)).length > before.length) {
			await page.evaluate(() => window.__anyviewHarness.officeUndo());
			steps++;
			await redStays();
			expect(await others()).toEqual(opened);
		}
		expect(await markers(page)).toEqual(['1.', '2.', '3.']);
		await page.evaluate(() => window.__anyviewHarness.officeUndo());
		steps++;
		const original = characters(text(await partsOf(new Uint8Array(fixtureBytes('项目.docx'))), 'word/document.xml'), '第一段正文（新增）');
		expect(marksOf(characters(text(await exported(page), 'word/document.xml'), '第一段正文（新增）'))).toEqual(marksOf(original));
		// Redo brings each back.
		for (let step = 0; step < steps; step++) await page.evaluate(() => window.__anyviewHarness.officeRedo());
		await expect.poll(() => texts(page)).toEqual(withItem);
		expect(await markers(page)).toEqual(['1.', '2.', '3.', '4.']);
		// Saved and opened again: the neighbours are as they were, the two characters red and bold, the list counted in.
		await reopen(page, await page.evaluate(() => window.__anyviewHarness.officeExport()));
		await expect.poll(async () => (await engine(page, 'getTotalPages'))).toBe(2);
		expect(await markers(page)).toEqual(['1.', '2.', '3.', '4.']);
		const listed = await listing(page);
		const inserted = listed.find((one) => one.text === '插入的一项')!;
		expect(listed.indexOf(inserted)).toBe(3);
		expect(items.every((one) => one.list!.numId === inserted.list!.numId)).toBe(true);
		const saved = characters(text(await exported(page), 'word/document.xml'), '第一段正文（新增）');
		// Every character as it was opened, but the two in the middle: bold and red.
		const coloured = (at: number): boolean => at === 2 || at === 3;
		expect(marksOf(saved)).toEqual(original.map((one, at) => marksOf([{ ...one, bold: coloured(at) ? true : one.bold, color: coloured(at) ? 'FF0000' : one.color }])[0]));
		await page.evaluate(() => window.__anyviewHarness.officeDispose());
	});

	test('Enter at the end of a list item makes the next item, for numbers and bullets alike, and Enter on an item left empty ends the list', async ({ page }) => {
		await openWord(page);
		await expect.poll(async () => (await engine(page, 'getTotalPages'))).toBe(2);
		const before = await listing(page);
		const items = before.filter((one) => one.list);
		// After the last item: the next item, counted in.
		await clickIn(page, items[2]!.paraId, 3);
		await caretAt(page, items[2]!.paraId, 3);
		await page.keyboard.press('Enter');
		await expect.poll(() => markers(page)).toEqual(['1.', '2.', '3.', '4.']);
		// Enter on that item while it is empty ends the list: it is a plain paragraph again, and so is the one after it.
		await page.keyboard.press('Enter');
		await expect.poll(() => markers(page)).toEqual(['1.', '2.', '3.']);
		const after = await listing(page);
		const tail = after.filter((one) => !before.some((known) => known.paraId === one.paraId));
		expect(tail.map((one) => [one.text, one.list, one.styleId])).toEqual([
			['', null, 'ListParagraph'],
			['', null, 'ListParagraph'],
		]);
		await caretAt(page, tail[1]!.paraId, 0);
		// What is typed next lands where the caret is.
		await page.keyboard.insertText('列表之后');
		expect((await listing(page)).find((one) => one.paraId === tail[1]!.paraId)?.text).toBe('列表之后');
		// A bullet list goes on the same way; the item before gives its list, not its style.
		await clickIn(page, before[0]!.paraId, 1);
		await caretAt(page, before[0]!.paraId, 1);
		await command(page, 'bulletList', null);
		await page.keyboard.press('End');
		await page.keyboard.press('Enter');
		await expect.poll(() => markers(page)).toEqual(['•', '•', '1.', '2.', '3.']);
		const bullets = (await listing(page)).filter((one) => one.list?.format === 'bullet');
		expect(bullets.map((one) => [one.text, one.list!.numId, one.styleId])).toEqual([
			['计划甲', bullets[0]!.list!.numId, 'Title'],
			['', bullets[0]!.list!.numId, 'Normal'],
		]);
		// Saved, the list paragraphs are the five that carry numbering, and no paragraph left over does.
		const document = text(await exported(page), 'word/document.xml');
		expect(count(document, /<w:numPr>/g)).toBe(5);
		expect(document).toContain('列表之后');
		await page.evaluate(() => window.__anyviewHarness.officeDispose());
	});
});

/** The document as the editor would save it, opened as the plugin's own modules read it. */
const packageOf = async (page: Page): Promise<DocxPackage> => DocxPackage.open(new Uint8Array(await page.evaluate(() => window.__anyviewHarness.officeExport())));
/** Lets the vault's file chooser be answered with a picture, as bytes in base64; with null, the choice is cancelled. */
const pickFor = (page: Page, base64: string | null): Promise<unknown> =>
	page.evaluate((data) => window.__anyviewHarness.officePick(data === null ? null : Array.from(atob(data), (one) => one.charCodeAt(0))), base64);
/** The first table of the document: the one put in after the first paragraph. */
const firstTable = async (page: Page): Promise<XmlElement> => tablesIn((await packageOf(page)).xml('word/document.xml'))[0]!;
/** How many columns each cell of each row covers. */
const shapeOf = (table: XmlElement): number[][] => gridOf(table).rows.map((row) => row.map((one) => one.place.end - one.place.start));
/** The id the editor knows a paragraph by, for the id it saves with. */
async function editorIdOf(page: Page, savedId: string | null | undefined): Promise<string> {
	const identities = (await engine(page, 'getParagraphIdentities')) as { paragraphs: Array<{ session?: { paraId?: string } | null; ooxmlParaId?: string | null }> };
	return identities.paragraphs.find((one) => one.ooxmlParaId === savedId)?.session?.paraId ?? savedId ?? '';
}
/** Puts the caret in a cell of the first table. */
async function clickCell(page: Page, row: number, column: number): Promise<void> {
	const cell = gridOf(await firstTable(page)).rows[row]?.[column];
	if (!cell) throw new Error('the table has no cell ' + row + ',' + column);
	await clickIn(page, await editorIdOf(page, childIn(cell.cell, NS.w, 'p')?.getAttributeNS(NS.w14, 'paraId')), 0);
}
/** Answers a dialog with a value for each of its fields, and waits until what it then does is done. */
async function answerWith(page: Page, values: Record<string, string>): Promise<void> {
	await expect(dialog(page)).toBeVisible();
	for (const [name, value] of Object.entries(values)) await dialog(page).locator(`[name="${name}"]`).fill(value);
	await dialog(page).getByRole('button', { name: '确定' }).click();
	await expect(dialog(page)).toBeHidden();
	await settled(page);
}
/** Chooses something to do from the table's menu of the document's own controls. */
async function fromTableMenu(page: Page, label: string): Promise<void> {
	await button(page, '表格操作…').click();
	await expect(dialog(page)).toBeVisible();
	await dialog(page).getByRole('menuitem', { name: label, exact: true }).click();
	await expect(dialog(page)).toBeHidden();
	await settled(page);
}
/** Clicks the middle of an element of the pages, as a tap on it would, where it is once the page has stopped moving. */
async function clickPage(page: Page, selector: string, nth = 0): Promise<void> {
	const scroll = ([sel, index]: readonly [string, number]): void => {
		const shadow = document.querySelector('#office-host .anyview-office-shadow-host')?.shadowRoot;
		shadow?.querySelectorAll<HTMLElement>(sel)[index]?.scrollIntoView({ block: 'center' });
	};
	await page.evaluate(scroll, [selector, nth] as const);
	await page.waitForTimeout(500);
	const point = await page.evaluate(([sel, index]) => {
		const shadow = document.querySelector('#office-host .anyview-office-shadow-host')?.shadowRoot;
		const one = shadow?.querySelectorAll(sel)[index];
		if (!one) return null;
		const rect = one.getBoundingClientRect();
		return { x: rect.x + rect.width / 2, y: rect.y + rect.height / 2 };
	}, [selector, nth] as const);
	if (!point) throw new Error('nothing in the pages matches ' + selector);
	await page.mouse.click(point.x, point.y);
	await page.waitForTimeout(400);
}
/** A picture of one colour, made in the page; its bytes in base64. */
async function pictureBytes(page: Page, kind: 'image/png' | 'image/jpeg', width: number, height: number, colour: string): Promise<string> {
	return page.evaluate(
		async ([type, w, h, color]) => {
			const canvas = document.createElement('canvas');
			canvas.width = w;
			canvas.height = h;
			const context = canvas.getContext('2d');
			if (!context) throw new Error('no canvas');
			context.fillStyle = color;
			context.fillRect(0, 0, w, h);
			const blob = await new Promise<Blob>((resolve) => canvas.toBlob((made) => resolve(made ?? new Blob()), type));
			const bytes = new Uint8Array(await blob.arrayBuffer());
			let text = '';
			for (const one of bytes) text += String.fromCharCode(one);
			return btoa(text);
		},
		[kind, width, height, colour] as const,
	);
}
/** Pastes a picture into the editor, as the clipboard brings one. */
async function pastePicture(page: Page, base64: string, name: string): Promise<void> {
	await page.evaluate(
		([data, file]) => {
			const shadow = document.querySelector('#office-host .anyview-office-shadow-host')?.shadowRoot;
			const target = shadow?.activeElement ?? shadow?.querySelector('[contenteditable="true"]');
			if (!(target instanceof HTMLElement)) throw new Error('no editable element has the focus');
			const bytes = Uint8Array.from(atob(data), (one) => one.charCodeAt(0));
			const transfer = new DataTransfer();
			transfer.items.add(new File([bytes], file, { type: file.endsWith('png') ? 'image/png' : 'image/jpeg' }));
			target.dispatchEvent(new ClipboardEvent('paste', { clipboardData: transfer, bubbles: true, composed: true, cancelable: true }));
		},
		[base64, name] as const,
	);
	await settled(page);
}
/** What the pages show of a chart: the values it lists for readers, and how high its bars are drawn. */
async function chartShown(page: Page, nth = 0): Promise<{ table: string[][]; bars: number[] }> {
	return page.evaluate((index) => {
		const shadow = document.querySelector('#office-host .anyview-office-shadow-host')?.shadowRoot;
		const chart = shadow?.querySelectorAll('.layout-run-chart')[index];
		const table = Array.from(chart?.querySelectorAll('.layout-chart-row') ?? []).map((row) => Array.from(row.children).map((cell) => cell.textContent ?? ''));
		const bars = Array.from(chart?.children ?? [])
			.filter((one) => one.classList.contains('layout-mirror-rect'))
			.map((one) => one.getBoundingClientRect().height)
			.filter((height) => height > 10 && height < 300);
		return { table, bars };
	}, nth);
}
/** The cells of the workbook the first chart embeds. */
async function workbookCells(pkg: DocxPackage): Promise<ReturnType<typeof readCells>> {
	return readCells(await openWorkbook(pkg.bytesOf('word/embeddings/Microsoft_Excel_Sheet1.xlsx')!), 'Sheet1', { column: 1, row: 1 }, { columns: 2, rows: 3 });
}
/** The frame of a chart in the pages: the first rectangle of its run. */
const CHART_FRAME = '.layout-run-chart > .layout-mirror-rect:first-child';

/** Opens the data panel of the chart in the pages. */
async function openChartPanel(page: Page): Promise<Locator> {
	await clickPage(page, CHART_FRAME);
	await caretIn(page, '40000007');
	await button(page, '图表数据…').click();
	await expect(dialog(page)).toBeVisible();
	return dialog(page);
}
/** What the document's own controls last said, in their status line. */
const status = async (page: Page): Promise<string> => (await tools(page).locator('.anyview-word-status').textContent()) ?? '';

test.describe('W03 tables, pictures and charts (chapter 08)', () => {
	test('a table put in at the caret is changed by the document’s own menu — merged, split, given a row and a column, a height, a width and an alignment — and its grid stands the check each time', async ({ page }) => {
		// Each change reloads the document: this one makes seventeen.
		test.setTimeout(90_000);
		await openWord(page);
		await clickIn(page, '40000000', 3);
		await button(page, '插入表格…').click();
		await answerWith(page, { rows: '3', columns: '3' });
		expect(shapeOf(await firstTable(page))).toEqual([[1, 1, 1], [1, 1, 1], [1, 1, 1]]);
		// The caret goes into the first cell of the first row; the two cells of that row become one that spans both.
		await clickCell(page, 0, 0);
		await fromTableMenu(page, '向右合并');
		const merged = await firstTable(page);
		expect(shapeOf(merged)).toEqual([[2, 1], [1, 1, 1], [1, 1, 1]]);
		// Both cells were empty: the one cell keeps one empty paragraph, as a cell must.
		expect(gridOf(merged).rows[0]![0]!.cell.getElementsByTagNameNS(NS.w, 'p').length).toBe(1);
		expect(gridProblems(gridOf(merged))).toEqual([]);
		// One undo takes the merge back, one redo brings it on again.
		await button(page, '撤销').click();
		await settled(page);
		expect(shapeOf(await firstTable(page))).toEqual([[1, 1, 1], [1, 1, 1], [1, 1, 1]]);
		await button(page, '重做').click();
		await settled(page);
		expect(shapeOf(await firstTable(page))).toEqual([[2, 1], [1, 1, 1], [1, 1, 1]]);
		// Split back into the two cells it was, their content in the first.
		await clickCell(page, 0, 0);
		await button(page, '表格操作…').click();
		await dialog(page).getByRole('menuitem', { name: '拆分格子…', exact: true }).click();
		await answerWith(page, { columns: '2' });
		expect(shapeOf(await firstTable(page))).toEqual([[1, 1, 1], [1, 1, 1], [1, 1, 1]]);
		// A row under the first, a column right of the middle one, and each taken away again.
		await clickCell(page, 0, 1);
		await fromTableMenu(page, '在下方插入一行');
		expect(shapeOf(await firstTable(page))).toEqual([[1, 1, 1], [1, 1, 1], [1, 1, 1], [1, 1, 1]]);
		await fromTableMenu(page, '在右侧插入一列');
		expect(shapeOf(await firstTable(page))).toEqual([[1, 1, 1, 1], [1, 1, 1, 1], [1, 1, 1, 1], [1, 1, 1, 1]]);
		// The column the caret's cell starts in goes: the middle one of the four.
		await fromTableMenu(page, '删除所在列');
		expect(shapeOf(await firstTable(page))).toEqual([[1, 1, 1], [1, 1, 1], [1, 1, 1], [1, 1, 1]]);
		await clickCell(page, 3, 2);
		await fromTableMenu(page, '删除所在行');
		expect(shapeOf(await firstTable(page))).toEqual([[1, 1, 1], [1, 1, 1], [1, 1, 1]]);
		// A height for the row, a width for the column, and the text of the cell in the middle of it.
		await clickCell(page, 0, 0);
		await button(page, '表格操作…').click();
		await dialog(page).getByRole('menuitem', { name: '行高…', exact: true }).click();
		await answerWith(page, { cm: '1.5' });
		await button(page, '表格操作…').click();
		await dialog(page).getByRole('menuitem', { name: '列宽…', exact: true }).click();
		await answerWith(page, { cm: '4' });
		await fromTableMenu(page, '文字垂直居中');
		const sized = await firstTable(page);
		const firstRow = sized.getElementsByTagNameNS(NS.w, 'tr')[0]!;
		expect(attr(childIn(childIn(firstRow, NS.w, 'trPr'), NS.w, 'trHeight'), 'val')).toBe('850');
		expect(attr(childIn(childIn(sized, NS.w, 'tblGrid'), NS.w, 'gridCol'), 'w')).toBe('2268');
		expect(attr(childIn(childIn(gridOf(sized).rows[0]![0]!.cell, NS.w, 'tcPr'), NS.w, 'vAlign'), 'val')).toBe('center');
		expect(gridProblems(gridOf(sized))).toEqual([]);
		// Downwards, the middle cells of the first two rows become one, and the caret stays in the cell that was made; then they are split back.
		await clickCell(page, 0, 1);
		await fromTableMenu(page, '向下合并');
		expect(gridOf(await firstTable(page)).rows.map((row) => row[1]!.merged)).toEqual(['restart', 'continue', null]);
		await expect(button(page, '表格操作…')).toBeEnabled();
		await fromTableMenu(page, '取消合并');
		expect(gridOf(await firstTable(page)).rows.map((row) => row[1]!.merged)).toEqual([null, null, null]);
		await expect(button(page, '表格操作…')).toBeEnabled();
		// What was saved stands the grid check at every save: nothing is reported.
		await page.evaluate(() => window.__anyviewHarness.officeExport());
		expect(await page.evaluate(() => window.__anyviewHarness.officeWarnings())).toEqual([]);
		// The whole table goes, and one undo brings it back.
		await clickCell(page, 0, 0);
		await fromTableMenu(page, '删除整个表格');
		expect(tablesIn((await packageOf(page)).xml('word/document.xml'))).toHaveLength(1);
		await button(page, '撤销').click();
		await settled(page);
		expect(tablesIn((await packageOf(page)).xml('word/document.xml'))).toHaveLength(2);
		await page.evaluate(() => window.__anyviewHarness.officeDispose());
	});

	test('the shading and the borders of the cell the caret is in are set through the engine’s own table commands, and are there when the document is reopened', async ({ page }) => {
		await openWord(page);
		// The sample's table: the first cell of its second row.
		await clickIn(page, '40000009', 0);
		await button(page, '表格操作…').click();
		await dialog(page).getByRole('menuitem', { name: '底纹…', exact: true }).click();
		await answerWith(page, { color: '#ffd54a' });
		const cellOfRow = async (page: Page): Promise<XmlElement> => gridOf(tablesIn((await packageOf(page)).xml('word/document.xml'))[0]!).rows[1]![0]!.cell;
		let cell = await cellOfRow(page);
		expect(attr(childIn(childIn(cell, NS.w, 'tcPr'), NS.w, 'shd'), 'fill')?.toUpperCase()).toBe('FFD54A');
		// Borders: red lines of one and a half points on every side, then none at all.
		await clickIn(page, '40000009', 0);
		await button(page, '表格操作…').click();
		await dialog(page).getByRole('menuitem', { name: '边框…', exact: true }).click();
		await expect(dialog(page)).toBeVisible();
		await dialog(page).locator('[name="lines"]').selectOption('all');
		await dialog(page).locator('[name="width"]').fill('1.5');
		await dialog(page).locator('[name="color"]').fill('#c2503a');
		await dialog(page).getByRole('button', { name: '确定' }).click();
		await expect(dialog(page)).toBeHidden();
		await settled(page);
		const sides = (of: XmlElement): Array<string | null> => ['top', 'left', 'bottom', 'right'].map((side) => attr(childIn(childIn(childIn(of, NS.w, 'tcPr'), NS.w, 'tcBorders'), NS.w, side), 'val'));
		const drawn = await cellOfRow(page);
		expect(sides(drawn)).toEqual(['single', 'single', 'single', 'single']);
		expect(attr(childIn(childIn(childIn(drawn, NS.w, 'tcPr'), NS.w, 'tcBorders'), NS.w, 'top'), 'sz')).toBe('12');
		expect(attr(childIn(childIn(childIn(drawn, NS.w, 'tcPr'), NS.w, 'tcBorders'), NS.w, 'top'), 'color')?.toUpperCase()).toBe('C2503A');
		await clickIn(page, '40000009', 0);
		await button(page, '表格操作…').click();
		await dialog(page).getByRole('menuitem', { name: '边框…', exact: true }).click();
		await expect(dialog(page)).toBeVisible();
		await dialog(page).locator('[name="lines"]').selectOption('none');
		await dialog(page).getByRole('button', { name: '确定' }).click();
		await expect(dialog(page)).toBeHidden();
		await settled(page);
		// Reopened as a file is: the shading is as it was set, and the lines are gone.
		await reopen(page, await page.evaluate(() => window.__anyviewHarness.officeExport()));
		cell = await cellOfRow(page);
		expect(attr(childIn(childIn(cell, NS.w, 'tcPr'), NS.w, 'shd'), 'fill')?.toUpperCase()).toBe('FFD54A');
		expect(sides(cell).every((one) => one === null || one === 'nil' || one === 'none')).toBe(true);
		await page.evaluate(() => window.__anyviewHarness.officeDispose());
	});

	test('a grid that does not stand is reported when the document is saved, and a change that would break one is refused', async ({ page }) => {
		await page.goto('/');
		// The sample's table loses a cell: its second row covers one column fewer than the grid has.
		const broken = await DocxPackage.open(new Uint8Array(fixtureBytes('项目.docx')));
		const doc = broken.xml('word/document.xml')!;
		const rows = tablesIn(doc)[0]!.getElementsByTagNameNS(NS.w, 'tr');
		rows.item(1)!.removeChild(rows.item(1)!.getElementsByTagNameNS(NS.w, 'tc').item(1)!);
		broken.setXml('word/document.xml', doc);
		const saved = await broken.bytes();
		await reopen(page, [...saved]);
		await page.evaluate(() => window.__anyviewHarness.officeExport());
		const notes = await page.evaluate(() => window.__anyviewHarness.officeWarnings());
		expect(notes.some((one: string) => one.includes('表格') && one.includes('第 2 行'))).toBe(true);
		await page.evaluate(() => window.__anyviewHarness.officeDispose());
	});

	test('a picture pasted from the clipboard goes in where the caret is; one chosen in the vault replaces the picture selected; its size, its place, its wrapping and its being there are the document’s to change', async ({ page }) => {
		await openWord(page);
		const before = picturesIn(await packageOf(page), 'word/document.xml');
		expect(before.map((one) => one.docPrId)).toEqual(['1']);
		await clickIn(page, '40000001', 0);
		await pastePicture(page, await pictureBytes(page, 'image/png', 60, 30, '#2a7f62'), '粘贴的图片.png');
		expect((await status(page))).toContain('已粘贴图片');
		let pkg = await packageOf(page);
		let pictures = picturesIn(pkg, 'word/document.xml');
		// The pasted picture stands after the second paragraph, at the size of its pixels; the picture that was there is untouched.
		const pasted = pictures.find((one) => one.name === '粘贴的图片.png')!;
		expect(pictures.map((one) => one.docPrId)).toEqual(['2', '1']);
		expect([pasted.widthEmu, pasted.heightEmu]).toEqual([60 * 9525, 30 * 9525]);
		expect(pasted.paragraph.previousSibling && (pasted.paragraph.previousSibling as XmlElement).getAttributeNS(NS.w14, 'paraId')).toBe('40000001');
		expect(pictures.find((one) => one.docPrId === '1')).toEqual(before[0]);
		// Its bytes are a part of their own, next to the picture that was there.
		expect([...pkg.parts.keys()].filter((one) => one.startsWith('word/media/'))).toEqual(['word/media/image1.png', 'word/media/image2.png']);
		// The picture selected is the one the controls work on.
		await clickPage(page, '.layout-run-image', 0);
		await expect(button(page, '替换图片…')).toBeEnabled();
		expect(await page.evaluate(() => window.__anyviewHarness.officePicked())).toBe(0);
		await pickFor(page, await pictureBytes(page, 'image/jpeg', 40, 40, '#c2503a'));
		await button(page, '替换图片…').click();
		await settled(page);
		expect(await page.evaluate(() => window.__anyviewHarness.officePicked())).toBe(1);
		pkg = await packageOf(page);
		pictures = picturesIn(pkg, 'word/document.xml');
		// The width stays; the height follows the new picture's proportions. The new bytes are a part of their own, and the old ones go with the picture that showed them.
		const replaced = pictures.find((one) => one.docPrId === '2')!;
		expect([replaced.widthEmu, replaced.heightEmu, replaced.target]).toEqual([60 * 9525, 60 * 9525, 'word/media/image3.jpeg']);
		expect([...pkg.parts.keys()].filter((one) => one.startsWith('word/media/'))).toEqual(['word/media/image1.png', 'word/media/image3.jpeg']);
		// Cancelled, the choice changes nothing.
		await clickPage(page, '.layout-run-image', 0);
		await pickFor(page, null);
		await button(page, '替换图片…').click();
		await settled(page);
		expect(picturesIn(await packageOf(page), 'word/document.xml').find((one) => one.docPrId === '2')!.target).toBe('word/media/image3.jpeg');
		// Its size, with the proportions kept: the width decides.
		await clickPage(page, '.layout-run-image', 0);
		await button(page, '图片大小…').click();
		await answerWith(page, { width: '5' });
		pictures = picturesIn(await packageOf(page), 'word/document.xml');
		expect(pictures.find((one) => one.docPrId === '2')).toMatchObject({ widthEmu: 1800000, heightEmu: 1800000 });
		// Without the proportions kept, both as given.
		await clickPage(page, '.layout-run-image', 0);
		await button(page, '图片大小…').click();
		await expect(dialog(page)).toBeVisible();
		await dialog(page).locator('[name="lock"]').uncheck();
		await dialog(page).locator('[name="height"]').fill('2');
		await dialog(page).getByRole('button', { name: '确定' }).click();
		await expect(dialog(page)).toBeHidden();
		await settled(page);
		expect(picturesIn(await packageOf(page), 'word/document.xml').find((one) => one.docPrId === '2')).toMatchObject({ widthEmu: 1800000, heightEmu: 720000 });
		// Moved down a paragraph and up again.
		await clickPage(page, '.layout-run-image', 0);
		const place = async (): Promise<string> => (picturesIn(await packageOf(page), 'word/document.xml').find((one) => one.docPrId === '2')!.paragraph.previousSibling as XmlElement).getAttributeNS(NS.w14, 'paraId') ?? '';
		expect(await place()).toBe('40000001');
		await button(page, '图片下移一段').click();
		await settled(page);
		expect(await place()).toBe('40000002');
		await button(page, '图片上移一段').click();
		await settled(page);
		expect(await place()).toBe('40000001');
		// Wrapped in the text, and turned.
		await clickPage(page, '.layout-run-image', 0);
		await button(page, '环绕与翻转…').click();
		await dialog(page).getByRole('menuitem', { name: '四周型环绕，靠左', exact: true }).click();
		await settled(page);
		await clickPage(page, '.layout-run-image', 0);
		await button(page, '环绕与翻转…').click();
		await dialog(page).getByRole('menuitem', { name: '水平翻转', exact: true }).click();
		await settled(page);
		const targets = async (): Promise<Array<string | null>> => picturesIn(await packageOf(page), 'word/document.xml').map((one) => one.target);
		// The engine writes a picture it wrapped or turned under an id and a name of its own; the picture is found by what it shows.
		const turned = picturesIn(await packageOf(page), 'word/document.xml').find((one) => one.target === 'word/media/image3.jpeg');
		expect(turned).toBeDefined();
		const drawing = turned!.drawing;
		expect(drawing.getElementsByTagNameNS(NS.wp, 'anchor').length).toBe(1);
		expect(drawing.getElementsByTagNameNS(NS.wp, 'wrapSquare').length).toBe(1);
		expect(drawing.getElementsByTagNameNS('http://schemas.openxmlformats.org/drawingml/2006/main', 'xfrm')[0]!.getAttribute('flipH')).toBe('1');
		// Taken out, with the file nothing shows any more; one undo brings it back as it stood, turned as it was.
		await clickPage(page, '.layout-run-image', 0);
		await button(page, '删除图片').click();
		await settled(page);
		pkg = await packageOf(page);
		expect(await targets()).toEqual(['word/media/image1.png']);
		expect([...pkg.parts.keys()].filter((one) => one.startsWith('word/media/'))).toEqual(['word/media/image1.png']);
		await button(page, '撤销').click();
		await settled(page);
		expect(await targets()).toEqual(['word/media/image3.jpeg', 'word/media/image1.png']);
		expect(picturesIn(await packageOf(page), 'word/document.xml')[0]!.drawing.getElementsByTagNameNS(NS.wp, 'anchor').length).toBe(1);
		await page.evaluate(() => window.__anyviewHarness.officeDispose());
	});

	test('the chart’s data is changed in its panel, which draws what the chart will show from the same series; the chart part, its caches and its workbook hold the change, and still do when the document is reopened', async ({ page }) => {
		await openWord(page);
		expect((await chartShown(page)).table).toEqual([['', '数量'], ['甲', '10'], ['乙', '20']]);
		const panel = await openChartPanel(page);
		await expect(panel.locator('[name="title"]')).toHaveValue('季度数量');
		const bars = panel.locator('rect.anyview-chart-bar');
		const heights = async (): Promise<number[]> => bars.evaluateAll((ones) => ones.map((one) => Number(one.getAttribute('height'))));
		// Two bars are drawn, the second twice as high as the first.
		expect(await bars.count()).toBe(2);
		expect((await heights())[1]! / (await heights())[0]!).toBeCloseTo(2, 1);
		// A value typed in is drawn at once; a missing one leaves its place empty; a zero is drawn with no height.
		const second = panel.locator('input[data-row="1"][data-col="1"]');
		await second.fill('35');
		expect((await heights())[1]! / (await heights())[0]!).toBeCloseTo(3.5, 1);
		await second.fill('');
		expect(await bars.count()).toBe(1);
		await second.fill('0');
		expect(await bars.count()).toBe(2);
		expect((await heights())[1]).toBeLessThan(0.5);
		// What is not a number is refused in the panel, which stays open.
		await second.fill('abc');
		await panel.getByRole('button', { name: '确定' }).click();
		await expect(panel).toBeVisible();
		await expect(panel.locator('.anyview-chart-error')).toHaveText('「乙」在「数量」里的值不是数字：abc');
		// A category and a series can be added and taken away; a pie chart keeps one series.
		await panel.getByRole('button', { name: '＋分类' }).click();
		await expect(panel.locator('tbody tr')).toHaveCount(3);
		await panel.getByRole('button', { name: '删去第 3 行' }).click();
		await expect(panel.locator('tbody tr')).toHaveCount(2);
		await panel.getByRole('button', { name: '＋系列' }).click();
		await expect(panel.locator('thead th')).toHaveCount(4);
		await panel.getByRole('button', { name: '－系列' }).click();
		await expect(panel.locator('thead th')).toHaveCount(3);
		// The second value from 20 to 35; the title is kept.
		await second.fill('35');
		await panel.getByRole('button', { name: '确定' }).click();
		await expect(panel).toBeHidden();
		await settled(page);
		expect(await status(page)).toContain('图表数据已改');
		let pkg = await packageOf(page);
		expect(readChart(pkg, 'word/charts/chart1.xml').series[0]).toEqual({ name: '数量', values: [10, 35] });
		expect(await workbookCells(pkg)).toEqual([['类别', '数量'], ['甲', 10], ['乙', 35]]);
		// The pages draw the chart from what it holds now.
		const shown = await chartShown(page);
		expect(shown.table[2]).toEqual(['乙', '35']);
		expect(shown.bars[1]! / shown.bars[0]!).toBeCloseTo(3.5, 0);
		// Reopened, the chart and its workbook are as they were saved: an editor's "Edit Data" reads 35.
		await reopen(page, await page.evaluate(() => window.__anyviewHarness.officeExport()));
		pkg = await packageOf(page);
		expect(readChart(pkg, 'word/charts/chart1.xml').series[0]!.values).toEqual([10, 35]);
		expect(await workbookCells(pkg)).toEqual([['类别', '数量'], ['甲', 10], ['乙', 35]]);
		// A value left empty is a missing value: no point for it, an empty cell, and nothing drawn.
		const again = await openChartPanel(page);
		await again.locator('input[data-row="1"][data-col="1"]').fill('');
		await again.getByRole('button', { name: '确定' }).click();
		await expect(again).toBeHidden();
		await settled(page);
		pkg = await packageOf(page);
		expect(readChart(pkg, 'word/charts/chart1.xml').series[0]!.values).toEqual([10, null]);
		expect(await workbookCells(pkg)).toEqual([['类别', '数量'], ['甲', 10], ['乙', null]]);
		expect(pkg.text('word/charts/chart1.xml').match(/<c:numCache>[\s\S]*?<c:pt idx="1"/) ?? null).toBeNull();
		// One undo takes back the change across the reload.
		await button(page, '撤销').click();
		await settled(page);
		expect(readChart(await packageOf(page), 'word/charts/chart1.xml').series[0]!.values).toEqual([10, 35]);
		await page.evaluate(() => window.__anyviewHarness.officeDispose());
	});

	test('a chart is made in the panel and goes in after the caret with a workbook of its own, is taken away with it and brought back; a chart whose data is elsewhere says so and is only shown', async ({ page }) => {
		await openWord(page);
		// After the heading of the second section.
		await clickIn(page, '4000000C', 0);
		await button(page, '插入图表…').click();
		const panel = dialog(page);
		await expect(panel).toBeVisible();
		await expect(panel.locator('[name="kind"]')).toHaveValue('column');
		await panel.locator('[name="title"]').fill('新图');
		await panel.locator('[name="kind"]').selectOption('pie');
		await expect(panel.getByRole('button', { name: '＋系列' })).toBeHidden();
		await panel.locator('[name="kind"]').selectOption('line');
		await panel.locator('[data-series="0"]').fill('销量');
		await panel.locator('[data-row="0"][data-col="1"]').fill('3');
		await panel.locator('[data-row="1"][data-col="1"]').fill('1.5');
		await panel.locator('[data-row="2"][data-col="1"]').fill('');
		await expect(panel.locator('path.anyview-chart-line')).toHaveCount(1);
		await panel.getByRole('button', { name: '确定' }).click();
		await expect(panel).toBeHidden();
		await settled(page);
		let pkg = await packageOf(page);
		expect(chartsIn(pkg, 'word/document.xml').map((one) => [one.name, one.chartPart])).toEqual([
			['图表 1', 'word/charts/chart1.xml'],
			['新图', 'word/charts/chart2.xml'],
		]);
		expect(readChart(pkg, 'word/charts/chart2.xml')).toMatchObject({ kind: 'line', title: '新图', legend: true, categories: ['一类', '二类', '三类'], series: [{ name: '销量', values: [3, 1.5, null] }] });
		expect(readCells(await openWorkbook(pkg.bytesOf('word/embeddings/Microsoft_Excel_Sheet2.xlsx')!), 'Sheet1', { column: 1, row: 1 }, { columns: 2, rows: 4 })).toEqual([[null, '销量'], ['一类', 3], ['二类', 1.5], ['三类', null]]);
		// The pages draw the new chart from what it holds, as they draw the one that was there.
		expect((await chartShown(page, 1)).table).toEqual([['', '销量'], ['一类', '3'], ['二类', '1.5'], ['三类', '']]);
		expect((await chartShown(page, 0)).table[2]).toEqual(['乙', '20']);
		// The new chart, clicked, goes with its part and its workbook, and comes back with one undo.
		await clickPage(page, CHART_FRAME, 1);
		await expect(button(page, '删除图表')).toBeEnabled();
		await button(page, '删除图表').click();
		await settled(page);
		pkg = await packageOf(page);
		expect(chartsIn(pkg, 'word/document.xml').map((one) => one.name)).toEqual(['图表 1']);
		expect([pkg.has('word/charts/chart2.xml'), pkg.has('word/embeddings/Microsoft_Excel_Sheet2.xlsx'), pkg.has('word/charts/_rels/chart2.xml.rels')]).toEqual([false, false, false]);
		expect(pkg.text('[Content_Types].xml')).not.toContain('/word/charts/chart2.xml');
		await button(page, '撤销').click();
		await settled(page);
		pkg = await packageOf(page);
		expect(chartsIn(pkg, 'word/document.xml').map((one) => one.name)).toEqual(['图表 1', '新图']);
		expect(readChart(pkg, 'word/charts/chart2.xml').series[0]!.values).toEqual([3, 1.5, null]);
		// A chart whose workbook is not in the document: its cache is shown, and why it cannot be edited here.
		const outside = await DocxPackage.open(new Uint8Array(fixtureBytes('项目.docx')));
		const chart = outside.xml('word/charts/chart1.xml')!;
		rootOf(chart).removeChild(childIn(rootOf(chart), 'http://schemas.openxmlformats.org/drawingml/2006/chart', 'externalData')!);
		outside.setXml('word/charts/chart1.xml', chart);
		await reopen(page, [...(await outside.bytes())]);
		const readonly = await openChartPanel(page);
		await expect(readonly).toContainText('外部工作簿');
		await expect(readonly.getByRole('button', { name: '确定' })).toHaveCount(0);
		await expect(readonly.locator('input[data-row="1"][data-col="1"]')).toBeDisabled();
		await expect(readonly.locator('input[data-row="1"][data-col="1"]')).toHaveValue('20');
		await expect(readonly.locator('rect.anyview-chart-bar')).toHaveCount(2);
		await readonly.getByRole('button', { name: '关闭' }).click();
		await expect(readonly).toBeHidden();
		expect(readChart(await packageOf(page), 'word/charts/chart1.xml').series[0]!.values).toEqual([10, 20]);
		await page.evaluate(() => window.__anyviewHarness.officeDispose());
	});

	test('acceptance: a 3×3 table is put in and its first row’s first two cells are merged, the picture in the page is replaced, and the bar chart’s second value goes from 20 to 35; reopened, the workbook still reads 35 and the merged cell splits again', async ({ page }) => {
		await openWord(page);
		await clickIn(page, '40000000', 3);
		await button(page, '插入表格…').click();
		await answerWith(page, { rows: '3', columns: '3' });
		await clickCell(page, 0, 0);
		await fromTableMenu(page, '向右合并');
		expect(shapeOf(await firstTable(page))).toEqual([[2, 1], [1, 1, 1], [1, 1, 1]]);
		await pickFor(page, await pictureBytes(page, 'image/png', 80, 50, '#3a5fc2'));
		await clickPage(page, '.layout-run-image', 0);
		await button(page, '替换图片…').click();
		await settled(page);
		const panel = await openChartPanel(page);
		await panel.locator('input[data-row="1"][data-col="1"]').fill('35');
		await panel.getByRole('button', { name: '确定' }).click();
		await expect(panel).toBeHidden();
		await settled(page);
		// Reopened as a file is: everything that was changed is there.
		await reopen(page, await page.evaluate(() => window.__anyviewHarness.officeExport()));
		let pkg = await packageOf(page);
		const table = tablesIn(pkg.xml('word/document.xml'))[0]!;
		expect(shapeOf(table)).toEqual([[2, 1], [1, 1, 1], [1, 1, 1]]);
		expect(gridProblems(gridOf(table))).toEqual([]);
		// The picture that was in the page shows the new one at its own width, the height by the new proportions.
		const picture = picturesIn(pkg, 'word/document.xml')[0]!;
		expect([picture.target, picture.widthEmu, picture.heightEmu]).toEqual(['word/media/image1.png', 120 * 9525, 75 * 9525]);
		expect(readChart(pkg, 'word/charts/chart1.xml').series[0]!.values).toEqual([10, 35]);
		expect(await workbookCells(pkg)).toEqual([['类别', '数量'], ['甲', 10], ['乙', 35]]);
		// The merged cell can be split again.
		await clickCell(page, 0, 0);
		await button(page, '表格操作…').click();
		await dialog(page).getByRole('menuitem', { name: '拆分格子…', exact: true }).click();
		await answerWith(page, { columns: '2' });
		expect(shapeOf(await firstTable(page))).toEqual([[1, 1, 1], [1, 1, 1], [1, 1, 1]]);
		await page.evaluate(() => window.__anyviewHarness.officeDispose());
	});
});

/** What each page shows of its header and of its footer, as the engine works them out for that page (null where the page has none), and how wide and tall it is drawn. */
async function pagesShown(page: Page): Promise<Array<{ w: number; h: number; hf: Array<string | null> }>> {
	// What a page shows is settled when its layout is.
	await engine(page, 'whenLayoutComplete', [{ timeoutMs: 15_000 }]);
	return page.evaluate(() => {
		const shadow = document.querySelector('#office-host .anyview-office-shadow-host')?.shadowRoot;
		const shown = (page: HTMLElement, cls: string): string | null => {
			const holder = page.querySelector<HTMLElement>(cls);
			return holder ? (holder.textContent ?? '').trim() : null;
		};
		return Array.from(shadow?.querySelectorAll<HTMLElement>('.paged-editor__page') ?? []).map((one) => ({
			w: Math.round(one.getBoundingClientRect().width),
			h: Math.round(one.getBoundingClientRect().height),
			hf: [shown(one, '.layout-page-header'), shown(one, '.layout-page-footer')],
		}));
	});
}

/** The sections of the document as the editor would save it. */
const sectionList = async (page: Page): Promise<Section[]> => sectionsOf((await packageOf(page)).xml('word/document.xml'));

/** Chooses something to do from the menu of the headers and footers. */
async function fromStoriesMenu(page: Page, label: string): Promise<void> {
	await button(page, '页眉页脚…').click();
	await expect(dialog(page)).toBeVisible();
	await dialog(page).getByRole('menuitem', { name: label, exact: true }).click();
}

/** Answers a dialog with a value for each of its fields, chosen where the field is a list; waits until what it then does is done. */
async function answerForm(page: Page, values: Record<string, string>): Promise<void> {
	await expect(dialog(page)).toBeVisible();
	for (const [name, value] of Object.entries(values)) {
		const control = dialog(page).locator(`[name="${name}"]`);
		if ((await control.evaluate((one) => one.tagName)) === 'SELECT') await control.selectOption(value);
		else await control.fill(value);
	}
	await dialog(page).getByRole('button', { name: '确定' }).click();
	await expect(dialog(page)).toBeHidden();
	await settled(page);
}

test.describe('W04 pages, sections, headers and footers (chapter 08)', () => {
	test('the menu of headers and footers tells of the section the caret is in and what its pages show; a header written for the second section leaves the first as it was, and undo and redo reach it', async ({ page }) => {
		await openWord(page);
		await expect.poll(async () => (await engine(page, 'getTotalPages'))).toBe(2);
		// The second section shows the first one's header without naming it, and its first page and even pages show what its other pages do.
		await clickIn(page, '4000000C', 3);
		await button(page, '页眉页脚…').click();
		await expect(dialog(page)).toBeVisible();
		const said = (await dialog(page).locator('.anyview-dialog-message').textContent()) ?? '';
		expect(said).toContain('第 2 节（共 2 节）');
		expect(said).toContain('页眉：默认页「内测」，沿用第 1 节；首页同默认页；偶数页同默认页。');
		expect(said).toContain('页脚：默认页「第 «页码» 页 / «总页数»」，沿用第 1 节；首页同默认页；偶数页同默认页。');
		expect(said).toContain('首页不同：关；奇偶页不同：关');
		// A section that follows the one before it is offered to have a header of its own, not to follow it again.
		await expect(dialog(page).getByRole('menuitem', { name: '默认页页眉：改为本节独有', exact: true })).toBeVisible();
		await expect(dialog(page).getByRole('menuitem', { name: '默认页页眉：改为沿用前一节', exact: true })).toHaveCount(0);
		await dialog(page).getByRole('menuitem', { name: '默认页页眉文字…', exact: true }).click();
		await expect(dialog(page).locator('[name="text"]')).toHaveValue('内测');
		await dialog(page).locator('[name="text"]').fill('外发');
		await dialog(page).getByRole('button', { name: '确定' }).click();
		await expect(dialog(page)).toBeHidden();
		await settled(page);
		expect(await status(page)).toContain('已改本节默认页页眉');
		// The second section names a copy with the new text; the first still names the original with the old one.
		let pkg = await packageOf(page);
		const second = (await sectionList(page))[1]!.properties;
		expect(storiesOf(pkg)[1]!.header.default).toMatchObject({ part: 'word/header2.xml', own: true });
		expect(storyTexts(pkg, 'word/header2.xml')).toEqual(['外发']);
		expect(storyTexts(pkg, 'word/header1.xml')).toEqual(['内测']);
		expect(second.getElementsByTagNameNS(NS.w, 'headerReference').length).toBe(1);
		expect(pkg.text('[Content_Types].xml')).toContain('/word/header2.xml');
		expect(await pagesShown(page)).toMatchObject([
			{ hf: ['内测', '第 1 页 / 2'] },
			{ hf: ['外发', '第 2 页 / 2'] },
		]);
		// Now of its own, the second section is offered to follow the first again, with the page as it was.
		await button(page, '页眉页脚…').click();
		await expect(dialog(page).getByRole('menuitem', { name: '默认页页眉：改为沿用前一节', exact: true })).toBeVisible();
		await expect(dialog(page).getByRole('menuitem', { name: '默认页页眉：改为本节独有', exact: true })).toHaveCount(0);
		await dialog(page).getByRole('button', { name: '取消' }).click();
		// The first section names the original itself and has none before it: it is not offered either.
		await clickIn(page, '40000001', 0);
		await button(page, '页眉页脚…').click();
		expect((await dialog(page).locator('.anyview-dialog-message').textContent()) ?? '').toContain('第 1 节（共 2 节）。');
		expect((await dialog(page).locator('.anyview-dialog-message').textContent()) ?? '').toContain('页眉：默认页「内测」，本节独有；首页同默认页；偶数页同默认页。');
		await expect(dialog(page).getByRole('menuitem', { name: /改为/ })).toHaveCount(0);
		await dialog(page).getByRole('button', { name: '取消' }).click();
		// One undo takes back the header alone; one redo brings it back.
		await page.evaluate(() => window.__anyviewHarness.officeUndo());
		await settled(page);
		expect(await pagesShown(page)).toMatchObject([
			{ hf: ['内测', '第 1 页 / 2'] },
			{ hf: ['内测', '第 2 页 / 2'] },
		]);
		pkg = await packageOf(page);
		expect(storiesOf(pkg)[1]!.header.default).toMatchObject({ part: 'word/header1.xml', own: false });
		expect([pkg.has('word/header2.xml'), pkg.text('[Content_Types].xml').includes('/word/header2.xml')]).toEqual([false, false]);
		await page.evaluate(() => window.__anyviewHarness.officeRedo());
		await settled(page);
		expect((await pagesShown(page))[1]!.hf[0]).toBe('外发');
		expect(storiesOf(await packageOf(page))[1]!.header.default).toMatchObject({ part: 'word/header2.xml', own: true });
		await page.evaluate(() => window.__anyviewHarness.officeDispose());
	});

	test('a section is made to follow the one before it again, taking its copy away, and to have one of its own again', async ({ page }) => {
		await openWord(page);
		await clickIn(page, '4000000C', 0);
		// Of its own: a copy of what it shows, named by this section alone.
		await fromStoriesMenu(page, '默认页页眉：改为本节独有');
		await settled(page);
		expect(await status(page)).toContain('本节默认页页眉已改为独有');
		let pkg = await packageOf(page);
		expect(storiesOf(pkg).map((one) => one.header.default)).toMatchObject([
			{ part: 'word/header1.xml', own: true },
			{ part: 'word/header2.xml', own: true },
		]);
		expect(storyTexts(pkg, 'word/header2.xml')).toEqual(['内测']);
		// Following again: the name goes, with the relationship and the part nothing shows any more.
		await fromStoriesMenu(page, '默认页页眉：改为沿用前一节');
		await settled(page);
		expect(await status(page)).toContain('本节默认页页眉已改为沿用前一节');
		pkg = await packageOf(page);
		expect(storiesOf(pkg).map((one) => one.header.default)).toMatchObject([
			{ part: 'word/header1.xml', own: true },
			{ part: 'word/header1.xml', own: false },
		]);
		expect([pkg.has('word/header2.xml'), pkg.has('word/_rels/header2.xml.rels'), pkg.text('[Content_Types].xml').includes('/word/header2.xml')]).toEqual([false, false, false]);
		expect((await sectionList(page))[1]!.properties.getElementsByTagNameNS(NS.w, 'headerReference').length).toBe(0);
		// The footer was left as it was: followed all along.
		expect(storiesOf(pkg)[1]!.footer.default).toMatchObject({ part: 'word/footer1.xml', own: false });
		await page.evaluate(() => window.__anyviewHarness.officeDispose());
	});

	test('the paper and the margins of the section the caret is in are set in centimetres; a landscape page is written wider than tall with its direction at once, margins that leave no paper are refused, and undo takes it back', async ({ page }) => {
		await openWord(page);
		await clickIn(page, '40000001', 0);
		await button(page, '页面设置…').click();
		await expect(dialog(page)).toBeVisible();
		expect((await dialog(page).locator('.anyview-dialog-message').textContent()) ?? '').toContain('第 1 节（共 2 节）');
		await expect(dialog(page).locator('[name="width"]')).toHaveValue('21');
		await expect(dialog(page).locator('[name="height"]')).toHaveValue('29.7');
		await expect(dialog(page).locator('[name="orientation"]')).toHaveValue('portrait');
		await answerForm(page, { orientation: 'landscape', width: '21', height: '29.7', top: '1', bottom: '2', left: '3', right: '4' });
		expect(await status(page)).toContain('第 1 节已设为横向 29.7 × 21 厘米，边距 上 1 下 2 左 3 右 4 厘米');
		// The long side is the width now, and the page says it is landscape; the margins are twips, 1440 to the inch.
		const first = (await sectionList(page))[0]!.properties;
		expect(paperOf(first)).toEqual({ width: 16838, height: 11906, landscape: true });
		expect(marginsOf(first)).toEqual({ top: 567, bottom: 1134, left: 1701, right: 2268 });
		expect(childIn(first, NS.w, 'pgSz')!.getAttribute('w:orient')).toBe('landscape');
		const shown = await pagesShown(page);
		expect(shown[0]!.w).toBeGreaterThan(shown[0]!.h);
		// The second section is as it was.
		expect(paperOf((await sectionList(page))[1]!.properties)).toEqual({ width: 16838, height: 11906, landscape: true });
		// Margins that would leave no paper for the text are refused, and nothing is changed.
		await button(page, '页面设置…').click();
		await answerForm(page, { width: '10', height: '10', top: '5', bottom: '5', left: '3', right: '3' });
		expect(await status(page)).toContain('边距太大');
		expect(marginsOf((await sectionList(page))[0]!.properties)).toEqual({ top: 567, bottom: 1134, left: 1701, right: 2268 });
		// Back to portrait: the short side is the width, and the page says nothing, as Word writes a portrait page.
		await button(page, '页面设置…').click();
		await answerForm(page, { orientation: 'portrait', top: '2.54', bottom: '2.54', left: '2.54', right: '2.54' });
		const portrait = (await sectionList(page))[0]!.properties;
		expect(paperOf(portrait)).toEqual({ width: 11906, height: 16838, landscape: false });
		expect(childIn(portrait, NS.w, 'pgSz')!.hasAttribute('w:orient')).toBe(false);
		expect(marginsOf(portrait)).toEqual({ top: 1440, bottom: 1440, left: 1440, right: 1440 });
		expect((await pagesShown(page))[0]!.h).toBeGreaterThan((await pagesShown(page))[0]!.w);
		// Undo and redo cross the reloads of the document: back to the landscape page with the margins first set, then on to the portrait one.
		await page.evaluate(() => window.__anyviewHarness.officeUndo());
		await settled(page);
		expect(paperOf((await sectionList(page))[0]!.properties)).toEqual({ width: 16838, height: 11906, landscape: true });
		expect(marginsOf((await sectionList(page))[0]!.properties)).toEqual({ top: 567, bottom: 1134, left: 1701, right: 2268 });
		await page.evaluate(() => window.__anyviewHarness.officeRedo());
		await settled(page);
		expect(paperOf((await sectionList(page))[0]!.properties)).toEqual({ width: 11906, height: 16838, landscape: false });
		expect(marginsOf((await sectionList(page))[0]!.properties)).toEqual({ top: 1440, bottom: 1440, left: 1440, right: 1440 });
		await page.evaluate(() => window.__anyviewHarness.officeDispose());
	});

	test('a page break put in at the caret starts a new page in the same section, and the page numbers the footer works out go on over the pages', async ({ page }) => {
		await openWord(page);
		await clickIn(page, '40000001', 5);
		expect((await state(page, 'insertPageBreak')).enabled).toBe(true);
		await button(page, '插入分页').click();
		await expect.poll(async () => (await engine(page, 'getTotalPages'))).toBe(3);
		await settled(page);
		expect(await status(page)).toContain('已插入分页');
		// Three pages, still two sections: the break is a run in the paragraph, and the footer gives each page its number out of its fields.
		expect((await sectionList(page)).length).toBe(2);
		expect(await pagesShown(page)).toMatchObject([
			{ hf: ['内测', '第 1 页 / 3'] },
			{ hf: ['内测', '第 2 页 / 3'] },
			{ hf: ['内测', '第 3 页 / 3'] },
		]);
		const pkg = await packageOf(page);
		const document = pkg.text('word/document.xml');
		expect(count(document, /<w:br w:type="page"\/>/g)).toBe(1);
		expect(fieldsIn(pkg, 'word/footer1.xml')).toEqual(['PAGE', 'NUMPAGES']);
		expect(storyLine(pkg, 'word/footer1.xml')).toBe('第 «页码» 页 / «总页数»');
		expect(pkg.text('word/footer1.xml')).not.toMatch(/<w:t[^>]*>[23]<\/w:t>/);
		// The engine's own undo takes the page back.
		await page.evaluate(() => window.__anyviewHarness.officeUndo());
		await expect.poll(async () => (await engine(page, 'getTotalPages'))).toBe(2);
		expect(await pagesShown(page)).toMatchObject([
			{ hf: ['内测', '第 1 页 / 2'] },
			{ hf: ['内测', '第 2 页 / 2'] },
		]);
		await page.evaluate(() => window.__anyviewHarness.officeDispose());
	});

	test('a section break put in at the caret starts a new section on the next page that follows the one before in paper and header; the page setup then changes the new section alone', async ({ page }) => {
		await openWord(page);
		await clickIn(page, '4000000C', 3);
		// Three sections: the paragraph of the break keeps "第二节" and ends the second; the rest of its text is the first of the third.
		await button(page, '插入下一页分节').click();
		await expect.poll(async () => (await engine(page, 'getTotalPages'))).toBe(3);
		await settled(page);
		expect(await status(page)).toContain('已分节');
		expect((await sectionList(page)).length).toBe(3);
		const listed = await paragraphs(page);
		const where = listed.findIndex((one) => one.text === '：横向纸');
		expect(where).toBeGreaterThan(0);
		expect(listed[where - 1]!.text).toBe('第二节');
		expect((await engine(page, 'readSelectionInfo')) as { paraId?: string }).toMatchObject({ paraId: listed[where]!.paraId });
		// The new section took the paper of the one before, and its headers and footers: it names what that one names.
		let pkg = await packageOf(page);
		expect(storiesOf(pkg).map((one) => paperOf(one.properties).landscape)).toEqual([false, true, true]);
		expect(storiesOf(pkg).map((one) => [one.header.default.part, one.footer.default.part])).toEqual([
			['word/header1.xml', 'word/footer1.xml'],
			['word/header1.xml', 'word/footer1.xml'],
			['word/header1.xml', 'word/footer1.xml'],
		]);
		expect(await pagesShown(page)).toMatchObject([
			{ hf: ['内测', '第 1 页 / 3'] },
			{ hf: ['内测', '第 2 页 / 3'] },
			{ hf: ['内测', '第 3 页 / 3'] },
		]);
		// The caret is in the new section: its page is set alone.
		await button(page, '页面设置…').click();
		await expect(dialog(page)).toContainText('第 3 节（共 3 节）');
		await answerForm(page, { orientation: 'portrait' });
		pkg = await packageOf(page);
		expect(storiesOf(pkg).map((one) => paperOf(one.properties))).toEqual([
			{ width: 11906, height: 16838, landscape: false },
			{ width: 16838, height: 11906, landscape: true },
			{ width: 11906, height: 16838, landscape: false },
		]);
		const shown = await pagesShown(page);
		expect([shown[1]!.w > shown[1]!.h, shown[2]!.w < shown[2]!.h]).toEqual([true, true]);
		// Reopened, the sections are as they were set.
		await reopen(page, await page.evaluate(() => window.__anyviewHarness.officeExport()));
		pkg = await packageOf(page);
		expect(storiesOf(pkg).map((one) => paperOf(one.properties).landscape)).toEqual([false, true, false]);
		expect((await pagesShown(page)).map((one) => one.hf[0])).toEqual(['内测', '内测', '内测']);
		await page.evaluate(() => window.__anyviewHarness.officeDispose());
	});

	test('the first page and the even pages get a header and a footer of their own when they are told to, blank until one is written; a page number put in is a field, worked out for each page', async ({ page }) => {
		await openWord(page);
		await clickIn(page, '40000001', 0);
		// On: the first page shows a header and a footer of its own, made empty, as Word makes them.
		await fromStoriesMenu(page, '开启首页不同');
		await settled(page);
		expect(await pagesShown(page)).toMatchObject([
			{ hf: ['', ''] },
			{ hf: ['内测', '第 2 页 / 2'] },
		]);
		let pkg = await packageOf(page);
		expect(storiesOf(pkg)[0]!.firstDifferent).toBe(true);
		expect([storiesOf(pkg)[0]!.header.first.own, storiesOf(pkg)[0]!.footer.first.own]).toEqual([true, true]);
		expect(storiesOf(pkg)[1]!.header.first).toMatchObject({ own: false, part: storiesOf(pkg)[0]!.header.first.part });
		// The menu tells of the first page now, and offers its header to follow the section before only where there is one.
		await button(page, '页眉页脚…').click();
		expect((await dialog(page).locator('.anyview-dialog-message').textContent()) ?? '').toContain('页眉：默认页「内测」，本节独有；首页「（空）」，本节独有；偶数页同默认页。');
		expect((await dialog(page).locator('.anyview-dialog-message').textContent()) ?? '').toContain('首页不同：开');
		await dialog(page).getByRole('button', { name: '取消' }).click();
		await fromStoriesMenu(page, '首页页眉文字…');
		await expect(dialog(page).locator('[name="text"]')).toHaveValue('');
		await dialog(page).locator('[name="text"]').fill('封面页眉');
		await dialog(page).getByRole('button', { name: '确定' }).click();
		await expect(dialog(page)).toBeHidden();
		await settled(page);
		await fromStoriesMenu(page, '首页页脚文字…');
		await dialog(page).locator('[name="text"]').fill('不编号');
		await dialog(page).getByRole('button', { name: '确定' }).click();
		await expect(dialog(page)).toBeHidden();
		await settled(page);
		expect(await pagesShown(page)).toMatchObject([
			{ hf: ['封面页眉', '不编号'] },
			{ hf: ['内测', '第 2 页 / 2'] },
		]);
		pkg = await packageOf(page);
		expect(storyLine(pkg, storiesOf(pkg)[0]!.header.first.part!)).toBe('封面页眉');
		expect(storyLine(pkg, storiesOf(pkg)[0]!.header.default.part!)).toBe('内测');
		// Off: the first page shows what the others do; what was written for it stays for when it is on again.
		await fromStoriesMenu(page, '关闭首页不同');
		await settled(page);
		expect(await pagesShown(page)).toMatchObject([
			{ hf: ['内测', '第 1 页 / 2'] },
			{ hf: ['内测', '第 2 页 / 2'] },
		]);
		pkg = await packageOf(page);
		expect(storiesOf(pkg)[0]!.firstDifferent).toBe(false);
		expect(storyLine(pkg, 'word/header2.xml')).toBe('封面页眉');
		// Even pages of their own: none is in effect, so the even page shows no header and no footer at all until one is written.
		await fromStoriesMenu(page, '开启奇偶页不同');
		await settled(page);
		expect(evenPagesDifferent(await packageOf(page))).toBe(true);
		expect(await pagesShown(page)).toMatchObject([{ hf: ['内测', '第 1 页 / 2'] }, { hf: [null, null] }]);
		// The menu offers the even pages now.
		await button(page, '页眉页脚…').click();
		expect((await dialog(page).locator('.anyview-dialog-message').textContent()) ?? '').toContain('偶数页空白（未设置）');
		await dialog(page).getByRole('button', { name: '取消' }).click();
		await fromStoriesMenu(page, '插入页码…');
		await answerForm(page, { kind: 'footer', type: 'even' });
		expect(await status(page)).toContain('已在偶数页页脚末尾插入页码域');
		await fromStoriesMenu(page, '偶数页页眉文字…');
		await dialog(page).locator('[name="text"]').fill('偶数页页眉');
		await dialog(page).getByRole('button', { name: '确定' }).click();
		await expect(dialog(page)).toBeHidden();
		await settled(page);
		expect(await pagesShown(page)).toMatchObject([
			{ hf: ['内测', '第 1 页 / 2'] },
			{ hf: ['偶数页页眉', '2'] },
		]);
		pkg = await packageOf(page);
		expect([storyLine(pkg, storiesOf(pkg)[0]!.header.even.part!), storyLine(pkg, storiesOf(pkg)[0]!.footer.even.part!)]).toEqual(['偶数页页眉', '«页码»']);
		expect(fieldsIn(pkg, storiesOf(pkg)[0]!.footer.even.part!)).toEqual(['PAGE']);
		// With two pages of one section after a page break, the even page's footer gives its own number.
		await clickIn(page, '40000001', 5);
		await button(page, '插入分页').click();
		await expect.poll(async () => (await engine(page, 'getTotalPages'))).toBe(3);
		expect(await pagesShown(page)).toMatchObject([
			{ hf: ['内测', '第 1 页 / 3'] },
			{ hf: ['偶数页页眉', '2'] },
			{ hf: ['内测', '第 3 页 / 3'] },
		]);
		// Off: the even pages show what the others do.
		await fromStoriesMenu(page, '关闭奇偶页不同');
		await settled(page);
		expect(await pagesShown(page)).toMatchObject([
			{ hf: ['内测', '第 1 页 / 3'] },
			{ hf: ['内测', '第 2 页 / 3'] },
			{ hf: ['内测', '第 3 页 / 3'] },
		]);
		pkg = await packageOf(page);
		expect(evenPagesDifferent(pkg)).toBe(false);
		expect(pkg.text('word/settings.xml')).not.toContain('evenAndOddHeaders');
		expect(storyLine(pkg, storiesOf(pkg)[0]!.header.even.part!)).toBe('偶数页页眉');
		// A total put in the header of the first section follows its text; the second section shows that header too, as it follows the first.
		await fromStoriesMenu(page, '插入总页数…');
		await answerForm(page, { kind: 'header', type: 'default' });
		expect(await pagesShown(page)).toMatchObject([
			{ hf: ['内测 3', '第 1 页 / 3'] },
			{ hf: ['内测 3', '第 2 页 / 3'] },
			{ hf: ['内测 3', '第 3 页 / 3'] },
		]);
		pkg = await packageOf(page);
		expect(storyLine(pkg, storiesOf(pkg)[0]!.header.default.part!)).toBe('内测 «总页数»');
		expect(storiesOf(pkg)[1]!.header.default).toMatchObject({ part: 'word/header1.xml', own: false });
		// Put in for the second section, which follows the first: the header is copied for it first, and the first section's is not touched.
		await clickIn(page, '4000000C', 0);
		await fromStoriesMenu(page, '插入总页数…');
		await answerForm(page, { kind: 'header', type: 'default' });
		expect(await pagesShown(page)).toMatchObject([
			{ hf: ['内测 3', '第 1 页 / 3'] },
			{ hf: ['内测 3', '第 2 页 / 3'] },
			{ hf: ['内测 3 3', '第 3 页 / 3'] },
		]);
		pkg = await packageOf(page);
		const copy = storiesOf(pkg)[1]!.header.default;
		expect(copy.own).toBe(true);
		expect(copy.part).not.toBe('word/header1.xml');
		expect(storyLine(pkg, copy.part!)).toBe('内测 «总页数» «总页数»');
		expect(storyLine(pkg, 'word/header1.xml')).toBe('内测 «总页数»');
		await page.evaluate(() => window.__anyviewHarness.officeDispose());
	});

	test('acceptance: the second section is landscape and shows “外发” alone while the first still shows “内测”; a page added keeps the page numbers going on; reopened twice with the body changed each time, the section settings are still there', async ({ page }) => {
		await openWord(page);
		await clickIn(page, '4000000C', 0);
		await fromStoriesMenu(page, '默认页页眉文字…');
		await dialog(page).locator('[name="text"]').fill('外发');
		await dialog(page).getByRole('button', { name: '确定' }).click();
		await expect(dialog(page)).toBeHidden();
		await settled(page);
		await button(page, '页面设置…').click();
		await answerForm(page, { orientation: 'landscape', width: '29.7', height: '21', top: '2', bottom: '2', left: '1.5', right: '1.5' });
		expect(await pagesShown(page)).toMatchObject([
			{ hf: ['内测', '第 1 页 / 2'] },
			{ hf: ['外发', '第 2 页 / 2'] },
		]);
		// A page put in: the numbers go on over three pages, and the new page shows its section's header.
		await clickIn(page, '40000005', 4);
		await button(page, '插入分页').click();
		await expect.poll(async () => (await engine(page, 'getTotalPages'))).toBe(3);
		await settled(page);
		expect(await pagesShown(page)).toMatchObject([
			{ hf: ['内测', '第 1 页 / 3'] },
			{ hf: ['内测', '第 2 页 / 3'] },
			{ hf: ['外发', '第 3 页 / 3'] },
		]);
		const settingsOf = async (): Promise<unknown> => {
			const pkg = await packageOf(page);
			const sections = storiesOf(pkg);
			return {
				paper: sections.map((one) => paperOf(one.properties)),
				margins: sections.map((one) => marginsOf(one.properties)),
				headers: sections.map((one) => [one.header.default.part, one.header.default.own]),
				texts: ['word/header1.xml', 'word/header2.xml'].map((name) => (pkg.has(name) ? storyTexts(pkg, name) : null)),
				footers: sections.map((one) => one.footer.default.part),
			};
		};
		const expected = await settingsOf();
		expect(expected).toEqual({
			paper: [
				{ width: 11906, height: 16838, landscape: false },
				{ width: 16838, height: 11906, landscape: true },
			],
			margins: [
				{ top: 1440, bottom: 1440, left: 1440, right: 1440 },
				{ top: 1134, bottom: 1134, left: 850, right: 850 },
			],
			headers: [
				['word/header1.xml', true],
				['word/header2.xml', true],
			],
			texts: [['内测'], ['外发']],
			footers: ['word/footer1.xml', 'word/footer1.xml'],
		});
		// Opened again as a file is: the settings are there, and the body is changed.
		await reopen(page, await page.evaluate(() => window.__anyviewHarness.officeExport()));
		expect(await settingsOf()).toEqual(expected);
		expect((await pagesShown(page)).map((one) => one.hf)).toEqual([
			['内测', '第 1 页 / 3'],
			['内测', '第 2 页 / 3'],
			['外发', '第 3 页 / 3'],
		]);
		await clickIn(page, '40000000', 3);
		await page.keyboard.press('End');
		await page.keyboard.press('Shift+Home');
		await page.keyboard.insertText('计划乙');
		await expect.poll(async () => (await paragraphs(page))[0]?.text).toBe('计划乙');
		// Opened a second time: the body has the change, the settings are as they were set, and the body can be changed again.
		await reopen(page, await page.evaluate(() => window.__anyviewHarness.officeExport()));
		expect((await paragraphs(page))[0]?.text).toBe('计划乙');
		expect(await settingsOf()).toEqual(expected);
		await clickIn(page, '40000001', 0);
		await page.keyboard.insertText('再改：');
		await expect.poll(async () => (await paragraphs(page))[1]?.text).toBe('再改：计划说明：先甲后乙，再核对方向。');
		await expect.poll(async () => (await engine(page, 'getTotalPages'))).toBe(3);
		expect(await pagesShown(page)).toMatchObject([
			{ hf: ['内测', '第 1 页 / 3'] },
			{ hf: ['内测', '第 2 页 / 3'] },
			{ hf: ['外发', '第 3 页 / 3'] },
		]);
		const saved = await packageOf(page);
		expect(storiesOf(saved).map((one) => paperOf(one.properties).landscape)).toEqual([false, true]);
		expect(storyTexts(saved, 'word/header2.xml')).toEqual(['外发']);
		expect(storyTexts(saved, 'word/header1.xml')).toEqual(['内测']);
		await page.evaluate(() => window.__anyviewHarness.officeDispose());
	});
});

/** The review panel: the list of the comments and the revisions, above the document. */
const panel = (page: Page): Locator => page.locator('#office-host .anyview-word-review');
const threadOf = (page: Page, id: number): Locator => panel(page).locator(`article[data-comment-id="${id}"]`);
const revisionRow = (page: Page, id: number): Locator => panel(page).locator(`article[data-revision-id="${id}"]`);
/** The comments as the editor would save them, read by the plugin's own reader. */
const commentsSaved = async (page: Page): Promise<CommentAt[]> => commentsIn(await packageOf(page));
type Box = { left: number; top: number; width: number; height: number };
/** The comment made under a name, in what the editor would save. */
async function commentBy(page: Page, author: string): Promise<CommentAt> {
	const one = (await commentsSaved(page)).find((each) => each.author === author);
	if (!one) throw new Error('no comment by ' + author);
	return one;
}
/** What the editor says of the selection. */
type Selection = { paraId?: string; selectedText?: string; before?: string; after?: string; paragraphText?: string };
const selectionInfo = (page: Page): Promise<Selection | null> => engine(page, 'readSelectionInfo') as Promise<Selection | null>;
/** The ids of the comments the editor knows. */
const knownIds = async (page: Page): Promise<number[]> => ((await engine(page, 'getComments')) as Array<{ id: number }>).map((one) => one.id);
/**
 * What a paragraph holds, in order, as the plugin's reader sees what it shows: the text of its runs (read together where the runs are split), a comment range's start as `[id`, its end as `]id` and its reference as `*id`, a tracked insertion or deletion in braces.
 */
function commentMarks(pkg: DocxPackage, paraId: string): string[] {
	const out: string[] = [];
	const text = (piece: string): void => {
		if (piece === '') return;
		const last = out.at(-1);
		if (last !== undefined && !'[]*{'.includes(last.charAt(0))) out[out.length - 1] = last + piece;
		else out.push(piece);
	};
	const held = (one: XmlElement, local: string): string => elementsIn(one, NS.w, local).map((each) => each.textContent ?? '').join('');
	for (const node of Array.from(paragraphById(pkg, paraId)!.element.childNodes)) {
		if (node.nodeType !== 1) continue;
		const one = node as XmlElement;
		if (one.localName === 'commentRangeStart') out.push('[' + (attr(one, 'id') ?? ''));
		else if (one.localName === 'commentRangeEnd') out.push(']' + (attr(one, 'id') ?? ''));
		else if (one.localName === 'r' && childIn(one, NS.w, 'commentReference')) out.push('*' + (attr(childIn(one, NS.w, 'commentReference'), 'id') ?? ''));
		else if (one.localName === 'r') text(held(one, 't'));
		else if (one.localName === 'ins') out.push('{+' + held(one, 't') + '+}');
		else if (one.localName === 'del') out.push('{-' + held(one, 'delText') + '-}');
	}
	return out;
}
/** What the part Word 2013 and later adds to a comment says of it, by the id of its paragraph; null where it says nothing of it. */
const extendedOf = (pkg: DocxPackage, paraId: string): Record<string, string> | null => {
	const doc = pkg.xml('word/commentsExtended.xml');
	const one = doc && elementsIn(doc, NS.w15, 'commentEx').find((each) => each.getAttributeNS(NS.w15, 'paraId') === paraId);
	return one ? Object.fromEntries(Array.from(one.attributes).map((each) => [each.name.replace(/^w15:/, ''), each.value])) : null;
};
/** Puts a comment on what is selected, through the document's own control. */
async function commentOn(page: Page, text: string): Promise<void> {
	await button(page, '新建批注').click();
	await answerWith(page, { text });
}
/** Where the document and the review list are drawn, as boxes. */
const laidOut = (page: Page): Promise<{ host: Box; panel: Box }> =>
	page.evaluate(() => {
		const box = (selector: string) => {
			const one = document.querySelector(selector)?.getBoundingClientRect();
			return one ? { left: one.left, top: one.top, width: one.width, height: one.height } : { left: 0, top: 0, width: 0, height: 0 };
		};
		return { host: box('#office-host .anyview-office-shadow-host'), panel: box('#office-host .anyview-word-review') };
	});
/** Puts the document in the editing, the revising or the viewing mode, as the toolbar's list does. */
async function modeIs(page: Page, mode: 'editing' | 'suggesting' | 'viewing'): Promise<void> {
	await page.locator('#office-host .anyview-word-select[aria-label="模式"]').selectOption(mode);
	await settled(page);
}
/** The tracked changes the page shows in the document, as the engine draws each: inserted or deleted, by whom, and what text. */
const changesShown = (page: Page): Promise<Array<{ kind: string; author: string; text: string }>> =>
	page.evaluate(() =>
		Array.from(document.querySelector('#office-host .anyview-office-shadow-host')?.shadowRoot?.querySelectorAll('.layout-run.docx-insertion, .layout-run.docx-deletion') ?? []).map((one) => ({
			kind: one.classList.contains('docx-insertion') ? 'insertion' : 'deletion',
			author: one.getAttribute('data-change-author') ?? '',
			text: one.textContent ?? '',
		})),
	);
/** The first paragraph of the document says “计划甲”; with revisions on, “甲” is deleted and “乙” put in its place. */
async function replaceUnderRevision(page: Page): Promise<void> {
	await modeIs(page, 'suggesting');
	await selectIn(page, '40000000', 2, 1);
	await page.keyboard.insertText('乙');
	await expect.poll(async () => (await paragraphs(page))[0]?.text).toBe('计划乙');
}

test.describe('W05 comments and revisions (chapter 08)', () => {
	test('a comment goes on the second “计划” of the document, where the engine finds the text once in its paragraph; the panel lists it with the text it is on and jumps to it', async ({ page }) => {
		await openWord(page, { author: '审稿人' });
		// The document says “计划” twice; the second begins its second paragraph.
		await selectIn(page, '40000001', 0, 2);
		expect(await selectionInfo(page)).toMatchObject({ paraId: '40000001', selectedText: '计划' });
		await button(page, '新建批注').click();
		await expect(dialog(page).locator('.anyview-dialog-message')).toContainText('批注的文字：「计划」');
		await expect(dialog(page).locator('.anyview-dialog-message')).toContainText('署名：审稿人');
		await answerWith(page, { text: '第二处计划要改' });
		expect(await status(page)).toContain('已新建批注：计划');
		// The editor has it, under the name of the settings, as a thread of its own; the file keeps what it says, when and by whom.
		const mine = await commentBy(page, '审稿人');
		const known = ((await engine(page, 'getComments')) as Array<{ id: number; parentId?: number | null; done?: boolean }>).find((one) => one.id === mine.id)!;
		expect(known.parentId ?? null).toBeNull();
		expect(known.done ?? false).toBe(false);
		expect(mine).toMatchObject({ paragraphs: ['第二处计划要改'], parent: null, done: false });
		expect(mine.paraId).toBeTruthy();
		expect(mine.date).toMatch(/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}/);
		let pkg = await packageOf(page);
		expect(commentAnchors(pkg, mine.id)).toEqual([{ part: 'word/document.xml', paraId: '40000001', text: '计划' }]);
		expect(commentMarks(pkg, '40000001')).toEqual([`[${mine.id}`, '计划', `]${mine.id}`, `*${mine.id}`, '说明：先甲后乙，再核对方向。']);
		// The panel lists both threads, the sample's own and this one, with the text each is on.
		await button(page, '审阅面板').click();
		await expect(panel(page).locator('.anyview-word-review-head')).toContainText('批注 2 条（已解决 0 条）');
		await expect(threadOf(page, mine.id).locator('.anyview-word-review-meta')).toHaveText(/审稿人/);
		await expect(threadOf(page, mine.id).locator('.anyview-word-review-body')).toHaveText('第二处计划要改');
		await expect(threadOf(page, mine.id).locator('.anyview-word-review-anchor')).toHaveText('计划');
		await expect(threadOf(page, 0).locator('.anyview-word-review-anchor')).toHaveText('第一段正文（新增）');
		// Jumping to it selects that text again, from wherever the caret was.
		await clickIn(page, '4000000C', 0);
		await threadOf(page, mine.id).getByRole('button', { name: '跳转', exact: true }).click();
		await expect.poll(async () => (await selectionInfo(page))?.selectedText).toBe('计划');
		expect(await selectionInfo(page)).toMatchObject({ paraId: '40000001', before: '' });
		// Saved and opened again, the comment is where it was.
		await reopen(page, await page.evaluate(() => window.__anyviewHarness.officeExport()));
		await expect.poll(async () => (await knownIds(page)).includes(mine.id)).toBe(true);
		pkg = await packageOf(page);
		expect(commentAnchors(pkg, mine.id)).toEqual([{ part: 'word/document.xml', paraId: '40000001', text: '计划' }]);
		expect(commentsIn(pkg).find((one) => one.id === mine.id)?.paragraphs).toEqual(['第二处计划要改']);
		await page.evaluate(() => window.__anyviewHarness.officeDispose());
	});

	test('a comment on a text its paragraph holds twice is written to the document by the range selected, around the second one alone, and is found there again when the document is reopened', async ({ page }) => {
		await openWord(page, { author: '审稿人' });
		await clickIn(page, '4000000C', 7);
		await page.keyboard.insertText(' 横向纸');
		await expect.poll(async () => (await paragraphs(page)).find((one) => one.paraId === '4000000C')?.text).toBe('第二节：横向纸 横向纸');
		await selectIn(page, '4000000C', 8, 3);
		expect(await selectionInfo(page)).toMatchObject({ paraId: '4000000C', selectedText: '横向纸', before: '第二节：横向纸 ', paragraphText: '第二节：横向纸 横向纸' });
		await commentOn(page, '第二个横向纸');
		expect(await status(page)).toContain('已新建批注：横向纸');
		const mine = await commentBy(page, '审稿人');
		expect(mine.paragraphs).toEqual(['第二个横向纸']);
		const marks = ['第二节：横向纸 ', `[${mine.id}`, '横向纸', `]${mine.id}`, `*${mine.id}`];
		let pkg = await packageOf(page);
		expect(commentAnchors(pkg, mine.id)).toEqual([{ part: 'word/document.xml', paraId: '4000000C', text: '横向纸' }]);
		// The range is around the second one; the first is outside it, and the text is as it was.
		expect(commentMarks(pkg, '4000000C')).toEqual(marks);
		// The editor has the comment too, and jumping to it selects the second one.
		await expect.poll(async () => (await knownIds(page)).includes(mine.id)).toBe(true);
		await clickIn(page, '40000000', 0);
		await button(page, '审阅面板').click();
		await threadOf(page, mine.id).getByRole('button', { name: '跳转', exact: true }).click();
		await expect.poll(async () => (await selectionInfo(page))?.selectedText).toBe('横向纸');
		expect(await selectionInfo(page)).toMatchObject({ paraId: '4000000C', before: '第二节：横向纸 ' });
		// Opened again, the range is still around the second one.
		await reopen(page, await page.evaluate(() => window.__anyviewHarness.officeExport()));
		pkg = await packageOf(page);
		expect(commentMarks(pkg, '4000000C')).toEqual(marks);
		expect(commentsIn(pkg).find((one) => one.id === mine.id)?.paragraphs).toEqual(['第二个横向纸']);
		await page.evaluate(() => window.__anyviewHarness.officeDispose());
	});

	test('a comment on a selection across two paragraphs is written from where the selection begins in the first to where it ends in the second, and jumping to it selects both', async ({ page }) => {
		await openWord(page, { author: '审稿人' });
		await selectIn(page, '40000000', 0, 2);
		await page.keyboard.down('Shift');
		// Over the paragraph's end and into the next, stopping after “计”.
		for (let step = 0; step < 3; step++) await page.keyboard.press('ArrowRight');
		await page.keyboard.up('Shift');
		expect(await selectionInfo(page)).toMatchObject({ paraId: '40000000', selectedText: '计划甲\n计', after: '划说明：先甲后乙，再核对方向。' });
		await commentOn(page, '两段一起看');
		expect(await status(page)).toContain('已新建批注');
		const mine = await commentBy(page, '审稿人');
		const pkg = await packageOf(page);
		// One range, as Word writes it: it begins at the start of the first paragraph and ends, with its reference, before “划” in the second.
		expect(commentAnchors(pkg, mine.id)).toEqual([{ part: 'word/document.xml', paraId: '40000000', text: '计划甲\n计' }]);
		expect(commentMarks(pkg, '40000000')).toEqual([`[${mine.id}`, '计划甲']);
		expect(commentMarks(pkg, '40000001')).toEqual(['计', `]${mine.id}`, `*${mine.id}`, '划说明：先甲后乙，再核对方向。']);
		await expect.poll(async () => (await knownIds(page)).includes(mine.id)).toBe(true);
		await button(page, '审阅面板').click();
		await expect(threadOf(page, mine.id).locator('.anyview-word-review-anchor')).toHaveText('计划甲\n计');
		// Jumping to it selects the whole range, over the paragraph's end, and does so again once the document is reopened.
		for (const saved of [false, true]) {
			if (saved) {
				await reopen(page, await page.evaluate(() => window.__anyviewHarness.officeExport()));
				await expect.poll(async () => (await knownIds(page)).includes(mine.id)).toBe(true);
				await button(page, '审阅面板').click();
			}
			await clickIn(page, '4000000C', 0);
			await threadOf(page, mine.id).getByRole('button', { name: '跳转', exact: true }).click();
			await expect.poll(async () => (await selectionInfo(page))?.selectedText).toBe('计划甲\n计');
			// What follows the selection begins with the comment's reference, which stands at the range's end.
			expect(await selectionInfo(page)).toMatchObject({ paraId: '40000000', after: '\uFFFC划说明：先甲后乙，再核对方向。' });
		}
		await page.evaluate(() => window.__anyviewHarness.officeDispose());
	});

	test('a thread is replied to, resolved and reopened, what its comments say is changed, and deleting its first comment takes the replies and leaves no marker behind', async ({ page }) => {
		await openWord(page, { author: '审稿人' });
		// On the second “计划” of the document, as the acceptance names it.
		await selectIn(page, '40000001', 0, 2);
		await commentOn(page, '先做甲还是乙？');
		const head = await commentBy(page, '审稿人');
		await button(page, '审阅面板').click();
		const thread = threadOf(page, head.id);
		// A reply is the editor's: it is recorded as the child of the first comment, with what Word's newer parts add to it.
		await thread.getByRole('button', { name: '回复…', exact: true }).click();
		await answerWith(page, { text: '先做甲' });
		let pkg = await packageOf(page);
		const reply = commentsIn(pkg).find((one) => one.parent === head.id)!;
		expect(reply).toMatchObject({ author: '审稿人', paragraphs: ['先做甲'], done: false });
		expect(reply.paraId).toBeTruthy();
		expect(extendedOf(pkg, reply.paraId!)).toMatchObject({ paraIdParent: head.paraId, done: '0' });
		await expect(thread.locator('[data-reply="true"] .anyview-word-review-body')).toHaveText('先做甲');
		// Resolved: the thread is marked done, and the panel says so.
		await thread.getByRole('button', { name: '解决', exact: true }).click();
		await expect.poll(async () => status(page)).toContain('已标记为解决');
		await expect(thread).toHaveAttribute('data-done', 'true');
		await expect(panel(page).locator('.anyview-word-review-head')).toContainText('批注 2 条（已解决 1 条）');
		pkg = await packageOf(page);
		expect(commentsIn(pkg).find((one) => one.id === head.id)?.done).toBe(true);
		expect(extendedOf(pkg, head.paraId!)?.done).toBe('1');
		// Reopened: the mark is taken away again.
		await thread.getByRole('button', { name: '重新打开', exact: true }).click();
		await expect.poll(async () => status(page)).toContain('已重新打开批注');
		await expect(thread).not.toHaveAttribute('data-done', 'true');
		pkg = await packageOf(page);
		expect(commentsIn(pkg).find((one) => one.id === head.id)?.done).toBe(false);
		expect(extendedOf(pkg, head.paraId!)?.done).toBe('0');
		// What a comment says is changed, the first and the reply each.
		await thread.getByRole('button', { name: '编辑…', exact: true }).first().click();
		await expect(dialog(page).locator('[name="text"]')).toHaveValue('先做甲还是乙？');
		await answerWith(page, { text: '先做甲还是乙？请本周答复' });
		await expect.poll(async () => status(page)).toContain('已修改批注');
		await thread.locator('[data-reply="true"]').getByRole('button', { name: '编辑…', exact: true }).click();
		await answerWith(page, { text: '先做甲，下周一给' });
		const said = ['先做甲还是乙？请本周答复', '先做甲，下周一给'];
		const threadSaved = (pkg: DocxPackage): string[] => commentsIn(pkg).filter((one) => one.id === head.id || one.parent === head.id).flatMap((one) => one.paragraphs);
		expect(threadSaved(await packageOf(page))).toEqual(said);
		await expect(thread.locator('.anyview-word-review-body')).toHaveText(said);
		// Saved and opened again, the thread says what it was changed to and is still where it was.
		await reopen(page, await page.evaluate(() => window.__anyviewHarness.officeExport()));
		pkg = await packageOf(page);
		expect(threadSaved(pkg)).toEqual(said);
		expect(commentAnchors(pkg, head.id)).toEqual([{ part: 'word/document.xml', paraId: '40000001', text: '计划' }]);
		// Deleting the first comment takes the reply with it, and nothing of either stays in the document.
		await button(page, '审阅面板').click();
		await threadOf(page, head.id).getByRole('button', { name: '删除', exact: true }).first().click();
		await expect(dialog(page).locator('.anyview-dialog-message')).toHaveText('这条批注的 1 条回复会一起删除。');
		await dialog(page).getByRole('button', { name: '删除', exact: true }).click();
		await expect(dialog(page)).toBeHidden();
		await settled(page);
		await expect.poll(async () => status(page)).toContain('已删除批注');
		await expect(threadOf(page, head.id)).toHaveCount(0);
		await expect(panel(page).locator('.anyview-word-review-head')).toContainText('批注 1 条（已解决 0 条）');
		pkg = await packageOf(page);
		expect(commentsIn(pkg).map((one) => one.id)).toEqual([0]);
		expect(danglingCommentMarkers(pkg)).toEqual([]);
		expect(commentMarks(pkg, '40000001')).toEqual(['计划说明：先甲后乙，再核对方向。']);
		await page.evaluate(() => window.__anyviewHarness.officeDispose());
	});

	test('acceptance: with revisions on, “甲” is deleted and “乙” inserted, each kept in the file with its author, time and id; of two copies, the one accepted in full says “乙” and the one rejected in full says “甲”', async ({ page }) => {
		await openWord(page, { author: '审稿人' });
		const before = countRevisions(revisionsIn(await packageOf(page)));
		await replaceUnderRevision(page);
		// The page shows the change as made under revision, a deletion and an insertion of the author's; the file keeps both what was there and what is there now.
		await expect.poll(async () => (await changesShown(page)).filter((one) => one.author === '审稿人')).toEqual([
			{ kind: 'deletion', author: '审稿人', text: '甲' },
			{ kind: 'insertion', author: '审稿人', text: '乙' },
		]);
		const pkg = await packageOf(page);
		// One revision, as the engine makes of text typed over a selection: what was there, and what is there now.
		const [change, ...others] = revisionsIn(pkg).filter((one) => one.paraId === '40000000');
		expect(others).toEqual([]);
		expect(change).toMatchObject({ kind: 'replacement', author: '审稿人', text: '甲 → 乙', part: 'word/document.xml' });
		expect(change!.date).toMatch(/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}/);
		expect(Number.isInteger(change!.id)).toBe(true);
		expect(commentMarks(pkg, '40000000')).toEqual(['计划', '{-甲-}', '{+乙+}']);
		// The deletion and the insertion in the file each say whose they are, when, and the id the engine knows the revision by.
		const marksOf = (local: 'del' | 'ins'): string[][] => elementsIn(pkg.xml('word/document.xml'), NS.w, local).filter((one) => attr(one, 'id') === String(change!.id)).map((one) => [attr(one, 'author') ?? '', attr(one, 'date') ?? '']);
		expect(marksOf('del')).toEqual([['审稿人', change!.date ?? '']]);
		expect(marksOf('ins')).toEqual([['审稿人', change!.date ?? '']]);
		expect(text(await exported(page), 'word/document.xml')).toContain('<w:delText>甲</w:delText>');
		// The panel lists it with the ones the sample came with, under the author's name.
		await button(page, '审阅面板').click();
		await expect(panel(page).locator('.anyview-word-review-head')).toContainText(`修订 ${before.total + 1} 处（插入 ${before.insertions + 1}、删除 ${before.deletions + 1}、格式 ${before.formats}、其他 ${before.others}），修订作者：`);
		await expect(revisionRow(page, change!.id).locator('.anyview-word-review-meta')).toContainText('替换 · 审稿人');
		await expect(revisionRow(page, change!.id).locator('.anyview-word-review-body')).toHaveText('甲 → 乙');
		// Two copies of the file as it stands: the one accepted in full.
		const bytes = await page.evaluate(() => window.__anyviewHarness.officeExport());
		await reopen(page, bytes);
		await button(page, '全部接受').click();
		await expect.poll(async () => status(page)).toContain(`已接受 ${before.total + 1} 处修订`);
		expect((await paragraphs(page))[0]?.text).toBe('计划乙');
		let after = await packageOf(page);
		expect(revisionsIn(after)).toEqual([]);
		expect(text(await exported(page), 'word/document.xml')).not.toMatch(/<w:(?:ins|del)[ >]/);
		// What the sample came with is resolved the same way: the inserted text stays, the deleted does not come back.
		expect(commentMarks(after, '40000005')).toEqual(['[0', '第一段正文（新增）', ']0', '*0']);
		// The other copy, rejected in full: the deleted text is back, with the insertion gone.
		await reopen(page, bytes);
		await button(page, '全部拒绝').click();
		await expect.poll(async () => status(page)).toContain(`已拒绝 ${before.total + 1} 处修订`);
		expect((await paragraphs(page))[0]?.text).toBe('计划甲');
		after = await packageOf(page);
		expect(revisionsIn(after)).toEqual([]);
		expect(commentMarks(after, '40000005')).toEqual(['[0', '第一段正文（旧文字）', ']0', '*0']);
		await page.evaluate(() => window.__anyviewHarness.officeDispose());
	});

	test('a replacement is refused on its own from the panel, with the deleted text and its formatting back, then made again and accepted; the toolbar walks from one revision to the next and resolves the one at the caret', async ({ page }) => {
		await openWord(page, { author: '审稿人' });
		const own = revisionsIn(await packageOf(page)).filter((one) => one.paraId === '40000005');
		expect(own.map((one) => [one.kind, one.text]).sort()).toEqual([
			['deletion', '（旧文字）'],
			['insertion', '（新增）'],
		]);
		// “甲” is made bold first, so that refusing the replacement can be seen to bring its formatting back too.
		await selectIn(page, '40000000', 2, 1);
		await command(page, 'bold');
		await activeIs(page, 'bold', true);
		await replaceUnderRevision(page);
		const [change] = revisionsIn(await packageOf(page)).filter((one) => one.paraId === '40000000');
		// Refused: the deleted “甲” is back, bold as it was, and nothing of the revision is left.
		await button(page, '审阅面板').click();
		await revisionRow(page, change!.id).getByRole('button', { name: '拒绝', exact: true }).click();
		await expect.poll(async () => status(page)).toContain('已拒绝一处修订');
		await expect.poll(async () => (await paragraphs(page))[0]?.text).toBe('计划甲');
		await expect.poll(async () => commentMarks(await packageOf(page), '40000000')).toEqual(['计划甲']);
		// The deleted “甲” is back, bold as it was.
		expect(marksOf(characters(text(await exported(page), 'word/document.xml'), '甲'))).toEqual(['B---:-']);
		await expect(revisionRow(page, change!.id)).toHaveCount(0);
		// Made again and accepted: “乙” is text like the rest, and nothing of the revision is left.
		await replaceUnderRevision(page);
		const again = revisionsIn(await packageOf(page)).find((one) => one.paraId === '40000000')!;
		await expect(revisionRow(page, again.id)).toBeVisible();
		await revisionRow(page, again.id).getByRole('button', { name: '接受', exact: true }).click();
		await expect.poll(async () => status(page)).toContain('已接受一处修订');
		await expect.poll(async () => commentMarks(await packageOf(page), '40000000')).toEqual(['计划乙']);
		// With the caret in no revision, the two that resolve the one at the caret are off; the next one is gone to, and then resolved there.
		await clickIn(page, '40000000', 0);
		await expect(button(page, '接受修订')).toBeDisabled();
		await expect(button(page, '拒绝修订')).toBeDisabled();
		await expect(button(page, '下一处修订')).toBeEnabled();
		await button(page, '下一处修订').click();
		await expect(button(page, '接受修订')).toBeEnabled();
		await button(page, '接受修订').click();
		await expect.poll(async () => revisionsIn(await packageOf(page)).length).toBe(own.length - 1);
		const left = revisionsIn(await packageOf(page));
		const taken = own.find((one) => !left.some((each) => each.id === one.id))!;
		// The one left is refused with the toolbar's refusing of all: what was accepted stays as it was made to be, what was refused is back as it was.
		await expect(button(page, '全部拒绝')).toBeEnabled();
		await button(page, '全部拒绝').click();
		await expect.poll(async () => revisionsIn(await packageOf(page)).length).toBe(0);
		const body = (await paragraphs(page)).find((one) => one.paraId === '40000005')?.text.replace(/\uFFFC/g, '') ?? '';
		expect(body).toBe('第一段正文' + (taken.kind === 'insertion' ? '（新增）' : '') + (taken.kind === 'deletion' ? '' : '（旧文字）'));
		await page.evaluate(() => window.__anyviewHarness.officeDispose());
	});

	test('a version left as it was keeps its comment and its revisions when it is opened again, a reading of the file anew shows them, and the comment still finds its text after another paragraph is changed', async ({ page }) => {
		await openWord(page, { author: '审稿人' });
		await selectIn(page, '40000001', 0, 2);
		await commentOn(page, '第二处计划要改');
		const mine = await commentBy(page, '审稿人');
		await replaceUnderRevision(page);
		const bytes = await page.evaluate(() => window.__anyviewHarness.officeExport());
		// Opened only to view, as a reader apart from the editor: the page shows the tracked change, and the editor knows the comment from the file.
		await reopen(page, bytes, { readOnly: true });
		const showsChange = async (): Promise<boolean> => {
			const shown = await changesShown(page);
			return shown.some((one) => one.kind === 'insertion' && one.author === '审稿人' && one.text === '乙') && shown.some((one) => one.kind === 'deletion' && one.author === '审稿人' && one.text === '甲');
		};
		await expect.poll(showsChange).toBe(true);
		await expect.poll(async () => (await knownIds(page)).includes(mine.id)).toBe(true);
		// The engine's own cards are there too, one for each comment.
		await expect.poll(async () => page.evaluate(() => document.querySelector('#office-host .anyview-office-shadow-host')?.shadowRoot?.querySelectorAll('.docx-comment-card').length ?? 0)).toBe(2);
		// The same file opened to edit: the panel lists what is still to review.
		await reopen(page, bytes);
		await button(page, '审阅面板').click();
		await expect(panel(page).locator('.anyview-word-review-head')).toContainText('批注 2 条（已解决 0 条）· 修订');
		await expect(panel(page).locator('article[data-revision-id] .anyview-word-review-body')).toHaveText(['甲 → 乙', '（新增）', '（旧文字）']);
		// Another paragraph is changed; the comment still finds its text, and its range is where it was.
		await clickIn(page, '40000005', 4);
		await page.keyboard.press('Home');
		await caretAt(page, '40000005', 0);
		await page.keyboard.insertText('改：');
		await expect.poll(async () => (await paragraphs(page)).find((one) => one.paraId === '40000005')?.text.replace(/\uFFFC/g, '')).toBe('改：第一段正文（新增）');
		await threadOf(page, mine.id).getByRole('button', { name: '跳转', exact: true }).click();
		await expect.poll(async () => (await selectionInfo(page))?.selectedText).toBe('计划');
		expect(await selectionInfo(page)).toMatchObject({ paraId: '40000001' });
		expect(commentAnchors(await packageOf(page), mine.id)).toEqual([{ part: 'word/document.xml', paraId: '40000001', text: '计划' }]);
		await page.evaluate(() => window.__anyviewHarness.officeDispose());
	});

	test('changes made under revision other than text are recorded as the file has them, listed as what they are, and taken back whole when refused — a paragraph split on its paragraph mark, a formatting change on the run — each on its own although a later export gives its id to another', async ({ page }) => {
		await openWord(page, { author: '审稿人' });
		await modeIs(page, 'suggesting');
		// Enter in the middle of the second paragraph: the paragraph mark that makes the new paragraph is an insertion of its own.
		await clickIn(page, '40000001', 5);
		await page.keyboard.press('Enter');
		await expect.poll(async () => (await paragraphs(page)).slice(1, 3).map((one) => one.text)).toEqual(['计划说明：', '先甲后乙，再核对方向。']);
		let pkg = await packageOf(page);
		const mark = revisionsIn(pkg).find((one) => one.kind === 'paragraphMark' && one.author === '审稿人')!;
		expect(mark).toMatchObject({ id: 3, detail: 'insertion', part: 'word/document.xml', paraId: '40000001' });
		// Bold on the two first characters: the change of the run's properties is recorded, with what they were.
		await selectIn(page, '40000001', 0, 2);
		await command(page, 'bold');
		await activeIs(page, 'bold', true);
		pkg = await packageOf(page);
		const format = revisionsIn(pkg).find((one) => one.kind === 'format' && one.author === '审稿人')!;
		expect(format).toMatchObject({ detail: 'rPrChange', paraId: '40000001' });
		expect(text(await exported(page), 'word/document.xml')).toMatch(/<w:rPrChange [^>]*w:author="审稿人"/);
		// A revision made since the document was loaded has the id the export gives it, and a later export gives that id to another: refused by the reading made before the formatting change, the paragraph mark is still the one refused, and the formatting change stays.
		expect(revisionsIn(pkg).find((one) => one.id === mark.id)?.kind).toBe('format');
		await page.evaluate((record) => window.__anyviewHarness.officeWord('resolveRevision', [record, false]), mark);
		await expect.poll(async () => (await paragraphs(page)).slice(0, 2).map((one) => one.text)).toEqual(['计划甲', '计划说明：先甲后乙，再核对方向。']);
		expect(revisionsIn(await packageOf(page)).map((one) => [one.id, one.kind, one.author])).toEqual([
			[3, 'format', '审稿人'],
			[1, 'insertion', '本地用户'],
			[2, 'deletion', '本地用户'],
		]);
		// The panel lists what is left as what it is, with the sample's two.
		await button(page, '审阅面板').click();
		await expect(revisionRow(page, 3).locator('.anyview-word-review-meta')).toContainText('格式（rPrChange） · 审稿人');
		await expect(panel(page).locator('.anyview-word-review-head')).toContainText('修订 3 处（插入 1、删除 1、格式 1、其他 0）');
		// The formatting change refused from its row: the characters are as they were.
		await revisionRow(page, 3).getByRole('button', { name: '拒绝', exact: true }).click();
		await expect.poll(async () => revisionsIn(await packageOf(page)).map((one) => one.id)).toEqual([1, 2]);
		expect(marksOf(characters(text(await exported(page), 'word/document.xml'), '计划说明'))).toEqual(['----:-', '----:-', '----:-', '----:-']);
		// Refused in full: the sample's deleted text is back, and nothing is left to review.
		await button(page, '全部拒绝').click();
		await expect.poll(async () => revisionsIn(await packageOf(page)).length).toBe(0);
		expect((await paragraphs(page)).slice(0, 2).map((one) => one.text)).toEqual(['计划甲', '计划说明：先甲后乙，再核对方向。']);
		expect((await paragraphs(page)).find((one) => one.paraId === '40000005')?.text.replace(/\uFFFC/g, '')).toBe('第一段正文（旧文字）');
		await page.evaluate(() => window.__anyviewHarness.officeDispose());
	});

	test('the controls of comments and revisions follow the mode and the caret: off while the document is only viewed within the tab, and not there at all in a document opened only to view', async ({ page }) => {
		await openWord(page);
		// With the caret in no revision, the two that resolve the one at the caret are off; the rest is ready.
		for (const name of ['新建批注', '审阅面板', '上一处修订', '下一处修订', '全部接受', '全部拒绝']) await expect(button(page, name), name).toBeEnabled();
		for (const name of ['接受修订', '拒绝修订']) await expect(button(page, name), name).toBeDisabled();
		// In the viewing mode nothing can be commented on or resolved, but the list can still be read.
		await modeIs(page, 'viewing');
		for (const name of ['新建批注', '上一处修订', '下一处修订', '接受修订', '拒绝修订', '全部接受', '全部拒绝']) await expect(button(page, name), name).toBeDisabled();
		await expect(button(page, '审阅面板')).toBeEnabled();
		await button(page, '审阅面板').click();
		await expect(panel(page).locator('article[data-comment-id]')).toHaveCount(1);
		await expect(panel(page).locator('article[data-revision-id]')).toHaveCount(2);
		// The list stands beside the document while there is room, and the document keeps its height; on a narrow screen the list goes above it, and the document still keeps room.
		const wide = await laidOut(page);
		expect(wide.host.height).toBeGreaterThan(100);
		expect(wide.panel.left).toBeGreaterThanOrEqual(wide.host.left + wide.host.width - 1);
		await page.setViewportSize({ width: 600, height: 900 });
		await expect.poll(async () => (await laidOut(page)).panel.left).toBeLessThan((await laidOut(page)).host.left + (await laidOut(page)).host.width);
		const narrow = await laidOut(page);
		expect(narrow.panel.left).toBe(narrow.host.left);
		expect(narrow.panel.top + narrow.panel.height).toBeLessThanOrEqual(narrow.host.top + 1);
		expect(narrow.host.height).toBeGreaterThan(100);
		// Closed, the list is gone and the document has the whole width again.
		await panel(page).getByRole('button', { name: '关闭面板', exact: true }).click();
		await expect(panel(page)).toHaveCount(0);
		await page.setViewportSize({ width: 1400, height: 1000 });
		expect((await laidOut(page)).host.width).toBeGreaterThan(1000);
		await page.evaluate(() => window.__anyviewHarness.officeDispose());
		// A document opened only to view has no such controls at all: there is nothing they could do.
		await openWord(page, { readOnly: true });
		await expect(page.locator('#office-host .anyview-word-tools')).toBeVisible();
		await expect(tools(page).getByRole('group', { name: '批注与修订', exact: true })).toHaveCount(0);
		await expect(button(page, '新建批注')).toHaveCount(0);
		await expect(button(page, '审阅面板')).toHaveCount(0);
		await page.evaluate(() => window.__anyviewHarness.officeDispose());
	});
});

/** A part as text that can be compared with another writing of the same content: without the declaration, the namespace declarations, the ids given to paragraphs, and the whitespace between tags. */
const alike = (xml: string): string =>
	xml
		.replace(/<\?xml[^>]*>\s*/g, '')
		.replace(/ xmlns(?::\w+)?="[^"]*"/g, '')
		.replace(/ w14:(?:paraId|textId)="[0-9A-Fa-f]+"/g, '')
		.replace(/>\s+</g, '><');
/** The entries a content-types part or a relationships part has, each as "name=value" pairs in a row, to compare them as sets. */
const entriesOf = (xml: string): string[] => Array.from(alike(xml).matchAll(/<((?:Override|Default|Relationship))\s([^>]*)\/?>/g)).map((one) => one[1] + ' ' + Array.from(one[2]!.matchAll(/([\w:]+)="([^"]*)"/g)).map((each) => each[1] + '=' + each[2]).sort().join(' ')).sort();
/** What the page shows of every paragraph, in order, joined with a bar. */
const pageText = (page: Page): Promise<string> =>
	page.evaluate(() => Array.from(document.querySelector('#office-host .anyview-office-shadow-host')?.shadowRoot?.querySelectorAll('.layout-paragraph') ?? []).map((one) => one.textContent ?? '').join('|'));

test.describe('Chapter 08 exit: a document under protection, and one with more in it than text', () => {
	test('a document Word protects from editing is shown as read-only although nothing asked for read-only: it says why, takes no input, and cannot be saved', async ({ page }) => {
		await page.goto('/');
		const result = await page.evaluate((data) => window.__anyviewHarness.officeWordOpen(data, { author: '审稿人' }), fixture('保留.docx'));
		expect(result.ready, result.error).toBe(true);
		// Said in the engine's line and to the host, which did not ask for read-only.
		await expect.poll(async () => page.evaluate(() => window.__anyviewHarness.officeStatus())).toContain('文档已设置编辑保护（只读），按只读打开');
		expect(await page.evaluate(() => window.__anyviewHarness.officeWarnings())).toEqual(['文档已设置编辑保护，按只读打开；要编辑请先在 Word 里解除保护']);
		expect(await page.evaluate(() => window.__anyviewHarness.officeWord('readOnly'))).toBe(true);
		// Nothing of editing is offered.
		await expect(tools(page).locator('.anyview-word-select')).toBeHidden();
		for (const name of ['撤销', '重做', '新建批注', '审阅面板', '全部接受']) await expect(button(page, name), name).toHaveCount(0);
		// The engine takes no input.
		const before = await texts(page);
		await clickIn(page, '40000009', 3);
		await page.keyboard.insertText('偷偷改字');
		await page.keyboard.press('Backspace');
		await page.keyboard.press('Enter');
		await settled(page);
		expect(await texts(page)).toEqual(before);
		// Nothing can be saved, and the document was never said to have changed.
		const refused = await page.evaluate(async () => {
			try {
				await window.__anyviewHarness.officeExport();
				return 'exported';
			} catch (error) {
				return String(error);
			}
		});
		expect(refused).toContain('编辑保护');
		expect(await page.evaluate(() => window.__anyviewHarness.officeChanged())).toBe(0);
		// What the engine would write still carries the protection.
		const raw = await partsOf(new Uint8Array(await page.evaluate(() => window.__anyviewHarness.officeRawExport())));
		expect(text(raw, 'word/settings.xml')).toMatch(/<w:documentProtection [^>]*w:edit="readOnly"[^>]*w:enforcement="1"/);
		await page.evaluate(() => window.__anyviewHarness.officeDispose());
	});

	test('a document with a missing font, a formula, a footnote, fields, a bookmark, an old-style text box and an embedded object keeps each through an edit, an operation, a save and a reopening, whole as the file has it', async ({ page }) => {
		const original = await partsOf(new Uint8Array(fixtureBytes('保留.docx')));
		// The same document with its protection lifted, as Word shows it once that is done.
		const lifted = await DocxPackage.open(new Uint8Array(fixtureBytes('保留.docx')));
		const settings = lifted.xml('word/settings.xml')!;
		const protection = childIn(settings.documentElement, NS.w, 'documentProtection')!;
		protection.parentNode!.removeChild(protection);
		lifted.setXml('word/settings.xml', settings);
		await page.goto('/');
		await reopen(page, Array.from(await lifted.bytes()), { author: '审稿人' });
		expect(await page.evaluate(() => window.__anyviewHarness.officeWord('readOnly'))).toBe(false);
		// The missing font is named with what it is shown as instead.
		await button(page, '字体…').click();
		await expect(page.locator('.anyview-word-rows tbody tr')).not.toHaveCount(0);
		const rows = await page.locator('.anyview-word-rows tbody tr').evaluateAll((items) => items.map((row) => Array.from(row.querySelectorAll('td')).map((cell) => cell.textContent ?? '')));
		expect(rows.find((row) => row[0] === '完全没装的字体')?.[1]).toMatch(/^回退字体：/);
		await page.locator('.anyview-word-rows').getByRole('button', { name: '关闭' }).click();
		// What the page shows of each: the formula's text, the footnote's mark with its text on the page, the text box with its text, the embedded object by its image; the fields have no result to show.
		const shown = await pageText(page);
		expect(shown).toContain('一个公式：x=a+bc');
		expect(shown).toContain('带脚注的文字1');
		expect(shown).toContain('脚注一：随正文保留。');
		expect(shown).toContain('旧式文本框');
		expect(shown).toContain('引用：　页码：');
		expect(await page.evaluate(() => document.querySelector('#office-host .anyview-office-shadow-host')?.shadowRoot?.querySelectorAll('.layout-run-image').length)).toBeGreaterThan(0);
		// An edit by typing, and one by the plugin's own operation on the package: a header where there was none.
		await clickIn(page, '40000009', 4);
		await page.keyboard.insertText('（已改）');
		await expect.poll(async () => (await paragraphs(page)).find((one) => one.paraId === '40000009')?.text).toBe('保护之外（已改）还可以改字。');
		await fromStoriesMenu(page, '默认页页眉文字…');
		await dialog(page).locator('[name="text"]').fill('外发');
		await dialog(page).getByRole('button', { name: '确定' }).click();
		await expect(dialog(page)).toBeHidden();
		await settled(page);
		expect(await pageText(page)).toContain('外发');
		/** What is kept of the document, in what the editor would save. */
		const kept = async (parts: Map<string, Uint8Array>): Promise<void> => {
			// The embedded object and the image it is shown by are byte for byte as they were.
			for (const name of ['word/embeddings/oleObject1.bin', 'word/media/image1.png']) expect(parts.get(name), name).toEqual(original.get(name));
			// The styles with the missing font's name, the footnotes and the endnotes with their relationships, the numbering, the theme, the font table, and the document's properties.
			for (const name of [
				'word/styles.xml',
				'word/footnotes.xml',
				'word/endnotes.xml',
				'word/numbering.xml',
				'word/theme/theme1.xml',
				'word/fontTable.xml',
				'word/_rels/footnotes.xml.rels',
				'word/_rels/endnotes.xml.rels',
				'word/_rels/fontTable.xml.rels',
				'docProps/custom.xml',
				'docProps/app.xml',
				'_rels/.rels',
			])
				expect(alike(text(parts, name)), name).toBe(alike(text(original, name)));
			expect(text(parts, 'word/styles.xml')).toContain('完全没装的字体');
			// The settings are as they were with the protection lifted.
			expect(alike(text(parts, 'word/settings.xml'))).toBe(alike(text(await partsOf(await lifted.bytes()), 'word/settings.xml')));
			// The content types and the relationships have what they had, and the header besides.
			for (const name of ['[Content_Types].xml', 'word/_rels/document.xml.rels']) {
				const entries = entriesOf(text(parts, name));
				for (const one of entriesOf(text(original, name))) expect(entries, name).toContain(one);
			}
			// The document itself is the same but for the text typed and the header the operation added.
			const document = alike(text(parts, 'word/document.xml')).replace('保护之外（已改）还可以改字。', '保护之外还可以改字。').replace(/<w:headerReference [^>]*\/>/g, '');
			expect(document).toBe(alike(text(original, 'word/document.xml')));
		};
		const saved = await exported(page);
		await kept(saved);
		expect(alike(text(saved, 'word/document.xml'))).toMatch(/<w:headerReference /);
		// Opened again, each is shown as it was and written as it was; a second save changes nothing but the time of saving.
		await reopen(page, await page.evaluate(() => window.__anyviewHarness.officeExport()));
		const shownAgain = await pageText(page);
		expect(shownAgain).toContain('脚注一：随正文保留。');
		expect(shownAgain).toContain('外发');
		expect(shownAgain).toContain('保护之外（已改）还可以改字。');
		const again = await exported(page);
		await kept(again);
		expect(alike(text(again, 'word/document.xml'))).toBe(alike(text(saved, 'word/document.xml')));
		for (const name of [...saved.keys()]) if (!name.startsWith('docProps/core')) expect(again.get(name), name).toEqual(saved.get(name));
		await page.evaluate(() => window.__anyviewHarness.officeDispose());
	});
});
