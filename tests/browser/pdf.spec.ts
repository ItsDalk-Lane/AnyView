import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { expect, test as base, type Page } from '@playwright/test';
import { TEST_PASSWORD, TEST_OWNER_PASSWORD, encodePng } from '../../scripts/pdf-fixtures.mjs';
import { expectClean, watch, type Watch } from './watch';

/** Every test is recorded from before its first navigation and must end without a failed request or error. */
const test = base.extend<{ watch: Watch }>({
	watch: [async ({ page }, use) => {
		const record = watch(page);
		await use(record);
		expectClean(record);
	}, { auto: true }],
});

const fixture = (name: string) =>
	readFileSync(join(import.meta.dirname, '../fixtures/source', name)).toString('base64');
const base64Of = (bytes: Uint8Array | number[]): string => Buffer.from(bytes as never).toString('base64');
/** A rectangle with its numbers rounded, as the engine reports float precision. */
const rounded = (rect: { x: number; y: number; width: number; height: number }) => ({
	x: Math.round(rect.x),
	y: Math.round(rect.y),
	width: Math.round(rect.width),
	height: Math.round(rect.height),
});

const CONTRACT = '合同.pdf';
/** The independent "ABC" text object of page 1, in page space (points from the top-left). */
const ABC = { from: { x: 96, y: 234 }, to: { x: 158, y: 234 } };

type Point = { x: number; y: number };
type DragOptions = { pageIndex?: number; target?: string; steps?: number };
type OpenOptions = { path?: string; readOnly?: boolean; mobile?: boolean };
type Annotation = { page: number; subtype: string; contents: string | null; rect: unknown; color: string | null; opacity: number | null; reply: boolean };
type Field = { name: string; kind: string; value: string; required: boolean; readOnly: boolean; widgets: number };

const drag = (page: Page, points: Point[], options: DragOptions = {}) =>
	page.evaluate(([p, o]) => window.__anyviewHarness.pdf.drag(p, o), [points, options] as const);
const click = (page: Page, point: Point, options: DragOptions = {}) =>
	page.evaluate(([p, o]) => window.__anyviewHarness.pdf.click(p, o), [point, options] as const);
const idle = (page: Page) => page.evaluate(() => window.__anyviewHarness.pdf.idle());
const tool = (page: Page, name: string) => page.evaluate((n) => window.__anyviewHarness.pdf.clickTool(n), name);
const setTool = (page: Page, name: string) => page.evaluate((n) => window.__anyviewHarness.pdf.tool(n), name);
const answer = (page: Page, values: Record<string, string | boolean> | null) =>
	page.evaluate((v) => window.__anyviewHarness.pdf.answer(v), values);
const confirm = (page: Page, ok = true) => page.evaluate((k) => window.__anyviewHarness.pdf.confirm(k), ok);
const search = (page: Page, text: string) => page.evaluate((t) => window.__anyviewHarness.pdf.search(t), text);
const goTo = async (page: Page, index: number) => {
	await page.evaluate((i) => window.__anyviewHarness.pdf.goTo(i), index);
	await idle(page);
};
const state = (page: Page) => page.evaluate(() => window.__anyviewHarness.pdf.state());
const annotations = (page: Page) => page.evaluate(() => window.__anyviewHarness.pdf.annotations()) as Promise<Annotation[]>;
const fields = (page: Page) => page.evaluate(() => window.__anyviewHarness.pdf.fields()) as Promise<Field[]>;
const pageList = (page: Page) => page.evaluate(() => window.__anyviewHarness.pdf.pageList());
const pageAction = async (page: Page, label: string) => {
	await page.evaluate((l) => window.__anyviewHarness.pdf.pageAction(l), label);
	await idle(page);
};
const pageSelect = (page: Page, indices: number[]) =>
	page.evaluate((list) => window.__anyviewHarness.pdf.pageSelect(list), indices);
const panelText = (page: Page, name: string) =>
	page.evaluate((n) => document.querySelector(`[data-panel="${n}"]`)?.textContent ?? '', name);
const clickChip = (page: Page, text: string) => page.evaluate((t) => {
	const chip = Array.from(document.querySelectorAll<HTMLElement>('.anyview-pdf-object-chip')).find((node) => node.textContent === t);
	if (!chip) throw new Error(`object chip "${text}" missing`);
	chip.click();
}, text);
/** Clicks the button showing `text` inside the elements matching `scope`. */
const clickButton = (page: Page, scope: string, text: string) => page.evaluate(([selector, label]) => {
	const button = Array.from(document.querySelectorAll<HTMLButtonElement>(`${selector} button`)).find((node) => node.textContent === label);
	if (!button) throw new Error(`button "${label}" missing in ${selector}`);
	button.click();
}, [scope, text] as const);
const contentAction = async (page: Page, label: string) => {
	await page.evaluate((l) => window.__anyviewHarness.pdf.contentAction(l), label);
	await idle(page);
};
const objects = (page: Page) => page.evaluate(() => window.__anyviewHarness.pdf.objects());
const status = (page: Page) => page.evaluate(() => window.__anyviewHarness.pdf.status());
const dispose = (page: Page) => page.evaluate(() => window.__anyviewHarness.pdf.dispose());

/** Opens a fresh page of the harness and loads a PDF; requests and errors are recorded by the fixture. */
async function openPdf(page: Page, name = CONTRACT, options: OpenOptions = {}) {
	await page.goto('/');
	const result = await page.evaluate(
		async ([base64, opts]) => window.__anyviewHarness.pdf.open(base64, opts),
		[fixture(name), options] as const,
	);
	return result;
}

const candidateOf = (page: Page) => page.evaluate(() => window.__anyviewHarness.pdf.bytes());
const verifyAgainst = (page: Page, name = CONTRACT) =>
	page.evaluate((base64) => window.__anyviewHarness.pdf.verify(base64), fixture(name));

test.describe('PDF', () => {
	test.describe.configure({ timeout: 120_000 });

	test('D01: the engine worker starts offline, draws pages and releases pictures out of view', async ({ page }) => {
		const result = await openPdf(page);
		expect(result.ready, result.error).toBe(true);
		expect(result.pages).toBe(3);
		const first = await state(page);
		// A fresh view shows the visible pages plus one on each side, not all of them.
		expect(first.images[0]?.shown).toBe(true);
		expect(first.images[0]?.width).toBeGreaterThan(300);
		expect(first.mounted).toBe(2);
		expect(await page.evaluate(() => window.__anyviewErrors)).toEqual([]);

		await goTo(page, 2);
		const last = await state(page);
		expect(last.current).toBe(2);
		expect(last.images[2]?.shown).toBe(true);
		// Leaving the window releases the large picture of page 1.
		expect(last.images[0]?.shown).toBe(false);
		await dispose(page);

		// On a phone-sized view only the current page and its neighbours are kept.
		const grown = await openPdf(page);
		expect(grown.ready, grown.error).toBe(true);
		await pageSelect(page, []);
		await page.evaluate(() => window.__anyviewHarness.pdf.answer({ width: '595', height: '842', count: '5', where: 'end' }));
		await pageAction(page, '插入空白页');
		const eight = await candidateOf(page);
		expect((await pageList(page)).length).toBe(8);
		await dispose(page);
		const mobile = await page.evaluate(
			async (base64) => window.__anyviewHarness.pdf.open(base64, { mobile: true }),
			base64Of(eight.bytes),
		);
		expect(mobile.ready, mobile.error).toBe(true);
		await goTo(page, 4);
		const narrow = await state(page);
		expect(narrow.mounted).toBe(3);
		expect(narrow.images[4]?.shown).toBe(true);
		expect(narrow.images[0]?.shown).toBe(false);
		expect(narrow.images[7]?.shown).toBe(false);
		await dispose(page);
	});

	test('D01: text selection, search and page jumps stay right when the view is turned or zoomed', async ({ page }) => {
		const result = await openPdf(page);
		expect(result.ready, result.error).toBe(true);
		// Page pictures never contain the form fields: the form layer paints them.
		await goTo(page, 2);
		const pixel = await page.evaluate(() => window.__anyviewHarness.pdf.sampleImage(2, { x: 270, y: 127.4 }));
		expect(pixel.slice(0, 3)).toEqual([255, 255, 255]);

		await goTo(page, 0);
		await drag(page, [ABC.from, ABC.to]);
		await idle(page);
		expect(await page.evaluate(() => window.__anyviewHarness.pdf.selectedText())).toBe('ABC');

		// The same drag after a quarter turn of the view selects the same text.
		await page.evaluate(() => window.__anyviewHarness.pdf.rotateView());
		await idle(page);
		await drag(page, [ABC.from, ABC.to]);
		await idle(page);
		expect(await page.evaluate(() => window.__anyviewHarness.pdf.selectedText())).toBe('ABC');

		await page.evaluate(() => window.__anyviewHarness.pdf.rotateView());
		await page.evaluate(() => window.__anyviewHarness.pdf.rotateView());
		await page.evaluate(() => window.__anyviewHarness.pdf.zoom(2));
		await idle(page);
		await drag(page, [ABC.from, ABC.to]);
		await idle(page);
		expect(await page.evaluate(() => window.__anyviewHarness.pdf.selectedText())).toBe('ABC');
		// The view's turn and zoom never reach the file.
		const list = await pageList(page);
		expect(list.map((entry) => entry.rotation)).toEqual([0, 90, 0]);

		expect(await search(page, 'ABC')).toBe(1);
		expect(await search(page, '付款条款')).toBe(1);
		expect(await search(page, '不存在的词')).toBe(0);
		// The hit of the rotated page is found where its page now is.
		expect(await search(page, 'ROTATED')).toBe(1);
		expect(await page.evaluate(() => window.__anyviewHarness.pdf.hitPage())).toBe(1);
		await dispose(page);
	});

	test('D02: markup, notes, replies, shapes, ink and free text are native annotations with history', async ({ page }) => {
		const result = await openPdf(page);
		expect(result.ready, result.error).toBe(true);

		// Search hit → highlight, the simplest path.
		await search(page, 'ROTATED');
		await page.evaluate(() => window.__anyviewHarness.pdf.hitHighlight());
		await idle(page);
		let marks = await annotations(page);
		expect(marks.filter((item) => item.subtype === 'highlight').map((item) => item.page)).toEqual([1]);

		// Dragging with each markup tool marks the dragged text.
		for (const name of ['highlight', 'underline', 'strikeout', 'squiggly']) {
			await tool(page, name);
			await drag(page, [ABC.from, ABC.to]);
			await idle(page);
		}
		marks = await annotations(page);
		expect(marks.map((item) => item.subtype).filter((kind) => kind !== 'text').sort())
			.toEqual(['highlight', 'highlight', 'squiggly', 'strikeout', 'underline']);
		expect(marks.filter((item) => item.page === 0)).toHaveLength(4);

		// A note, then a reply to it. The sample's own note is on page 3, so the
		// first note hit on page 1 is the new one.
		await tool(page, 'note');
		await answer(page, { contents: '请核对付款金额' });
		await click(page, { x: 300, y: 300 });
		await idle(page);
		marks = await annotations(page);
		expect(marks.find((item) => item.subtype === 'text' && item.contents === '请核对付款金额')?.page).toBe(0);
		await setTool(page, 'select');
		await click(page, { x: 305, y: 305 }, { target: '.anyview-pdf-annot-hit.is-text' });
		expect(await page.evaluate(() => window.__anyviewHarness.pdf.selectedAnnotation())).toBe('selected');
		await answer(page, { contents: '已核对' });
		await page.evaluate(() => window.__anyviewHarness.pdf.annotAction('回复'));
		await idle(page);
		marks = await annotations(page);
		expect(marks.filter((item) => item.reply)).toHaveLength(1);

		// Move the note by dragging its hit area.
		await drag(page, [{ x: 305, y: 305 }, { x: 345, y: 325 }], { target: '.anyview-pdf-annot-hit.is-text' });
		await idle(page);
		marks = await annotations(page);
		const moved = marks.find((item) => item.contents === '请核对付款金额')?.rect as { x: number; y: number };
		expect(Math.round(moved.x)).toBe(288 + 40);
		expect(Math.round(moved.y)).toBe(288 + 20);

		// Colour and opacity of the highlight on "ABC".
		await click(page, ABC.from, { target: '.anyview-pdf-annot-hit.is-highlight' });
		await page.evaluate(() => {
			const input = document.querySelector<HTMLInputElement>('.anyview-pdf-color-input');
			if (!input) throw new Error('colour input missing');
			input.value = '#ff0000';
			input.dispatchEvent(new Event('change', { bubbles: true }));
		});
		await idle(page);
		await page.evaluate(() => {
			const range = document.querySelector<HTMLInputElement>('.anyview-pdf-opacity input');
			if (!range) throw new Error('opacity input missing');
			range.value = '0.5';
			range.dispatchEvent(new Event('change', { bubbles: true }));
		});
		await idle(page);
		marks = await annotations(page);
		const painted = marks.filter((item) => item.subtype === 'highlight' && item.page === 0);
		expect(painted.some((item) => item.color === '#ff0000')).toBe(true);
		expect(painted.some((item) => item.opacity === 0.5)).toBe(true);

		// Shapes and ink: one annotation per gesture.
		await tool(page, 'square');
		await drag(page, [{ x: 80, y: 500 }, { x: 180, y: 560 }]);
		await tool(page, 'line');
		await drag(page, [{ x: 400, y: 100 }, { x: 480, y: 160 }]);
		await tool(page, 'ink');
		await drag(page, [{ x: 200, y: 600 }, { x: 220, y: 610 }, { x: 240, y: 590 }, { x: 260, y: 620 }]);
		await tool(page, 'freetext');
		await answer(page, { contents: '自由文本内容', fontSize: '14' });
		await drag(page, [{ x: 380, y: 420 }, { x: 540, y: 470 }]);
		await idle(page);
		marks = await annotations(page);
		const kinds = marks.map((item) => item.subtype);
		for (const kind of ['square', 'line', 'ink', 'free-text']) expect(kinds).toContain(kind);
		expect(marks.filter((item) => item.subtype === 'ink')).toHaveLength(1);
		expect(marks.find((item) => item.subtype === 'free-text')?.contents).toBe('自由文本内容');

		// Resize the square from its south-east handle.
		await setTool(page, 'select');
		await click(page, { x: 130, y: 530 }, { target: '.anyview-pdf-annot-hit.is-square' });
		await drag(page, [{ x: 180, y: 560 }, { x: 230, y: 620 }], { target: '.anyview-pdf-annot-handle.is-se' });
		await idle(page);
		marks = await annotations(page);
		const square = marks.find((item) => item.subtype === 'square')?.rect as { width: number; height: number };
		expect(Math.round(square.width)).toBe(150);
		expect(Math.round(square.height)).toBe(120);

		// Deleting the note takes its reply with it, in one undoable step.
		const before = await page.evaluate(() => window.__anyviewHarness.pdf.changes());
		await click(page, { x: 345, y: 325 }, { target: '.anyview-pdf-annot-hit.is-text' });
		await confirm(page, true);
		await page.evaluate(() => window.__anyviewHarness.pdf.annotAction('删除'));
		await idle(page);
		marks = await annotations(page);
		expect(marks.filter((item) => item.subtype === 'text')).toHaveLength(1);
		await page.evaluate(() => window.__anyviewHarness.pdf.undo());
		await idle(page);
		marks = await annotations(page);
		// Both notes come back: the deleted one and its reply.
		expect(marks.filter((item) => item.subtype === 'text')).toHaveLength(3);
		expect(await page.evaluate(() => window.__anyviewHarness.pdf.changes())).toBeGreaterThan(before);

		// The list panel locates an annotation.
		await page.evaluate(() => window.__anyviewHarness.pdf.panel('annotations'));
		const listed = await page.evaluate(() => Array.from(document.querySelectorAll('[data-panel="annotations"] .anyview-pdf-list-item')).map((node) => node.textContent ?? ''));
		expect(listed.some((text) => text.includes('请核对付款金额'))).toBe(true);
		expect(listed.some((text) => text.includes('已核对'))).toBe(true);
		await page.evaluate(() => {
			const item = Array.from(document.querySelectorAll<HTMLElement>('[data-panel="annotations"] .anyview-pdf-list-item')).find((node) => node.textContent?.includes('已核对'));
			if (!item) throw new Error('list item missing');
			item.click();
		});

		// Annotation edits leave the page order alone, and the candidate verifies as safe.
		const list = await pageList(page);
		expect(list.map((entry) => entry.rotation)).toEqual([0, 90, 0]);
		const candidate = await candidateOf(page);
		expect(candidate.changedParts).toEqual(['annotate']);
		expect(candidate.writeMode).toBe('in-place');
		expect(await verifyAgainst(page)).toEqual({ kind: 'safe', reasons: [] });
		await dispose(page);
	});

	test('D02: form fields are filled through real controls; fields can be made, moved, renamed and removed', async ({ page }) => {
		const result = await openPdf(page);
		expect(result.ready, result.error).toBe(true);
		const initial = await fields(page);
		expect(initial.map((field) => field.name)).toEqual(['customer.name', 'agree', 'plan', 'notes']);
		expect(initial.find((field) => field.name === 'customer.name')?.value).toBe('李明');
		// The form is on page 3; its controls exist once the page is in view.
		await goTo(page, 2);
		const control = await page.evaluate(() => window.__anyviewHarness.pdf.fieldControl('customer.name'));
		expect(control.disabled).toBe(false);

		await page.evaluate(() => window.__anyviewHarness.pdf.setField('customer.name', '王小明'));
		await page.evaluate(() => window.__anyviewHarness.pdf.setField('agree', ''));
		await page.evaluate(() => window.__anyviewHarness.pdf.setField('plan', '乙'));
		await idle(page);
		let current = await fields(page);
		expect(current.find((field) => field.name === 'customer.name')?.value).toBe('王小明');
		expect(current.find((field) => field.name === 'agree')?.value).toBe('true');
		expect(current.find((field) => field.name === 'plan')?.value).toBe('乙');
		// No appearance trouble was reported.
		expect(await page.evaluate(() => window.__anyviewHarness.pdf.warnings())).toEqual([]);

		// Text typed but not committed is written before the file is exported.
		await page.evaluate(() => window.__anyviewHarness.pdf.typeField('notes', '尚未提交的备注'));
		const candidate = await candidateOf(page);
		current = await fields(page);
		expect(current.find((field) => field.name === 'notes')?.value).toBe('尚未提交的备注');
		expect([...candidate.changedParts].sort()).toEqual(['forms']);
		expect(candidate.bytes.slice(0, 4)).toEqual([0x25, 0x50, 0x44, 0x46]);
		// The Chinese fallback font is embedded as a subset, not whole.
		expect(candidate.bytes.length).toBeLessThan(400_000);

		// New choice field: pick a kind, drag its place on page 3, name it.
		await goTo(page, 2);
		await page.evaluate(() => window.__anyviewHarness.pdf.panel('forms'));
		await page.evaluate(() => {
			const select = document.querySelector<HTMLSelectElement>('.anyview-pdf-field-kind-select');
			if (!select) throw new Error('kind select missing');
			select.value = 'combobox';
			select.dispatchEvent(new Event('change', { bubbles: true }));
		});
		await clickButton(page, '[data-panel="forms"]', '新建字段');
		await answer(page, { name: '交付方式', options: '自提=1\n快递=2', required: true, readOnly: false });
		await drag(page, [{ x: 60, y: 470 }, { x: 220, y: 500 }], { pageIndex: 2 });
		await idle(page);
		current = await fields(page);
		const createdField = current.find((field) => field.name === '交付方式');
		expect(createdField?.kind).toBe('combobox');
		expect(createdField?.required).toBe(true);
		// The engine keeps the widget's rectangle with float precision.
		const placed = await page.evaluate(() => window.__anyviewHarness.pdf.fieldWidgets('交付方式'));
		expect(placed.map(rounded)).toEqual([{ x: 60, y: 470, width: 160, height: 30 }]);

		// Rename, then move the widget with the field tool.
		await answer(page, { name: '配送方式' });
		await page.evaluate(() => window.__anyviewHarness.pdf.fieldAction('交付方式', '重命名'));
		await idle(page);
		current = await fields(page);
		expect(current.some((field) => field.name === '配送方式')).toBe(true);
		expect(current.some((field) => field.name === '交付方式')).toBe(false);
		await setTool(page, 'field');
		await drag(page, [{ x: 120, y: 485 }, { x: 150, y: 505 }], { pageIndex: 2, target: '.anyview-pdf-widget-hit[data-field="配送方式"]' });
		await idle(page);
		const moved = await page.evaluate(() => window.__anyviewHarness.pdf.fieldWidgets('配送方式'));
		expect(Math.round(moved[0]?.x ?? 0)).toBe(90);
		expect(Math.round(moved[0]?.y ?? 0)).toBe(490);

		// Fill the new combo through its control, then delete it.
		await setTool(page, 'select');
		await page.evaluate(() => window.__anyviewHarness.pdf.setField('配送方式', '2'));
		await idle(page);
		current = await fields(page);
		expect(current.find((field) => field.name === '配送方式')?.value).toBe('2');
		await confirm(page, true);
		await page.evaluate(() => window.__anyviewHarness.pdf.fieldAction('配送方式', '删除'));
		await idle(page);
		current = await fields(page);
		expect(current.some((field) => field.name === '配送方式')).toBe(false);

		// Reset restores the file's defaults: the sample's fields declare none, so
		// reset clears them, as a PDF reader's reset does.
		await confirm(page, true);
		await clickButton(page, '[data-panel="forms"]', '重置全部为默认值');
		await idle(page);
		current = await fields(page);
		expect(current.find((field) => field.name === 'plan')?.value).toBe('');
		expect(current.find((field) => field.name === 'agree')?.value).toBe('false');
		expect(current.find((field) => field.name === 'customer.name')?.value).toBe('');

		// Fill one field again so the saved file carries a typed value.
		await page.evaluate(() => window.__anyviewHarness.pdf.setField('customer.name', '王小明'));
		await idle(page);

		// The saved file carries the values; it verifies, and opening it again shows them.
		const saved = await candidateOf(page);
		expect(await verifyAgainst(page)).toEqual({ kind: 'safe', reasons: [] });
		const reopened = await page.evaluate(async (base64) => {
			window.__anyviewHarness.pdf.dispose();
			const opened = await window.__anyviewHarness.pdf.open(base64);
			const values = opened.ready ? window.__anyviewHarness.pdf.fields() : [];
			return { opened, values };
		}, base64Of(saved.bytes));
		expect(reopened.opened.ready, reopened.opened.error).toBe(true);
		expect((reopened.values as Field[]).find((field) => field.name === 'customer.name')?.value).toBe('王小明');
		await dispose(page);
	});

	test('D03: pages are reordered, rotated, copied, inserted, deleted, extracted and split by reference', async ({ page }) => {
		const result = await openPdf(page);
		expect(result.ready, result.error).toBe(true);
		expect((await pageList(page)).map((entry) => entry.rotation)).toEqual([0, 90, 0]);
		expect(await page.evaluate(() => window.__anyviewHarness.pdf.outline())).toEqual(['封面', '付款条款', '签署页']);
		expect(await page.evaluate(() => window.__anyviewHarness.pdf.pageNotice())).toBe('');

		// Move page 3 in front of page 1, one step at a time: the title page is now
		// second, and its bookmark follows it.
		await pageSelect(page, [2]);
		await pageAction(page, '上移');
		expect(await search(page, '合成合同')).toBe(1);
		expect(await page.evaluate(() => window.__anyviewHarness.pdf.hitPage())).toBe(0);
		await pageAction(page, '上移');
		expect((await pageList(page)).map((entry) => entry.rotation)).toEqual([0, 0, 90]);
		expect(await search(page, '合成合同')).toBe(1);
		expect(await page.evaluate(() => window.__anyviewHarness.pdf.hitPage())).toBe(1);
		await page.evaluate(() => window.__anyviewHarness.pdf.outlineClick('封面'));
		await idle(page);
		expect((await state(page)).current).toBe(1);
		await page.evaluate(() => window.__anyviewHarness.pdf.outlineClick('签署页'));
		await idle(page);
		expect((await state(page)).current).toBe(0);

		// Turn the page that was rotated 90° by another quarter turn.
		await pageSelect(page, [2]);
		await pageAction(page, '右转90°');
		expect((await pageList(page)).map((entry) => entry.rotation)).toEqual([0, 0, 180]);

		// Copy the first page: its form fields come along under new names.
		await pageSelect(page, [0]);
		await confirm(page, true);
		await pageAction(page, '复制');
		expect((await pageList(page)).length).toBe(4);
		expect((await fields(page)).map((field) => field.name)).toContain('customer_2.name');
		// Deleting every page is not offered.
		await pageSelect(page, [0, 1, 2, 3]);
		expect(await page.evaluate(() => (document.querySelector('[data-page-action="删除"]') as HTMLButtonElement).disabled)).toBe(true);

		// Delete the copy; the dialog names what goes with it.
		await pageSelect(page, [3]);
		await confirm(page, true);
		await pageAction(page, '删除');
		expect((await pageList(page)).length).toBe(3);
		expect(await page.evaluate(() => window.__anyviewHarness.pdf.lastDialogTitle())).toBe('删除页面');
		expect((await fields(page)).map((field) => field.name)).toEqual(['customer.name', 'agree', 'plan', 'notes']);

		// Blank pages of a given size, then another PDF from the vault.
		await answer(page, { width: '300', height: '200', count: '2', where: 'end' });
		await pageAction(page, '插入空白页');
		expect((await pageList(page)).length).toBe(5);
		const blank = (await pageList(page))[4]!;
		expect([blank.width, blank.height, blank.rotation]).toEqual([300, 200, 0]);
		await page.evaluate(
			([path, base64]) => {
				const pdf = window.__anyviewHarness.pdf;
				pdf.pickable(path, base64);
				pdf.pick(path);
			},
			['资料/附页.pdf', fixture(CONTRACT)] as const,
		);
		await answer(page, { where: 'end' });
		await pageAction(page, '插入PDF');
		expect((await pageList(page)).length).toBe(8);
		expect((await fields(page)).length).toBe(8);

		// Extraction and splitting write new files and leave the document as it is.
		const before = (await pageList(page)).length;
		await pageSelect(page, [1]);
		await answer(page, { path: '资料/合同-提取.pdf' });
		await pageAction(page, '提取为新文件');
		expect(await page.evaluate(() => window.__anyviewHarness.pdf.created())).toEqual([{ path: '资料/合同-提取.pdf', size: expect.any(Number) }]);
		const extracted = await page.evaluate(() => window.__anyviewHarness.pdf.createdBytes('资料/合同-提取.pdf'));
		expect(extracted.slice(0, 4)).toEqual([0x25, 0x50, 0x44, 0x46]);
		await answer(page, { mode: 'range', at: '3' });
		await pageAction(page, '拆分');
		const names = (await page.evaluate(() => window.__anyviewHarness.pdf.created())).map((file) => file.path);
		expect(names).toEqual(['资料/合同-提取.pdf', '资料/合同-拆分-1.pdf', '资料/合同-拆分-2.pdf']);
		expect((await pageList(page)).length).toBe(before);

		// A name that is taken is asked again, never overwritten.
		await pageSelect(page, [0]);
		await answer(page, { path: '资料/合同-提取.pdf' });
		await answer(page, { path: '资料/合同-提取-二.pdf' });
		await pageAction(page, '提取为新文件');
		expect((await page.evaluate(() => window.__anyviewHarness.pdf.created())).map((file) => file.path)).toContain('资料/合同-提取-二.pdf');

		const candidate = await candidateOf(page);
		expect(candidate.changedParts).toEqual(['pages']);
		expect((await verifyAgainst(page)).kind).toBe('safe');
		await dispose(page);
	});

	test('D04/D05: original text and pictures are rewritten in the editing worker and read back before they replace anything', async ({ page }) => {
		const result = await openPdf(page);
		expect(result.ready, result.error).toBe(true);
		await tool(page, 'content');
		await idle(page);
		expect((await state(page)).tool).toBe('content');
		// The object list is the tool's panel; reading the page's objects is async.
		await page.evaluate(() => window.__anyviewHarness.pdf.panel('content'));
		await idle(page);
		let chips = await objects(page);
		expect(chips.find((chip) => chip.text === 'ABC')?.kind).toBe('text');
		expect(chips.some((chip) => chip.kind === 'image')).toBe(true);
		await page.evaluate(() => window.__anyviewHarness.pdf.panel('content'));

		// ABC → XYZ: search and the object list both read the new text.
		await clickChip(page, 'ABC');
		await answer(page, { text: 'XYZ' });
		await contentAction(page, '改文字');
		expect(await status(page)).toBe('修改文字完成');
		expect(await search(page, 'XYZ')).toBe(1);
		expect(await search(page, 'ABC')).toBe(0);
		chips = await objects(page);
		expect(chips.some((chip) => chip.text === 'XYZ')).toBe(true);
		expect(chips.some((chip) => chip.text === 'ABC')).toBe(false);
		// Other pages, the form and the sample's own note came through the rewrite.
		expect((await fields(page)).length).toBe(4);
		expect(await search(page, '付款条款')).toBe(1);
		expect((await annotations(page)).length).toBe(1);
		const candidate = await candidateOf(page);
		expect(candidate.changedParts).toContain('content:7');
		expect((await verifyAgainst(page)).kind).toBe('safe');

		// Undo returns to the instance before the rewrite; redo applies it again.
		await page.evaluate(() => window.__anyviewHarness.pdf.undo());
		await idle(page);
		expect(await search(page, 'ABC')).toBe(1);
		await page.evaluate(() => window.__anyviewHarness.pdf.redo());
		await idle(page);
		expect(await search(page, 'XYZ')).toBe(1);

		// Insert text with the bundled Chinese font.
		await contentAction(page, '插入文字');
		await answer(page, { text: '新增说明', size: '12', color: '#112233' });
		await click(page, { x: 300, y: 430 });
		await idle(page);
		expect(await status(page)).toBe('插入文字完成');
		expect(await search(page, '新增说明')).toBe(1);

		// Replace the page's picture: "whole picture" and "fill the area" are the two outcomes.
		const red = base64Of(encodePng(64, 48, () => [200, 30, 30]));
		const blue = base64Of(encodePng(80, 20, () => [30, 30, 200]));
		await page.evaluate(
			([paths, images]) => {
				const pdf = window.__anyviewHarness.pdf;
				paths.forEach((path, index) => pdf.pickable(path, images[index]!));
			},
			[['资料/红色.png', '资料/蓝色.png'], [red, blue]] as const,
		);
		await clickChip(page, '图片 96×64');
		await page.evaluate(() => window.__anyviewHarness.pdf.pick('资料/红色.png'));
		await answer(page, { fit: 'contain' });
		await contentAction(page, '替换图片');
		expect(await status(page)).toBe('替换图片完成');
		chips = await objects(page);
		expect(chips.some((chip) => chip.kind === 'image' && chip.text === '图片 64×48')).toBe(true);
		expect(chips.some((chip) => chip.text === '图片 96×64')).toBe(false);

		await clickChip(page, '图片 64×48');
		await contentAction(page, '放大');
		expect(await status(page)).toBe('放大图片完成');
		await clickChip(page, '图片 64×48');
		await contentAction(page, '旋转90°');
		expect(await status(page)).toBe('旋转图片完成');

		await contentAction(page, '插入图片');
		await page.evaluate(() => window.__anyviewHarness.pdf.pick('资料/蓝色.png'));
		await answer(page, { fit: 'cover' });
		await drag(page, [{ x: 60, y: 460 }, { x: 250, y: 560 }]);
		await idle(page);
		expect(await status(page)).toBe('插入图片完成');
		chips = await objects(page);
		expect(chips.filter((chip) => chip.kind === 'image')).toHaveLength(2);

		// Move a text object by dragging its box.
		const xyz = (await objects(page)).find((chip) => chip.text === 'XYZ');
		expect(xyz).toBeDefined();
		await drag(page, [{ x: 126, y: 234 }, { x: 156, y: 254 }], { target: `.anyview-pdf-object[data-object="${xyz!.index}"]` });
		await idle(page);
		expect(await status(page)).toBe('移动对象完成');

		// Remove the inserted text.
		await clickChip(page, '新增说明');
		await confirm(page, true);
		await contentAction(page, '删除文字');
		expect(await status(page)).toBe('移除对象完成');
		expect(await search(page, '新增说明')).toBe(0);
		expect(await search(page, 'XYZ')).toBe(1);

		// Font size and colour of a text object.
		await clickChip(page, 'XYZ');
		await answer(page, { size: '18' });
		await contentAction(page, '字号');
		expect(await status(page)).toBe('修改字号完成');
		await clickChip(page, 'XYZ');
		await answer(page, { color: '#aa0000' });
		await contentAction(page, '颜色');
		expect(await status(page)).toBe('修改文字颜色完成');

		// Leaving the tool clears the object boxes.
		await contentAction(page, '退出');
		expect((await state(page)).tool).toBe('select');
		expect(await page.evaluate(() => document.querySelectorAll('.anyview-pdf-object').length)).toBe(0);
		const final = await candidateOf(page);
		expect(final.changedParts.filter((part) => part.startsWith('content:'))).toEqual(['content:7']);
		expect((await verifyAgainst(page)).kind).toBe('safe');
		await dispose(page);
	});

	test('D01: encrypted, restricted, signed, damaged, disguised, scanned and clipped files behave within their limits', async ({ page }) => {
		// A wrong opening secret is asked for again; the right one opens the file.
		await page.goto('/');
		let opened = await page.evaluate(
			async ([base64, right]) => {
				const pdf = window.__anyviewHarness.pdf;
				pdf.secret('not-the-opening-secret');
				pdf.secret(right);
				return pdf.open(base64);
			},
			[fixture('边界/加密.pdf'), TEST_OWNER_PASSWORD] as const,
		);
		expect(opened.ready, opened.error).toBe(true);
		expect((await fields(page)).length).toBe(4);
		await search(page, 'ABC');
		await page.evaluate(() => window.__anyviewHarness.pdf.hitHighlight());
		await idle(page);
		expect((await annotations(page)).filter((item) => item.subtype === 'highlight').length).toBe(1);
		// The saved file is still protected: it does not open without the secret.
		const saved = await candidateOf(page);
		opened = await page.evaluate(async (base64) => {
			const pdf = window.__anyviewHarness.pdf;
			pdf.dispose();
			pdf.secret('still-not-the-secret');
			pdf.secret('nope');
			pdf.secret('nope-again');
			return pdf.open(base64);
		}, base64Of(saved.bytes));
		expect(opened.ready).toBe(false);
		expect(opened.error).toContain('密码');
		// And the candidate verifies because its secret is kept beside it in memory.
		opened = await page.evaluate(
			async ([base64, right]) => {
				const pdf = window.__anyviewHarness.pdf;
				pdf.dispose();
				pdf.secret(right);
				return pdf.open(base64);
			},
			[base64Of(saved.bytes), TEST_OWNER_PASSWORD] as const,
		);
		expect(opened.ready, opened.error).toBe(true);
		expect((await annotations(page)).filter((item) => item.subtype === 'highlight').length).toBe(1);
		// The sample grants no editing right to its reading secret: the tools stay off.
		opened = await page.evaluate(
			async ([base64, reading]) => {
				const pdf = window.__anyviewHarness.pdf;
				pdf.dispose();
				pdf.secret(reading);
				return pdf.open(base64);
			},
			[fixture('边界/加密.pdf'), TEST_PASSWORD] as const,
		);
		expect(opened.ready, opened.error).toBe(true);
		expect(await page.evaluate(() => window.__anyviewHarness.pdf.toolDisabled('highlight'))).toBe(true);
		await goTo(page, 2);
		expect((await page.evaluate(() => window.__anyviewHarness.pdf.fieldControl('customer.name'))).disabled).toBe(true);
		// Giving up leaves the file unopened and nothing behind.
		opened = await page.evaluate(async (base64) => {
			const pdf = window.__anyviewHarness.pdf;
			pdf.dispose();
			pdf.secret(null);
			return pdf.open(base64);
		}, fixture('边界/加密.pdf'));
		expect(opened.ready).toBe(false);
		expect(opened.error).toContain('密码');
		await dispose(page);

		// Restricted: reading is allowed, changing is not; the controls say so.
		opened = await openPdf(page, '边界/受限.pdf');
		expect(opened.ready, opened.error).toBe(true);
		await goTo(page, 2);
		expect(await page.evaluate(() => window.__anyviewHarness.pdf.toolDisabled('highlight'))).toBe(true);
		expect(await page.evaluate(() => window.__anyviewHarness.pdf.toolDisabled('field'))).toBe(true);
		expect((await page.evaluate(() => window.__anyviewHarness.pdf.fieldControl('customer.name'))).disabled).toBe(true);
		await page.evaluate(() => window.__anyviewHarness.pdf.panel('pages'));
		expect(await page.evaluate(() => window.__anyviewHarness.pdf.pageNotice())).toContain('不允许整理页面');
		await pageSelect(page, [0]);
		expect(await page.evaluate(() => (document.querySelector('[data-page-action="上移"]') as HTMLButtonElement).disabled)).toBe(true);
		await dispose(page);

		// Signed: editing is possible, but the file may only be saved as a copy.
		opened = await openPdf(page, '边界/签名.pdf');
		expect(opened.ready, opened.error).toBe(true);
		expect((await page.evaluate(() => window.__anyviewHarness.pdf.warnings())).join(' ')).toContain('数字签名');
		await search(page, 'ABC');
		await page.evaluate(() => window.__anyviewHarness.pdf.hitHighlight());
		await idle(page);
		const signed = await candidateOf(page);
		expect(signed.writeMode).toBe('copy-only');
		const verdict = await page.evaluate((base64) => window.__anyviewHarness.pdf.verify(base64), fixture('边界/签名.pdf'));
		expect(verdict.kind).toBe('copy-only');
		await dispose(page);

		// Read-only preview offers no editing tool.
		opened = await openPdf(page, CONTRACT, { readOnly: true });
		expect(opened.ready, opened.error).toBe(true);
		expect(await page.evaluate(() => window.__anyviewHarness.pdf.toolDisabled('highlight'))).toBe(true);
		await dispose(page);

		// Damaged and disguised files are refused up front, by the handler itself.
		const preview = (name: string) => page.evaluate((base64) => window.__anyviewHarness.pdf.preview(base64), fixture(name));
		const damaged = await preview('边界/损坏.pdf');
		expect(damaged.ok).toBe(false);
		expect(damaged.error).toMatch(/无法打开|损坏/);
		const disguised = await preview('边界/伪装.pdf');
		expect(disguised.ok).toBe(false);
		expect(disguised.error).toContain('不是 PDF');
		await dispose(page);

		// A scanned page is a picture: no text to edit, and nothing pretends otherwise.
		opened = await openPdf(page, '边界/扫描页.pdf');
		expect(opened.ready, opened.error).toBe(true);
		await tool(page, 'content');
		await idle(page);
		await page.evaluate(() => window.__anyviewHarness.pdf.panel('content'));
		await idle(page);
		expect(await panelText(page, 'content')).toContain('扫描');
		expect((await objects(page)).filter((chip) => chip.kind === 'text')).toHaveLength(0);
		await dispose(page);

		// An object inside a clipping path is shown but not offered for rewriting.
		opened = await openPdf(page, '边界/裁剪.pdf');
		expect(opened.ready, opened.error).toBe(true);
		await tool(page, 'content');
		await idle(page);
		await page.evaluate(() => window.__anyviewHarness.pdf.panel('content'));
		await idle(page);
		// Listed in reading order, top of the page first.
		expect((await objects(page)).map((chip) => chip.text)).toEqual(['CLIPPED', 'PLAIN']);
		await clickChip(page, 'CLIPPED');
		expect(await panelText(page, 'content')).toContain('剪裁');
		expect(await page.evaluate(() => Array.from(document.querySelectorAll('.anyview-pdf-object-details button')).map((button) => button.textContent))).not.toContain('改文字');
		await clickChip(page, 'PLAIN');
		expect(await page.evaluate(() => Array.from(document.querySelectorAll('.anyview-pdf-object-details button')).map((button) => button.textContent))).toContain('改文字');
		await dispose(page);
	});
});
