/**
 * What the spreadsheet tests share: the sample opened the way a tab shows it,
 * the engine's grid by its own elements, and the workbook's document through
 * the harness.
 */
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { expect, test as base, type Locator, type Page } from '@playwright/test';
import { Uint8ArrayReader, Uint8ArrayWriter, ZipReader } from '@zip.js/zip.js';
import { expectClean, watch, type Watch } from './watch';

export { expect };

export const fixtureBytes = (name: string): Buffer => readFileSync(join(import.meta.dirname, '../fixtures/source', name));
export const fixture = (name: string): string => fixtureBytes(name).toString('base64');

/** Every test is recorded from before its first navigation and must end without a failed request or error. */
export const test = base.extend<{ watch: Watch }>({
	watch: [async ({ page }, use) => {
		const record = watch(page);
		await use(record);
		expectClean(record);
	}, { auto: true }],
});

test.use({ viewport: { width: 1400, height: 1000 } });

export type SheetInfo = { index: number; id: string; name: string; visibility: string; editable: boolean };
/** A cell by row and column, from 0 as the engine counts them. */
export type Point = { row: number; column: number };
/** A rectangle of cells by its first and last cell. */
export type Rect = { first: Point; last: Point };
export type CellRead = { a1: string; row: number; column: number; value: { kind: string; value?: unknown }; formula: string | null; displayText: string };
export type Selection = [sheet: string, firstRow: number, firstColumn: number, lastRow: number, lastColumn: number];
export type Box = { x: number; y: number; width: number; height: number };

/** Every part of a container, by name. */
export async function partsOf(bytes: Uint8Array): Promise<Map<string, Uint8Array>> {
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

export const textOf = (parts: Map<string, Uint8Array>, name: string): string => new TextDecoder().decode(parts.get(name) ?? new Uint8Array());

/** Whether two byte strings say the same. */
export function sameBytes(a: Uint8Array | undefined, b: Uint8Array | undefined): boolean {
	return !!a && !!b && a.length === b.length && a.every((one, at) => one === b[at]);
}

/** Decodes bytes typed into the harness as a list of numbers. */
export const toBytes = (data: number[]): Uint8Array => new Uint8Array(data);

	const rect = (first: Point, last: Point = first): Rect => ({ first, last });
	export const at = (row: number, column: number): Point => ({ row, column });
	export const range = (firstRow: number, firstColumn: number, lastRow: number, lastColumn: number): Rect => rect(at(firstRow, firstColumn), at(lastRow, lastColumn));
	const areaOf = (area: Rect | Point): Rect => ('first' in area ? area : rect(area));

/** A workbook in the browser test page, with the engine's grid and the document within reach. */
export class BookPage {
	readonly page: Page;

	constructor(page: Page) {
		this.page = page;
	}

	/** The engine's own document, which is in a shadow root. */
	shadow(): Locator {
		return this.page.locator('#office-host .anyview-office-shadow-host');
	}

	/** The plugin's own controls for the workbook. */
	tools(): Locator {
		return this.page.locator('.anyview-xlsx-tools');
	}

	/** One of the workbook's controls by its label, among those of its group when more than one group has a control of that name. */
	button(label: string | RegExp, group?: string): Locator {
		const tools = group ? this.tools().getByRole('group', { name: group, exact: true }) : this.tools();
		// A label is the whole name of the control: "取消冻结" is not "取消冻结首行".
		return tools.getByRole('button', { name: label, exact: typeof label === 'string' }).first();
	}

	/** What the workbook's controls say of the last operation, and its tone. */
	async said(): Promise<{ text: string; tone: string }> {
		const status = this.tools().locator('.anyview-word-status');
		return { text: (await status.textContent()) ?? '', tone: (await status.getAttribute('data-tone')) ?? '' };
	}

	/** Calls a method of the workbook's document. A change begun by a control is waited for first: what the call is to see is what came of it. */
	async book<T = unknown>(method: string, args: unknown[] = []): Promise<T> {
		await this.idle();
		return this.page.evaluate(([one, rest]) => window.__anyviewHarness.officeBook(one, rest), [method, args] as const) as Promise<T>;
	}

	/** Calls a method of the engine's API, once a change begun by a control has ended. */
	async engine<T = unknown>(method: string, args: unknown[] = []): Promise<T> {
		await this.idle();
		return this.page.evaluate(([one, rest]) => window.__anyviewHarness.officeCall(one, rest), [method, args] as const) as Promise<T>;
	}

	/** Waits until a change made through the controls — one that reopens the workbook, which takes a moment — has ended. Not a poll of its own: it is called from within polls. */
	async idle(): Promise<void> {
		const started = Date.now();
		while (Date.now() - started < 20_000) {
			const busy = (await this.page.evaluate(async () => await window.__anyviewHarness.officeBook('busy', []))) === true;
			if (!busy) return;
			await this.page.waitForTimeout(50);
		}
		throw new Error('the workbook is still at work on a change made through a control');
	}

	/** Opens the workbook as a tab does, from bytes or the sample. */
	async open(options: { bytes?: Uint8Array; readOnly?: boolean } = {}): Promise<void> {
		await this.page.goto('/');
		const bytes = options.bytes ?? new Uint8Array(fixtureBytes('销量.xlsx'));
		const result = await this.page.evaluate(([data, readOnly]) => window.__anyviewHarness.createOffice('xlsx', data, readOnly), [toBase64(bytes), options.readOnly ?? false] as const);
		expect(result.ready, result.error).toBe(true);
		await this.page.evaluate(() => window.__anyviewHarness.officeCall('whenHydrated', []));
		await this.book('whenReady');
		// What the file says of its structure is read in the background; it is wanted from the first change on.
		await expect.poll(() => this.book<unknown>('freezeState'), { timeout: 5000 }).toEqual({ columns: 1, rows: 1 });
	}

	/** Opens other bytes in place of the workbook, as reopening a saved file. */
	async load(bytes: Uint8Array): Promise<void> {
		const data = toBase64(bytes);
		const result = await this.page.evaluate(([text]) => window.__anyviewHarness.createOffice('xlsx', text), [data] as const);
		expect(result.ready, result.error).toBe(true);
		await this.page.evaluate(() => window.__anyviewHarness.officeCall('whenHydrated', []));
		await this.book('whenReady');
	}

	/** Closes the workbook. */
	async close(): Promise<void> {
		await this.page.evaluate(() => window.__anyviewHarness.officeDispose());
	}

	async catalog(): Promise<SheetInfo[]> {
		return this.book<SheetInfo[]>('catalog');
	}

	/** Whether a cell is open to the user's typing, as the mount says of it; a save made on its own waits while so. */
	async typing(): Promise<boolean> {
		return this.page.evaluate(() => window.__anyviewHarness.officeTyping());
	}

	/** The sheets by name. */
	async sheetNames(): Promise<string[]> {
		return (await this.catalog()).map((one) => one.name);
	}

	async read(sheet: string, area: Rect | Point): Promise<CellRead[][]> {
		const found = (await this.catalog()).find((one) => one.name === sheet);
		if (!found) throw new Error(`the workbook has no sheet ${sheet}`);
		return this.book<CellRead[][]>('read', [areaOf(area), found.id]);
	}

	/** What the cells hold, as a table of text: a formula with its `=`, a value as it is, nothing for an empty cell. */
	async cells(sheet: string, area: Rect | Point): Promise<string[][]> {
		const shown = (one: CellRead): string => (one.formula !== null ? `=${one.formula}` : one.value.kind === 'empty' ? '' : String(one.value.value));
		return (await this.read(sheet, area)).map((line) => line.map(shown));
	}

	/** What the cells show, as the grid shows them. */
	async shown(sheet: string, area: Rect | Point): Promise<string[][]> {
		return (await this.read(sheet, area)).map((line) => line.map((one) => one.displayText));
	}

	/** Selects a rectangle on a sheet through the document; with `focus`, the grid takes the keyboard, and what is typed goes to the cell. Without cells, the sheet is come to where the user was last on it. */
	async select(sheet: string, area: Rect | Point | null, focus = false): Promise<void> {
		await this.book('select', [sheet, area === null ? null : areaOf(area), focus]);
		if (focus) await expect.poll(() => this.gridFocused()).toBe(true);
	}

	/** Whether the keyboard is the engine's grid's now. */
	gridFocused(): Promise<boolean> {
		return this.shadow().evaluate((one) => (one as HTMLElement).shadowRoot?.activeElement?.getAttribute('data-testid') === 'xlsx-scroll');
	}

	async selection(): Promise<Selection> {
		const current = await this.book<{ sheet: SheetInfo; cells: Rect | null }>('selection');
		if (!current || !current.cells) throw new Error('nothing is selected');
		const { first, last } = current.cells;
		return [current.sheet.name, first.row, first.column, last.row, last.column];
	}

	/** The file as the editor saves it. */
	async export(): Promise<Map<string, Uint8Array>> {
		return partsOf(await this.bytes());
	}

	/** The file as the editor saves it, whole, once a change made through a control has ended. */
	async bytes(): Promise<Uint8Array> {
		await this.idle();
		return toBytes(await this.page.evaluate(() => window.__anyviewHarness.officeExport()));
	}

	/** What the cells of a column show, as `#rrggbb` a row: the grid is scrolled to its top and kept there, and each row's colour is taken where its text is not. */
	async painted(column: number, rows: number, edge: 'left' | 'right' = 'left'): Promise<string[]> {
		const scroll = this.shadow().locator('[data-testid="xlsx-scroll"]');
		const firstRow = this.shadow().locator('[data-testid="xlsx-row-headers"] [data-row="1"]');
		// A selection made just before is put in view by the editor once its frame is in, which can be after this began: the top is kept until the editor has left it there.
		let steady = 0;
		for (let tries = 0; tries < 40 && steady < 3; tries++) {
			await scroll.evaluate((one) => ((one as HTMLElement).scrollTop = 0));
			await this.page.waitForTimeout(100);
			const atTop = (await scroll.evaluate((one) => (one as HTMLElement).scrollTop)) === 0 && (await firstRow.count()) > 0;
			steady = atTop ? steady + 1 : 0;
		}
		expect(steady, 'the grid did not come to rest at its top').toBe(3);
		const col = await this.box(`[data-testid="xlsx-column-headers"] [data-col="${column}"]`);
		const first = await this.box('[data-testid="xlsx-row-headers"] [data-row="1"]');
		const png = await this.page.screenshot({ clip: { x: col.x + 1, y: first.y + 1, width: col.width - 2, height: 19 * rows } });
		return this.page.evaluate(
			async ({ dataUrl, edge }) => {
				const bitmap = await createImageBitmap(await (await fetch(dataUrl)).blob());
				const canvas = document.createElement('canvas');
				canvas.width = bitmap.width;
				canvas.height = bitmap.height;
				const context = canvas.getContext('2d')!;
				context.drawImage(bitmap, 0, 0);
				const height = Math.floor(bitmap.height / 19);
				return Array.from({ length: height }, (_, at) => {
					const data = context.getImageData(edge === 'left' ? 3 : bitmap.width - 4, at * 19 + 9, 1, 1).data;
					return `#${[data[0] ?? 0, data[1] ?? 0, data[2] ?? 0].map((one) => one.toString(16).padStart(2, '0')).join('')}`;
				});
			},
			{ dataUrl: `data:image/png;base64,${png.toString('base64')}`, edge },
		);
	}

	async part(name: string): Promise<string> {
		return textOf(await this.export(), name);
	}

	/** What the editor was told and did not take. */
	async problems(): Promise<string[]> {
		return this.page.evaluate(() => [window.__anyviewHarness.officeStatus(), window.__anyviewHarness.officeWarnings().join('\n')]);
	}

	/** The box of one of the engine's elements. */
	async box(selector: string): Promise<Box> {
		const box = await this.shadow().locator(selector).first().boundingBox();
		if (!box) throw new Error(`the editor has nothing at ${selector}`);
		return box;
	}

	/** The middle of a cell on the grid, by the headers that name its row and column. */
	async middle(column: number, row: number): Promise<{ x: number; y: number }> {
		const col = await this.box(`[data-testid="xlsx-column-headers"] [data-col="${column}"]`);
		const line = await this.box(`[data-testid="xlsx-row-headers"] [data-row="${row}"]`);
		return { x: col.x + col.width / 2, y: line.y + line.height / 2 };
	}

	async clickCell(column: number, row: number): Promise<void> {
		const { x, y } = await this.middle(column, row);
		await this.page.mouse.click(x, y);
	}

	async doubleClickCell(column: number, row: number): Promise<void> {
		const { x, y } = await this.middle(column, row);
		await this.page.mouse.dblclick(x, y);
	}

	/** Drags from one point of the page to another. */
	async drag(from: { x: number; y: number }, to: { x: number; y: number }): Promise<void> {
		await this.page.mouse.move(from.x, from.y);
		await this.page.mouse.down();
		await this.page.mouse.move(to.x, to.y, { steps: 12 });
		await this.page.mouse.up();
	}
}

/** Bytes as the harness takes them: in base 64. */
export function toBase64(bytes: Uint8Array): string {
	let text = '';
	for (let at = 0; at < bytes.length; at += 0x8000) text += String.fromCharCode(...bytes.subarray(at, at + 0x8000));
	return btoa(text);
}
