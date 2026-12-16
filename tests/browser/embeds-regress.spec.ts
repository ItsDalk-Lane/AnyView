import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { expect, test as base, type Page } from '@playwright/test';
import { expectClean, watch, type Watch } from './watch';

const fixture = (name: string) => readFileSync(join(import.meta.dirname, '../fixtures/source', name)).toString('base64');

/** Every test is recorded from before its first navigation and must end without a failed request or error. */
const test = base.extend<{ watch: Watch }>({
	watch: [async ({ page }, use) => {
		const record = watch(page);
		await use(record);
		expectClean(record);
	}, { auto: true }],
});

// The editor only draws what is on screen and a margin around it, as in the host: the test window is as tall as the editor.
test.use({ viewport: { width: 1280, height: 5000 } });

type Format = 'text' | 'html' | 'csv' | 'docx' | 'xlsx' | 'pptx' | 'pdf';
type EditorOptions = { live?: boolean; file?: string | null; hostLines?: string[]; cards?: string[]; cursor?: [number, number] };
type RenderOptions = { html: string; text?: string; lineStart?: number; lines?: Array<[number, number]>; id?: string; pass?: 'top' | 'twice' | 'nested' };

const TEXT = '资料/中文.txt';
const CSV = '资料/客户.csv';
const HTML = '资料/交互.html';
const NEW = '资料/新.txt';
const PDF = '资料/合同.pdf';
const DOCX = '资料/项目.docx';

async function putText(page: Page, path: string, text: string): Promise<void> {
	await page.evaluate(([at, content]) => window.__anyviewEmbeds.setFile(at, content), [path, text] as const);
}

/** Opens the page with the embedding side started on the test note's folder, with the given formats on. */
async function open(page: Page, formats: Format[] = ['text', 'csv']) {
	await page.goto('/');
	await page.evaluate(async (enabled) => {
		await window.__anyviewEmbeds.start();
		window.__anyviewEmbeds.setEnabled(enabled);
	}, formats);
	await putText(page, TEXT, '第一行\n第二行\n');
	await putText(page, CSV, '姓名,金额\n甲,10\n乙,20\n');
	await putText(page, HTML, '<!doctype html><p>页</p>');
}

const editor = (page: Page, doc: string, options: EditorOptions = {}) =>
	page.evaluate(([text, settings]) => window.__anyviewEmbeds.openEditor(text, settings), [doc, options] as const);

const settle = (page: Page) => page.evaluate(() => window.__anyviewEmbeds.settle());

const widgets = (page: Page) => page.evaluate(() => window.__anyviewEmbeds.editorWidgets());

const editorDoc = (page: Page) => page.evaluate(() => window.__anyviewEmbeds.editorDoc());

const editorText = (page: Page) => page.evaluate(() => window.__anyviewEmbeds.editorText());

const cursor = (page: Page, line: number, column = 0) => page.evaluate(([at, col]) => window.__anyviewEmbeds.editorCursor(at, col), [line, column] as const);

const state = (page: Page) => page.evaluate(() => window.__anyviewEmbeds.state());

const embedLog = (page: Page, mark = 0) => page.evaluate((from) => window.__anyviewEmbeds.embedLog().slice(from), mark);

const reads = (page: Page, path: string) => page.evaluate((at) => window.__anyviewEmbeds.readCount(at), path);

const problems = (page: Page) => page.evaluate(() => window.__anyviewEmbeds.problems());

const inEditor = (page: Page) => page.locator('#editor-host .anyview-embed');

/** How many embeddings of the editor are attached, are ready, stand inside a card, and stand in a slot of the extension's own. */
const layout = (page: Page) =>
	page.evaluate(() => {
		const all = Array.from(document.querySelectorAll<HTMLElement>('#editor-host .anyview-embed'));
		return {
			attached: all.filter((el) => el.isConnected).length,
			ready: all.filter((el) => el.dataset.anyviewState === 'ready').length,
			missing: all.filter((el) => el.dataset.anyviewState === 'missing').length,
			cards: document.querySelectorAll('#editor-host .cm-content > .internal-embed').length,
			inCards: all.filter((el) => el.parentElement?.matches('.internal-embed')).length,
			slots: document.querySelectorAll('#editor-host .anyview-embed-slot').length,
			bare: document.querySelectorAll('#editor-host .internal-embed.anyview-embed-in-card').length,
			titles: Array.from(document.querySelectorAll<HTMLElement>('#editor-host .internal-embed .file-embed-title')).filter((el) => el.getBoundingClientRect().height > 0).length,
		};
	});

const reading = (page: Page, options: RenderOptions) =>
	page.evaluate((settings) => window.__anyviewEmbeds.renderReading(settings), options);

const readingState = (page: Page, id: string) => page.evaluate((at) => window.__anyviewEmbeds.readingState(at), id);

// ---- S06: live preview, the host's card for a line that is one embed ----

test('S06 the card the host draws for a line that is one embed holds the embedding; the editor adds no widget beside it, and the name is not shown', async ({ page }) => {
	await open(page);
	const doc = `![[${TEXT}]]\n![[${CSV}]]\n`;
	await editor(page, doc, { cards: [`![[${TEXT}]]`, `![[${CSV}]]`], cursor: [3, 0] });
	await expect.poll(async () => (await layout(page)).ready, { timeout: 10_000 }).toBe(2);
	// Both embeddings stand inside the cards; nothing of the extension's own replaced the line, so nothing competes with the host's widget.
	expect(await layout(page)).toMatchObject({ attached: 2, ready: 2, cards: 2, inCards: 2, slots: 0, bare: 2, titles: 0 });
	expect((await widgets(page)).map((item) => `${item.kind}:${item.line}:${item.standing}`)).toEqual(['card:1:true', 'card:2:true']);
	// The card's own look is gone while the embedding stands in it, and it comes without a padding of its own.
	const padding = await page.locator('#editor-host .internal-embed').first().evaluate((el) => getComputedStyle(el).padding);
	expect(padding).toBe('0px');
	// Each embedding was made once, for the card, and none was ended to make room for another.
	const log = await embedLog(page);
	expect(log.filter((entry) => entry.startsWith('take '))).toHaveLength(2);
	expect(log.filter((entry) => entry.startsWith('stand '))).toHaveLength(2);
	expect(log.filter((entry) => entry.startsWith('end ') || entry.startsWith('untake '))).toHaveLength(0);
	expect(await editorDoc(page)).toBe(doc);
	expect((await state(page)).count).toBe(2);
});

test('S06 consecutive lines get a card each, for one file twice and for different files, and each card shows its own embedding', async ({ page }) => {
	await open(page);
	const doc = `# 标题\n![[${TEXT}]]\n![[${TEXT}]]\n![[${CSV}]]\n![[${TEXT}]]\n`;
	await editor(page, doc, { cards: [`![[${TEXT}]]`, `![[${CSV}]]`], cursor: [6, 0] });
	await expect.poll(async () => (await layout(page)).ready, { timeout: 10_000 }).toBe(4);
	expect(await layout(page)).toMatchObject({ attached: 4, ready: 4, cards: 4, inCards: 4, slots: 0, titles: 0 });
	expect((await widgets(page)).map((item) => `${item.kind}:${item.line}:${item.standing}`)).toEqual(['card:2:true', 'card:3:true', 'card:4:true', 'card:5:true']);
	// Each card holds the file its own line embeds, in the order of the note.
	const paths = await inEditor(page).evaluateAll((nodes) => nodes.map((node) => node.getAttribute('data-anyview-path')));
	expect(paths).toEqual([TEXT, TEXT, CSV, TEXT]);
	// Four places, four embeddings: a file shown several times gets one at each place.
	expect((await state(page)).count).toBe(4);
});

test('S06 the cursor on the line shows its syntax and takes the card away; leaving the line brings the card back with the same embedding, on the page it was', async ({ page }) => {
	test.setTimeout(90_000);
	await open(page, ['docx', 'text']);
	await page.evaluate(([at, bytes]) => window.__anyviewEmbeds.setFileBase64(at, bytes), [DOCX, fixture('项目.docx')] as const);
	const doc = `![[${DOCX}]]\n![[${TEXT}]]\n\n`;
	await editor(page, doc, { cards: [`![[${DOCX}]]`, `![[${TEXT}]]`], cursor: [3, 0] });
	await expect.poll(async () => (await layout(page)).ready, { timeout: 60_000 }).toBe(2);
	// The first embedding is marked, and turned to its second page.
	await inEditor(page).first().evaluate((el) => el.setAttribute('data-test-mark', 'kept'));
	const pager = page.locator('#editor-host .anyview-embed[data-test-mark="kept"] .anyview-embed-page');
	const count = Number(((await pager.textContent()) ?? '').split('/')[1]);
	expect(count).toBeGreaterThanOrEqual(2);
	await page.locator('#editor-host .anyview-embed[data-test-mark="kept"]').getByRole('button', { name: '下一页' }).click();
	await expect(pager).toHaveText(`2 / ${count}`);
	const before = await reads(page, DOCX);
	// The cursor comes onto the first line: the card is gone, the line shows what the note says, and no embedding stands for it.
	await cursor(page, 1, 5);
	await expect.poll(async () => (await layout(page)).cards).toBe(1);
	expect(await layout(page)).toMatchObject({ attached: 1, cards: 1, inCards: 1, slots: 0 });
	expect(await editorText(page)).toContain(`![[${DOCX}]]`);
	// The cursor leaves: the host draws its card again, and the same embedding stands in it, as it was.
	await cursor(page, 3, 0);
	await expect.poll(async () => (await layout(page)).inCards, { timeout: 10_000 }).toBe(2);
	expect(await layout(page)).toMatchObject({ attached: 2, ready: 2, cards: 2, inCards: 2, slots: 0 });
	await expect(page.locator('#editor-host .anyview-embed[data-test-mark="kept"] .anyview-embed-page')).toHaveText(`2 / ${count}`);
	// The file was not read again for it, and nothing was ended and made anew.
	expect(await reads(page, DOCX)).toBe(before);
	const log = await embedLog(page);
	expect(log.filter((entry) => entry.startsWith('take '))).toHaveLength(3);
	expect(log.filter((entry) => entry.startsWith('stand '))).toHaveLength(2);
	expect(log.filter((entry) => entry.startsWith('end ') || entry.startsWith('untake '))).toHaveLength(0);
	expect(await editorDoc(page)).toBe(doc);
});

test('S06 the cursor onto a line whose card had no embedding yet, and off it, ends with the embedding inside the card', async ({ page }) => {
	await open(page);
	const doc = `![[${TEXT}]]\n![[${CSV}]]\n\n`;
	// The cursor starts on the first line: the host shows its syntax, and no card is drawn.
	await editor(page, doc, { cards: [`![[${TEXT}]]`, `![[${CSV}]]`], cursor: [1, 5] });
	await expect.poll(async () => (await layout(page)).ready, { timeout: 10_000 }).toBe(1);
	expect(await layout(page)).toMatchObject({ attached: 1, cards: 1, inCards: 1, slots: 0 });
	// Straight onto the other line and off both: no widget of the extension's own is left beside the host's card.
	await cursor(page, 3, 0);
	await expect.poll(async () => (await layout(page)).ready, { timeout: 10_000 }).toBe(2);
	expect(await layout(page)).toMatchObject({ attached: 2, cards: 2, inCards: 2, slots: 0, titles: 0 });
	// Five times in and out, as a reader stepping through the note would.
	for (let round = 0; round < 5; round++) {
		await cursor(page, 1, 5);
		await expect.poll(async () => (await layout(page)).cards).toBe(1);
		await cursor(page, 3, 0);
		await expect.poll(async () => (await layout(page)).inCards, { timeout: 10_000 }).toBe(2);
	}
	expect(await layout(page)).toMatchObject({ attached: 2, ready: 2, cards: 2, inCards: 2, slots: 0, titles: 0 });
	const log = await embedLog(page);
	expect(log.filter((entry) => entry.startsWith('stand '))).toHaveLength(2);
	expect(log.filter((entry) => entry.startsWith('end ') || entry.startsWith('untake '))).toHaveLength(0);
});

test('S06 writing on another line of the note leaves the cards and their embeddings as they are, and a line added above moves them with it', async ({ page }) => {
	await open(page);
	const doc = `![[${TEXT}]]\n说明\n![[${CSV}]]\n`;
	await editor(page, doc, { cards: [`![[${TEXT}]]`, `![[${CSV}]]`], cursor: [2, 0] });
	await expect.poll(async () => (await layout(page)).ready, { timeout: 10_000 }).toBe(2);
	const marked = await inEditor(page).evaluateAll((nodes) => nodes.map((node, index) => node.setAttribute('data-test-mark', String(index))));
	expect(marked).toHaveLength(2);
	// Typing on the line between them.
	await page.evaluate(() => window.__anyviewEmbeds.editorType('多写几个字'));
	await settle(page);
	expect(await layout(page)).toMatchObject({ attached: 2, ready: 2, cards: 2, inCards: 2, slots: 0 });
	expect(await editorText(page)).toContain('多写几个字说明');
	// A line added in front of the first one: the cards go with their lines, the embeddings stay in them.
	await page.evaluate(() => window.__anyviewEmbeds.editorInsertLineBefore(1, '新的一行'));
	await expect.poll(async () => (await widgets(page)).map((item) => `${item.kind}:${item.line}:${item.standing}`)).toEqual(['card:2:true', 'card:4:true']);
	expect(await layout(page)).toMatchObject({ attached: 2, ready: 2, inCards: 2, slots: 0 });
	expect(await page.locator('#editor-host .anyview-embed[data-test-mark]').count()).toBe(2);
	// Taken back: the same again, one line up.
	await page.evaluate(() => window.__anyviewEmbeds.editorUndo());
	await expect.poll(async () => (await widgets(page)).map((item) => `${item.kind}:${item.line}:${item.standing}`)).toEqual(['card:1:true', 'card:3:true']);
	expect(await layout(page)).toMatchObject({ attached: 2, inCards: 2, slots: 0 });
});

test('S06 source mode shows the note as written and leaves nothing rendered; live preview brings the cards and their embeddings back', async ({ page }) => {
	await open(page);
	const doc = `![[${TEXT}]]\n![[${CSV}]]\n\n`;
	await editor(page, doc, { cards: [`![[${TEXT}]]`, `![[${CSV}]]`], cursor: [3, 0] });
	await expect.poll(async () => (await layout(page)).ready, { timeout: 10_000 }).toBe(2);
	// Reading, live preview and source, five rounds; each mode shows only what is its own.
	for (let round = 0; round < 5; round++) {
		await page.evaluate(() => window.__anyviewEmbeds.editorLive(false));
		await settle(page);
		expect(await layout(page)).toMatchObject({ attached: 0, cards: 0, inCards: 0, slots: 0 });
		expect(await editorText(page)).toBe(doc);
		await expect(page.locator('#editor-host .internal-embed')).toHaveCount(0);
		await page.evaluate(() => window.__anyviewEmbeds.editorLive(true));
		await expect.poll(async () => (await layout(page)).inCards, { timeout: 10_000 }).toBe(2);
		expect(await layout(page)).toMatchObject({ attached: 2, ready: 2, cards: 2, inCards: 2, slots: 0, titles: 0 });
	}
	// The embeddings were made once; a change of mode only takes them out and stands them again.
	const log = await embedLog(page);
	expect(log.filter((entry) => entry.startsWith('stand '))).toHaveLength(2);
	expect(log.filter((entry) => entry.startsWith('end ') || entry.startsWith('untake '))).toHaveLength(0);
});

test('S06 closing the note ends the embeddings that stood in the cards', async ({ page }) => {
	await open(page);
	await editor(page, `![[${TEXT}]]\n![[${CSV}]]\n\n`, { cards: [`![[${TEXT}]]`, `![[${CSV}]]`], cursor: [3, 0] });
	await expect.poll(async () => (await layout(page)).ready, { timeout: 10_000 }).toBe(2);
	expect((await state(page)).count).toBe(2);
	await page.evaluate(() => window.__anyviewEmbeds.closeEditor());
	await settle(page);
	expect(await page.locator('.anyview-embed').count()).toBe(0);
	expect((await state(page)).count).toBe(0);
	expect((await state(page)).workers).toBe(0);
});

test('S06 a card of the host and a widget of the host that runs the renderer each get their embedding, in their own way', async ({ page }) => {
	await open(page);
	await editor(page, `![[${TEXT}]]\n![[${CSV}]]\n\n`, { cards: [`![[${TEXT}]]`], hostLines: [`![[${CSV}]]`], cursor: [3, 0] });
	await expect.poll(async () => (await layout(page)).ready, { timeout: 10_000 }).toBe(2);
	// The card is taken by the editor's side; the widget by the reading path, as before.
	expect(await page.locator('#editor-host .internal-embed > .anyview-embed').count()).toBe(1);
	expect(await page.locator('#editor-host .cm-embed-block .anyview-embed').count()).toBe(1);
	expect((await widgets(page)).map((item) => `${item.kind}:${item.line}:${item.standing}`)).toEqual(['card:1:true', 'host:2:undefined']);
	expect(await layout(page)).toMatchObject({ attached: 2, ready: 2, inCards: 1, slots: 0 });
	expect((await state(page)).count).toBe(2);
});

test('S06 a card for a file the plugin does not show is left as the host drew it', async ({ page }) => {
	await open(page, ['text']);
	await editor(page, `![[${HTML}]]\n![[${TEXT}]]\n\n`, { cards: [`![[${HTML}]]`, `![[${TEXT}]]`], cursor: [3, 0] });
	await expect.poll(async () => (await layout(page)).ready, { timeout: 10_000 }).toBe(1);
	// The card of the format switched off still shows the name the host gave it; the other holds its embedding.
	expect(await layout(page)).toMatchObject({ attached: 1, ready: 1, cards: 2, inCards: 1, slots: 0, titles: 1, bare: 1 });
	expect((await widgets(page)).map((item) => `${item.kind}:${item.line}:${item.standing}`)).toEqual(['card:1:false', 'card:2:true']);
	expect((await state(page)).count).toBe(1);
});

test('S06 a card for a file that is not there yet waits in its place, and shows the file when it appears', async ({ page }) => {
	await open(page);
	await editor(page, `![[${NEW}]]\n\n`, { cards: [`![[${NEW}]]`], cursor: [2, 0] });
	await expect(inEditor(page).first()).toHaveAttribute('data-anyview-state', 'missing', { timeout: 10_000 });
	await expect(inEditor(page).first().locator('.anyview-embed-status')).toContainText('找不到文件');
	expect(await layout(page)).toMatchObject({ attached: 1, cards: 1, inCards: 1, slots: 0, titles: 0 });
	await putText(page, NEW, '后来才有');
	await page.evaluate((at) => {
		window.__anyviewEmbeds.changed(at);
		window.__anyviewEmbeds.follow();
	}, NEW);
	await expect(inEditor(page).first()).toHaveAttribute('data-anyview-state', 'ready');
	await expect(inEditor(page).first().locator('.anyview-text-pre')).toHaveText('后来才有');
});

test('S06 a PDF is left to the host as before: its card is not taken, and the editor adds nothing beside it', async ({ page }) => {
	await open(page, ['pdf', 'text']);
	await page.evaluate(([at, bytes]) => window.__anyviewEmbeds.setFileBase64(at, bytes), [PDF, fixture('合同.pdf')] as const);
	// A PDF in a note stays with the host's own showing of it; the plugin embeds none.
	expect(await page.evaluate((at) => window.__anyviewEmbeds.resolutions(`![[${at}]]`), PDF)).toEqual([`${PDF}=native`]);
	await editor(page, `![[${PDF}]]\n![[${TEXT}]]\n\n`, { cards: [`![[${PDF}]]`, `![[${TEXT}]]`], cursor: [3, 0] });
	await expect.poll(async () => (await layout(page)).ready, { timeout: 10_000 }).toBe(1);
	// The card of the PDF still shows the name the host gave it; the other holds its embedding.
	expect(await layout(page)).toMatchObject({ attached: 1, ready: 1, cards: 2, inCards: 1, slots: 0, titles: 1, bare: 1 });
	expect((await widgets(page)).map((item) => `${item.kind}:${item.line}:${item.standing}`)).toEqual(['card:1:false', 'card:2:true']);
	// It is not asked about again and again: no embedding was ever made for it.
	expect((await embedLog(page)).filter((entry) => entry.includes(PDF))).toEqual([]);
	expect((await state(page)).count).toBe(1);
});

// ---- S07: reading mode, embeds on consecutive lines ----

/**
 * What the host draws in reading mode for an embed of a file it cannot show itself: a card-like span holding
 * the file's name with an icon. The host builds these nodes with the DOM, where a span holds the title's
 * division; HTML parsing would not keep that inside a paragraph, so a paragraph is a division in these shapes.
 */
const card = (src: string, id = '') => `<span${id ? ` id="${id}"` : ''} class="internal-embed file-embed mod-generic is-loaded" src="${src}" alt="${src}"><div class="file-embed-title"><span class="file-embed-icon"><svg viewBox="0 0 24 24" class="svg-icon lucide-file"></svg></span> ${src.slice(src.lastIndexOf('/') + 1)}</div></span>`;

/** A section as the host hands it to the post processors: the block of the section around its paragraph. */
const section = (inner: string, id: string) => `<div class="el-p" id="${id}"><div class="para">${inner}</div></div>`;

/** Two lines of a note as the host draws them in one paragraph: a break, a newline, and what the next line holds. */
const nextLine = '<br>\n';

test('S07 two embeds on consecutive lines, the host drawing them as one paragraph broken with a line break, each show in their own place', async ({ page }) => {
	await open(page);
	const html = section(`${card(TEXT, 'a')}${nextLine}${card(TEXT, 'b')}`, 'p');
	const text = `![[${TEXT}]]\n![[${TEXT}]]`;
	expect(await reading(page, { html, text, id: 'r' })).toEqual({ embeds: 2 });
	await expect.poll(() => page.locator('#r .anyview-embed[data-anyview-state="ready"]').count(), { timeout: 10_000 }).toBe(2);
	// Both host nodes and the break between them are out of view; the paragraph stays, holding the two embeddings in the order of the note.
	expect(await readingState(page, 'r')).toMatchObject({ embeds: 2, taken: 2, hidden: 3, owned: 3, notes: [] });
	await expect(page.locator('#r #a')).toBeHidden();
	await expect(page.locator('#r #b')).toBeHidden();
	await expect(page.locator('#r #p .para > br')).toBeHidden();
	expect(await page.locator('#r #p .para .anyview-embed').count()).toBe(2);
	expect(await page.locator('#r #p > .anyview-embed').count()).toBe(0);
	expect(await problems(page)).toEqual([]);
	// One file at two places: two embeddings, each showing the saved text.
	expect((await state(page)).count).toBe(2);
	expect(await page.locator('#r #p .anyview-text-pre').allTextContents()).toEqual(['第一行\n第二行\n', '第一行\n第二行\n']);
});

test('S07 two embeds on consecutive lines of different files each show their own file', async ({ page }) => {
	await open(page);
	const html = section(`${card(TEXT, 'a')}${nextLine}${card(CSV, 'b')}`, 'p');
	await reading(page, { html, text: `![[${TEXT}]]\n![[${CSV}]]`, id: 'r' });
	await expect.poll(() => page.locator('#r .anyview-embed[data-anyview-state="ready"]').count(), { timeout: 10_000 }).toBe(2);
	expect(await page.locator('#r .anyview-embed').evaluateAll((nodes) => nodes.map((node) => node.getAttribute('data-anyview-path')))).toEqual([TEXT, CSV]);
	await expect(page.locator('#r #a')).toBeHidden();
	await expect(page.locator('#r #b')).toBeHidden();
	await expect(page.locator('#r #p .para > br')).toBeHidden();
	expect(await problems(page)).toEqual([]);
	// The table of the CSV embedding is in the second place.
	expect(await page.locator('#r .anyview-embed').nth(1).locator('tbody tr').count()).toBe(3);
});

test('S07 embeds a blank line apart each take their paragraph, and a run of three lines shows three', async ({ page }) => {
	await open(page);
	// A blank line between two embeds makes two sections of the note; the host hands each to the post processors on its own.
	await reading(page, { html: section(card(TEXT), 'p1'), text: `![[${TEXT}]]`, id: 'first' });
	await reading(page, { html: section(card(CSV), 'p2'), text: `![[${CSV}]]`, lineStart: 2, id: 'second' });
	await expect.poll(() => page.locator('.anyview-embed[data-anyview-state="ready"]').count(), { timeout: 10_000 }).toBe(2);
	// Alone in its paragraph, an embed takes the paragraph's place.
	for (const [root, line] of [['first', 'p1'], ['second', 'p2']] as const) {
		await expect(page.locator(`#${root} #${line} .para`)).toBeHidden();
		expect(await page.locator(`#${root} #${line} .para`).evaluate((el) => el.previousElementSibling?.className ?? '')).toContain('anyview-embed');
	}
	const run = section(`${card(TEXT)}${nextLine}${card(CSV)}${nextLine}${card(TEXT)}`, 'run');
	await reading(page, { html: run, text: `![[${TEXT}]]\n![[${CSV}]]\n![[${TEXT}]]`, id: 'r' });
	await expect.poll(() => page.locator('#r .anyview-embed[data-anyview-state="ready"]').count(), { timeout: 10_000 }).toBe(3);
	expect(await page.locator('.anyview-embed[data-anyview-state="ready"]').count()).toBe(5);
	expect(await page.locator('#r #run .para .anyview-embed').count()).toBe(3);
	// The two breaks that end the first two lines go with them; nothing follows the third.
	expect(await page.locator('#r #run .para > br.anyview-embed-original').count()).toBe(2);
	expect(await problems(page)).toEqual([]);
});

test('S07 being handed the same nodes again, or parts of them, adds nothing; unloading gives the paragraph back as it was drawn', async ({ page }) => {
	await open(page);
	const html = section(`${card(TEXT, 'a')}${nextLine}${card(CSV, 'b')}`, 'p');
	const text = `![[${TEXT}]]\n![[${CSV}]]`;
	await reading(page, { html, text, id: 'r', pass: 'twice' });
	await reading(page, { html, text, id: 'n', pass: 'nested' });
	await expect.poll(() => page.locator('#r .anyview-embed[data-anyview-state="ready"]').count(), { timeout: 10_000 }).toBe(2);
	expect(await readingState(page, 'r')).toMatchObject({ embeds: 2, taken: 2, hidden: 3 });
	expect(await readingState(page, 'n')).toMatchObject({ embeds: 2, taken: 2, hidden: 3 });
	expect((await state(page)).count).toBe(4);
	// The renderer lets go of the first note: the embeddings end, and the host's nodes and the break are theirs again.
	await page.evaluate(() => window.__anyviewEmbeds.unloadReading('r'));
	expect(await readingState(page, 'r')).toMatchObject({ embeds: 0, taken: 0, hidden: 0, owned: 0 });
	await expect(page.locator('#r #a')).toBeVisible();
	await expect(page.locator('#r #b')).toBeVisible();
	// A line break has no box of its own to be seen in; that it is no longer hidden is what says it came back.
	await expect(page.locator('#r #p .para > br')).not.toHaveClass(/anyview-embed-original/);
	expect((await state(page)).count).toBe(2);
});

test('S07 an inline embed on the line above an embed of its own, in one paragraph: the link stays in the sentence and the other takes its own place', async ({ page }) => {
	await open(page);
	const inline = `<span id="i" class="internal-embed file-embed mod-unaligned" src="${CSV}"><a class="internal-link" data-href="${CSV}" href="${CSV}">${CSV}</a></span>`;
	const html = section(`行内引用 ${inline} 后面还有文字。${nextLine}${card(TEXT, 'a')}`, 'p');
	await reading(page, { html, text: `行内引用 ![[${CSV}]] 后面还有文字。\n![[${TEXT}]]`, id: 'r' });
	await expect.poll(() => page.locator('#r .anyview-embed[data-anyview-state="ready"]').count(), { timeout: 10_000 }).toBe(2);
	// The inline embed keeps the host's link where it is and hangs its display after the paragraph.
	await expect(page.locator('#r #i a.internal-link')).toBeVisible();
	expect(await page.locator('#r #p .para').textContent()).toContain('行内引用 ');
	await expect(page.locator('#r #p .para + .anyview-embed')).toHaveCount(1);
	// The one with a line of its own stands in place of its node, after the break that ends the line above.
	await expect(page.locator('#r #a')).toBeHidden();
	await expect(page.locator('#r #p .para > br')).not.toHaveClass(/anyview-embed-original/);
	expect(await page.locator('#r #p .para > .anyview-embed').count()).toBe(1);
	expect(await page.locator('#r .anyview-embed').evaluateAll((nodes) => nodes.map((node) => node.getAttribute('data-anyview-path')))).toEqual([TEXT, CSV]);
	expect(await problems(page)).toEqual([]);
});

test('S07 an empty line between the embeds of a paragraph keeps them each to their line', async ({ page }) => {
	await open(page);
	// The host draws the blank line as a second break; the embeds are still each alone on a line of their own.
	const html = section(`${card(TEXT, 'a')}<br>${nextLine}${card(CSV, 'b')}`, 'p');
	await reading(page, { html, text: `![[${TEXT}]]\n\n![[${CSV}]]`, id: 'r' });
	await expect.poll(() => page.locator('#r .anyview-embed[data-anyview-state="ready"]').count(), { timeout: 10_000 }).toBe(2);
	expect(await page.locator('#r #p .para .anyview-embed').count()).toBe(2);
	await expect(page.locator('#r #a')).toBeHidden();
	await expect(page.locator('#r #b')).toBeHidden();
	// The break that ends the first line goes with its embed; the one that stands for the empty line stays.
	expect(await page.locator('#r #p .para > br').count()).toBe(2);
	expect(await page.locator('#r #p .para > br.anyview-embed-original').count()).toBe(1);
	expect(await problems(page)).toEqual([]);
});

test('S07 when the host hands the whole note with the lines of each section, each section shows its own embed and none is ended for another', async ({ page }) => {
	await open(page);
	const note = ['# 标题', '', `![[${TEXT}]]`, '', `![[${CSV}]]`, '', '> [!note] 折叠块', `> ![[${TEXT}]]`, '', '## 连续', `![[${TEXT}]]`, `![[${CSV}]]`].join('\n');
	const callout = `<div class="el-div" id="c"><div class="callout"><div class="callout-title"><div class="callout-title-inner">折叠块</div></div><div class="callout-content"><p><span id="in" class="internal-embed file-embed mod-unaligned" src="${TEXT}"><a class="internal-link" data-href="${TEXT}" href="${TEXT}">${TEXT}</a></span></p>\n</div></div></div>`;
	// The sections as the host draws them, each handed the note's whole text with its own lines.
	const html = [
		'<div class="el-h1"><h1>标题</h1></div>',
		section(card(TEXT, 'a'), 's1'),
		section(card(CSV, 'b'), 's2'),
		callout,
		'<div class="el-h2"><h2>连续</h2></div>',
		section(`${card(TEXT, 'c')}${nextLine}${card(CSV, 'd')}`, 's3'),
	].join('');
	await reading(page, { html, text: note, lines: [[0, 0], [2, 2], [4, 4], [6, 7], [9, 9], [10, 11]], id: 'r' });
	await expect.poll(() => page.locator('#r .anyview-embed[data-anyview-state="ready"]').count(), { timeout: 10_000 }).toBe(5);
	// Each section holds the file its own lines embed, and only that.
	const at = (root: string) => page.locator(`#r #${root} .anyview-embed`).evaluateAll((nodes) => nodes.map((node) => node.getAttribute('data-anyview-path')));
	expect(await at('s1')).toEqual([TEXT]);
	expect(await at('s2')).toEqual([CSV]);
	expect(await at('c')).toEqual([TEXT]);
	expect(await at('s3')).toEqual([TEXT, CSV]);
	// Read from the whole note, the callout's embed would have been taken for the first text embed of the note, at the
	// place of the table's section, and the table's embedding would have been ended for it: its section would be blank.
	await expect(page.locator('#r #s2 .para')).toBeHidden();
	expect(await page.locator('#r #s2 .anyview-embed tbody tr').count()).toBe(3);
	// The callout's embed is an inline one, after the quote mark: the host's link stays and the display hangs under the paragraph.
	await expect(page.locator('#r #c #in')).toBeVisible();
	await expect(page.locator('#r #c .callout-content > p + .anyview-embed')).toHaveCount(1);
	// The places are the ones the note has: five embeds, one at each, and nothing asked about twice.
	expect((await state(page)).count).toBe(5);
	expect(await problems(page)).toEqual([]);
});

test('S06 what is clicked or typed inside an embedding in a card is not taken by the host as a wish to open the file, nor by the editor as meant for the note', async ({ page }) => {
	test.setTimeout(90_000);
	await open(page, ['docx', 'text']);
	await page.evaluate(([at, bytes]) => window.__anyviewEmbeds.setFileBase64(at, bytes), [DOCX, fixture('项目.docx')] as const);
	const doc = `![[${DOCX}]]\n![[${TEXT}]]\n说明一行\n`;
	await editor(page, doc, { cards: [`![[${DOCX}]]`, `![[${TEXT}]]`], cursor: [3, 2] });
	await expect.poll(async () => (await layout(page)).ready, { timeout: 60_000 }).toBe(2);
	// A control of the embedding, its body, and the one way into an editor: no click reaches the card around them.
	const first = page.locator('#editor-host .internal-embed > .anyview-embed').first();
	await first.getByRole('button', { name: '下一页' }).click();
	await first.locator('.anyview-embed-body').click({ position: { x: 40, y: 40 } });
	await page.locator('#editor-host .internal-embed > .anyview-embed').nth(1).locator('.anyview-embed-body').click({ position: { x: 40, y: 40 } });
	expect(await page.evaluate(() => window.__anyviewEmbeds.cardClicks())).toEqual([]);
	expect((await widgets(page)).map((item) => `${item.kind}:${item.line}:${item.standing}`)).toEqual(['card:1:true', 'card:2:true']);
	// The cursor stays where it was: a pointer inside an embedding does not move it.
	expect(await page.evaluate(() => window.__anyviewEmbeds.cursors())).toEqual([[3, 2]]);
	// Keys pressed with the focus inside the embedding never reach the note.
	await first.getByRole('button', { name: '下一页' }).focus();
	await page.keyboard.type('abc');
	await page.keyboard.press('Backspace');
	await page.keyboard.press('Enter');
	await page.keyboard.press('ArrowDown');
	expect(await editorDoc(page)).toBe(doc);
	expect(await page.evaluate(() => window.__anyviewEmbeds.cardClicks())).toEqual([]);
	// A card the plugin left to the host still takes its click as the host does.
	await page.evaluate(([at]) => window.__anyviewEmbeds.openEditor(`![[${at}]]\n说明一行\n`, { cards: [`![[${at}]]`], cursor: [2, 0] }), [HTML] as const);
	await settle(page);
	expect((await layout(page)).inCards).toBe(0);
	await page.locator('#editor-host .internal-embed').first().click();
	expect(await page.evaluate(() => window.__anyviewEmbeds.cardClicks())).toEqual([HTML]);
});

test('S06 a control inside an embedding that stands in one of the editor\'s widgets is used without the cursor going to the widget\'s line', async ({ page }) => {
	test.setTimeout(90_000);
	await open(page, ['docx', 'text']);
	await page.evaluate(([at, bytes]) => window.__anyviewEmbeds.setFileBase64(at, bytes), [DOCX, fixture('项目.docx')] as const);
	const doc = `![[${DOCX}]]\n![[${TEXT}]]\n说明一行\n`;
	// The host's widget for the first line, as for a callout: it runs the renderer, and is unfolded when the cursor comes onto its line.
	await editor(page, doc, { hostLines: [`![[${DOCX}]]`], cursor: [3, 2] });
	await expect(page.locator('#editor-host .cm-embed-block .anyview-embed').first()).toHaveAttribute('data-anyview-state', 'ready', { timeout: 60_000 });
	const count = Number(((await page.locator('#editor-host .cm-embed-block .anyview-embed-page').textContent()) ?? '').split('/')[1]);
	// Clicked as a reader would, with the pointer.
	await page.locator('#editor-host .cm-embed-block').getByRole('button', { name: '下一页' }).click();
	await expect(page.locator('#editor-host .cm-embed-block .anyview-embed-page')).toHaveText(`2 / ${count}`);
	await settle(page);
	// The cursor stays where it was, so the widget is not unfolded, and the note is as it was.
	expect(await page.evaluate(() => window.__anyviewEmbeds.cursors())).toEqual([[3, 2]]);
	expect(await editorDoc(page)).toBe(doc);
	expect((await widgets(page)).map((item) => `${item.kind}:${item.line}`)).toEqual(['host:1', 'block:2']);
	// A click on the embedding's own surface, as on anything it shows, is not one on the widget's line either.
	await page.locator('#editor-host .cm-embed-block .anyview-embed-body').click({ position: { x: 40, y: 40 } });
	await settle(page);
	expect(await page.evaluate(() => window.__anyviewEmbeds.cursors())).toEqual([[3, 2]]);
	expect((await widgets(page)).map((item) => `${item.kind}:${item.line}`)).toEqual(['host:1', 'block:2']);
	// Keys pressed with the focus inside it never reach the note either.
	await page.locator('#editor-host .cm-embed-block').getByRole('button', { name: '下一页' }).focus();
	await page.keyboard.type('abc');
	await page.keyboard.press('Enter');
	await page.keyboard.press('ArrowDown');
	expect(await editorDoc(page)).toBe(doc);
	expect(await page.evaluate(() => window.__anyviewEmbeds.cursors())).toEqual([[3, 2]]);
});

test('S07 an embedding paged forward comes back from out of view on the page it was on, and its label says so', async ({ page }) => {
	test.setTimeout(120_000);
	await open(page, ['docx']);
	await page.evaluate(([at, bytes]) => window.__anyviewEmbeds.setFileBase64(at, bytes), [DOCX, fixture('项目.docx')] as const);
	await page.evaluate((at) => window.__anyviewEmbeds.embed(at), DOCX);
	const host = page.locator('.anyview-embed').first();
	await expect(host).toHaveAttribute('data-anyview-state', 'ready', { timeout: 60_000 });
	const count = Number(((await host.locator('.anyview-embed-page').textContent()) ?? '').split('/')[1]);
	expect(count).toBeGreaterThanOrEqual(2);
	await host.getByRole('button', { name: '下一页' }).click();
	await expect(host.locator('.anyview-embed-page')).toHaveText(`2 / ${count}`);
	// Far out of view for a while: the embedding lets go of its engine. Coming near again shows the file on the page it was on.
	await page.evaluate(() => {
		const spacer = document.createElement('div');
		spacer.style.height = '7000px';
		document.body.appendChild(spacer);
	});
	await page.evaluate(() => window.scrollTo(0, document.body.scrollHeight));
	await expect(host).toHaveAttribute('data-anyview-state', 'idle', { timeout: 15_000 });
	await page.evaluate(() => window.scrollTo(0, 0));
	await expect(host).toHaveAttribute('data-anyview-state', 'ready', { timeout: 60_000 });
	await expect(host.locator('.anyview-embed-page')).toHaveText(`2 / ${count}`);
	await expect(host.getByRole('button', { name: '上一页' })).toBeEnabled();
});

test('S06 an embed written inside a code block is left as code, in reading mode as in live preview', async ({ page }) => {
	await open(page);
	// Reading mode: the host keeps the block as code, and nothing in it is taken.
	await reading(page, { html: '<div class="el-pre"><pre><code>![[资料/中文.txt]]\n</code></pre></div>', text: '```md\n![[资料/中文.txt]]\n```', id: 'r' });
	expect(await readingState(page, 'r')).toMatchObject({ embeds: 0, taken: 0, owned: 0 });
	await expect(page.locator('#r code')).toHaveText('![[资料/中文.txt]]\n');
	// Live preview: the syntax of the embed is inside code and stays as written.
	await editor(page, '```md\n![[资料/中文.txt]]\n```\n\n', { cursor: [4, 0] });
	await settle(page);
	expect(await layout(page)).toMatchObject({ attached: 0, cards: 0, slots: 0 });
	expect(await editorText(page)).toContain('![[资料/中文.txt]]');
	expect((await state(page)).count).toBe(0);
});
