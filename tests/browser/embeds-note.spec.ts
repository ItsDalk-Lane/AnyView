import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { expect, test as base, type Locator, type Page } from '@playwright/test';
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

/** The test note of chapter 12. */
const NOTE = [
	'[[资料/项目.docx|打开文档]]',
	'![[资料/项目.docx]]',
	'![[资料/销量.xlsx]]',
	'![[资料/演示.pptx|640x360]]',
	'![[资料/客户.csv]]',
	'![[资料/交互.html]]',
	'![[资料/示例.py]]',
	'![[资料/中文.txt]]',
	'![[资料/合同.pdf#page=2&height=400]]',
	'![文本](../资料/中文.txt)',
	'行内引用 ![[资料/客户.csv]] 后面还有文字。',
	'![[资料/不存在.docx]]',
].join('\n');

type Format = 'text' | 'html' | 'csv' | 'docx' | 'xlsx' | 'pptx' | 'pdf';
type EditorOptions = { live?: boolean; file?: string | null; hostLines?: string[]; cursor?: [number, number] };
type RenderOptions = { html: string; text?: string; lineStart?: number; id?: string; pass?: 'top' | 'twice' | 'nested' };

async function putText(page: Page, path: string, text: string): Promise<void> {
	await page.evaluate(([at, content]) => window.__anyviewEmbeds.setFile(at, content), [path, text] as const);
}

/** Opens the page with the embedding side started on the test note's folder, with the light formats on. */
async function open(page: Page, formats: Format[] = ['text', 'csv', 'html']) {
	await page.goto('/');
	await page.evaluate(async (enabled) => {
		await window.__anyviewEmbeds.start();
		window.__anyviewEmbeds.setEnabled(enabled);
	}, formats);
	await putText(page, '资料/中文.txt', '第一行\n第二行\n');
	await putText(page, '重复/中文.txt', '同名文件\n');
	await putText(page, '资料/客户.csv', '姓名,金额\n甲,10\n乙,20\n');
	await putText(page, '资料/示例.py', 'print("你好")\n');
	await putText(page, '资料/交互.html', '<!doctype html><button id="n">0</button><script>const b=document.querySelector("#n");b.addEventListener("click",()=>b.textContent=String(Number(b.textContent)+1))</script>');
}

const editor = (page: Page, doc: string, options: EditorOptions = {}) =>
	page.evaluate(([text, settings]) => window.__anyviewEmbeds.openEditor(text, settings), [doc, options] as const);

const settle = (page: Page) => page.evaluate(() => window.__anyviewEmbeds.settle());

const widgets = (page: Page) => page.evaluate(() => window.__anyviewEmbeds.editorWidgets());

const blocks = async (page: Page): Promise<number[]> => (await widgets(page)).filter((item) => item.kind === 'block').map((item) => item.line);

const markers = async (page: Page): Promise<Array<{ line: number; text: string }>> =>
	(await widgets(page)).filter((item) => item.kind === 'marker').map((item) => ({ line: item.line, text: item.text }));

const editorDoc = (page: Page) => page.evaluate(() => window.__anyviewEmbeds.editorDoc());

const editorText = (page: Page) => page.evaluate(() => window.__anyviewEmbeds.editorText());

const cursor = (page: Page, line: number, column = 0) => page.evaluate(([at, col]) => window.__anyviewEmbeds.editorCursor(at, col), [line, column] as const);

const state = (page: Page) => page.evaluate(() => window.__anyviewEmbeds.state());

/** What the editor's side asked for since the mark: every embedding stood, moved or ended. */
const embedLog = (page: Page, mark: number) => page.evaluate((from) => window.__anyviewEmbeds.embedLog().slice(from), mark);

const embeds = (page: Page): Locator => page.locator('#editor-host .anyview-embed');

const ready = (host: Locator, count: number) =>
	expect.poll(async () => host.locator('.anyview-embed[data-anyview-state="ready"]').count(), { timeout: 10_000 }).toBe(count);

/** Brings every embedding of a part of the page near, as a reader scrolling would, and waits for each to be shown. */
async function shownByScrolling(host: Locator): Promise<void> {
	const count = await host.locator('.anyview-embed').count();
	for (let index = 0; index < count; index++) {
		const one = host.locator('.anyview-embed').nth(index);
		await one.scrollIntoViewIfNeeded();
		await expect(one).toHaveAttribute('data-anyview-state', 'ready', { timeout: 10_000 });
	}
}

/** What the host is known to draw in reading mode for an embed of a file it cannot show itself. */
const link = (href: string, extra = '') => `<a class="internal-link${extra}" data-href="${href}" href="${href}">${href}</a>`;
const embedSpan = (src: string, extra = '') => `<span class="internal-embed file-embed${extra}">${link(src)}</span>`;

const reading = (page: Page, options: RenderOptions) =>
	page.evaluate((settings) => window.__anyviewEmbeds.renderReading(settings), options);

const readingState = (page: Page, id: string) => page.evaluate((at) => window.__anyviewEmbeds.readingState(at), id);

test('E04 own-line embeds become blocks, an inline one a mark with its block at the end of the line, and the text of the note is not touched', async ({ page }) => {
	await open(page);
	await editor(page, NOTE);
	// The plain link, the formats switched off, the PDF and the missing document of a switched-off format stay as written.
	expect(await blocks(page)).toEqual([5, 6, 7, 8, 10, 11]);
	expect(await markers(page)).toEqual([{ line: 11, text: '客户.csv' }]);
	expect(await editorDoc(page)).toBe(NOTE);
	// What is left in the editor is the note as written, with the mark standing for the inline embed.
	const text = await editorText(page);
	expect(text).toContain('[[资料/项目.docx|打开文档]]');
	expect(text).toContain('![[资料/项目.docx]]');
	expect(text).toContain('![[资料/合同.pdf#page=2&height=400]]');
	expect(text).toContain('行内引用 客户.csv 后面还有文字。');
	expect(text).not.toContain('![[资料/交互.html]]');
	await ready(page.locator('#editor-host'), 6);
	// The title is the one the note gives; the file it shows is the one the link leads to.
	const titles = await embeds(page).evaluateAll((nodes) => nodes.map((node) => node.querySelector('.anyview-embed-title')?.textContent ?? ''));
	expect(titles.slice(0, 4)).toEqual(['客户.csv', '交互.html', '示例.py', '中文.txt']);
	expect(titles[4]).toBe('文本');
	expect(await embeds(page).nth(4).locator('.anyview-text-pre').textContent()).toContain('第一行');
	// The page of the HTML embedding runs, inside the editor as elsewhere.
	await page.frameLocator('#editor-host .anyview-embed iframe').locator('#n').click();
	await expect(page.frameLocator('#editor-host .anyview-embed iframe').locator('#n')).toHaveText('1');
	expect(await editorDoc(page)).toBe(NOTE);
});

test('E04 a size in the note reaches the embedding in live preview', async ({ page }) => {
	await open(page);
	// A size written the wiki way, the Markdown way (a Markdown link is read from the note's folder), and one far outside the ranges;
	// the cursor is parked on the empty last line.
	await editor(page, '![[资料/中文.txt|300x200]]\n![300](../资料/客户.csv)\n![[资料/示例.py|9999x5]]\n', { cursor: [4, 0] });
	await ready(page.locator('#editor-host'), 3);
	const sizes = await page.evaluate(() => window.__anyviewEmbeds.containers().map((item) => [item.width, item.height]));
	expect(sizes).toEqual([[300, 200], [300, 420], [700, 120]]);
});

test('E04 the cursor on a line, or inside an inline embed, shows the syntax again; leaving restores the embedding without loading it again', async ({ page }) => {
	await open(page);
	await editor(page, NOTE);
	await ready(page.locator('#editor-host'), 6);
	const loaded = (await state(page)).previews;
	await cursor(page, 5, 0);
	await settle(page);
	expect(await blocks(page)).toEqual([6, 7, 8, 10, 11]);
	expect(await editorText(page)).toContain('![[资料/客户.csv]]');
	expect(await editorText(page)).not.toContain('![[资料/交互.html]]');
	await cursor(page, 1, 0);
	await settle(page);
	expect(await blocks(page)).toEqual([5, 6, 7, 8, 10, 11]);
	await ready(page.locator('#editor-host'), 6);
	// The embedding that was hidden was kept, not closed and opened again.
	expect((await state(page)).previews).toBe(loaded);
	// The cursor inside the inline embed shows the whole line as written; the words around it were never taken.
	await cursor(page, 11, 5);
	await settle(page);
	expect(await blocks(page)).toEqual([5, 6, 7, 8, 10]);
	expect(await markers(page)).toEqual([]);
	expect(await editorText(page)).toContain('行内引用 ![[资料/客户.csv]] 后面还有文字。');
	await cursor(page, 1, 0);
	await settle(page);
	expect(await blocks(page)).toEqual([5, 6, 7, 8, 10, 11]);
	expect((await state(page)).previews).toBe(loaded);
	expect(await editorDoc(page)).toBe(NOTE);
	// The cursor left alone for a while: the hidden embedding lets go of its engine, and comes back at its place.
	await cursor(page, 6, 0);
	await page.waitForTimeout(1800);
	await cursor(page, 1, 0);
	await expect(page.locator('#editor-host .anyview-embed[data-anyview-path="资料/交互.html"]')).toHaveAttribute('data-anyview-state', 'ready', { timeout: 10_000 });
	expect(await page.locator('#editor-host .anyview-embed[data-anyview-path="资料/交互.html"] iframe').count()).toBe(1);
});

test('E04 a selection across an embed, and cursors on several lines, hide what they touch and nothing else', async ({ page }) => {
	await open(page);
	await editor(page, NOTE);
	await ready(page.locator('#editor-host'), 6);
	await page.evaluate(() => window.__anyviewEmbeds.editorSelect(4, 0, 6, 2));
	await settle(page);
	expect(await blocks(page)).toEqual([7, 8, 10, 11]);
	await page.evaluate(() => window.__anyviewEmbeds.editorCursors([[1, 0], [12, 0]]));
	await settle(page);
	expect(await blocks(page)).toEqual([5, 6, 7, 8, 10, 11]);
	// Cursors on several lines at once hide what each of them touches and nothing else. (The page's own text
	// selection cannot hold several cursors, so this is asked of the editor's state directly.)
	expect(await page.evaluate(() => window.__anyviewEmbeds.linesWithCursors([[5, 0], [7, 0]]))).toEqual({ blocks: [6, 8, 10, 11], markers: [11], ranges: 2 });
	expect(await page.evaluate(() => window.__anyviewEmbeds.linesWithCursors([[11, 5], [6, 0]]))).toEqual({ blocks: [5, 7, 8, 10], markers: [], ranges: 2 });
	expect(await page.evaluate(() => window.__anyviewEmbeds.linesWithCursors([[1, 0], [12, 0]]))).toEqual({ blocks: [5, 6, 7, 8, 10, 11], markers: [11], ranges: 2 });
});

test('E04 code, escapes, properties, comments and plain links are left as text', async ({ page }) => {
	await open(page);
	await editor(page, [
		'---',
		'tags: ![[资料/客户.csv]]',
		'---',
		'```md',
		'![[资料/客户.csv]]',
		'```',
		'`![[资料/客户.csv]]`',
		'\\![[资料/客户.csv]]',
		'[[资料/客户.csv]]',
		'%% ![[资料/客户.csv]] %%',
		'',
		'    ![[资料/客户.csv]]',
		'![[资料/客户.csv]]',
	].join('\n'));
	// The only embed taken is the one on the last line.
	await expect.poll(() => blocks(page)).toEqual([13]);
	await ready(page.locator('#editor-host'), 1);
});

test('E04 an embed that is typed shows, undo takes it away, and lines added above keep the others as they were', async ({ page }) => {
	await open(page);
	await editor(page, '![[资料/中文.txt]]\n\n![[资料/客户.csv]]\n', { cursor: [4, 0] });
	await ready(page.locator('#editor-host'), 2);
	expect(await blocks(page)).toEqual([1, 3]);
	await cursor(page, 2, 0);
	await page.evaluate(() => window.__anyviewEmbeds.editorType('![[资料/示例.py]]'));
	// While the cursor is on the line the syntax is what is shown; the embedding comes with the cursor leaving.
	expect(await editorText(page)).toContain('![[资料/示例.py]]');
	await cursor(page, 4, 0);
	await expect.poll(() => blocks(page)).toEqual([1, 2, 3]);
	await ready(page.locator('#editor-host'), 3);
	const loaded = (await state(page)).previews;
	await page.evaluate(() => window.__anyviewEmbeds.editorUndo());
	await cursor(page, 4, 0);
	await expect.poll(() => blocks(page)).toEqual([1, 3]);
	await page.evaluate(() => window.__anyviewEmbeds.editorRedo());
	await cursor(page, 4, 0);
	await expect.poll(() => blocks(page)).toEqual([1, 2, 3]);
	await ready(page.locator('#editor-host'), 3);
	// A new line above moves every embedding down; none of them is closed and shown again.
	const shown = (await state(page)).previews;
	expect(shown).toBeGreaterThanOrEqual(loaded);
	const mark = (await page.evaluate(() => window.__anyviewEmbeds.embedLog())).length;
	await page.evaluate(() => window.__anyviewEmbeds.editorInsertLineBefore(1, '新的一行'));
	await expect.poll(() => blocks(page)).toEqual([2, 3, 4]);
	await settle(page);
	expect((await state(page)).previews).toBe(shown);
	await ready(page.locator('#editor-host'), 3);
	// Each went with its line, registrations included: nothing was closed, and nothing took another for a leftover.
	expect((await state(page)).count).toBe(3);
	expect(await embedLog(page, mark)).toEqual([
		'move 资料/中文.txt line 1 to 2',
		'move 资料/示例.py line 2 to 3',
		'move 资料/客户.csv line 3 to 4',
	]);
	expect(await editorDoc(page)).toBe('新的一行\n![[资料/中文.txt]]\n![[资料/示例.py]]\n![[资料/客户.csv]]\n');
	// A whole paragraph with two embeds pasted further down is embedded too, each in its own place. The line the
	// typing ended on shows its syntax until the cursor leaves it.
	await cursor(page, 5, 0);
	await page.evaluate(() => window.__anyviewEmbeds.editorType('\n![[资料/中文.txt]]\n![[资料/中文.txt]]'));
	await expect.poll(() => blocks(page)).toEqual([2, 3, 4, 6]);
	await cursor(page, 5, 0);
	await expect.poll(() => blocks(page)).toEqual([2, 3, 4, 6, 7]);
	expect((await state(page)).previews).toBe(shown + 2);
	expect(await editorDoc(page)).toBe('新的一行\n![[资料/中文.txt]]\n![[资料/示例.py]]\n![[资料/客户.csv]]\n\n![[资料/中文.txt]]\n![[资料/中文.txt]]');
});

test('E04 source mode shows every syntax, and five switches between the modes leave one embedding per place', async ({ page }) => {
	await open(page);
	await editor(page, NOTE);
	await ready(page.locator('#editor-host'), 6);
	for (let round = 0; round < 5; round++) {
		await page.evaluate(() => window.__anyviewEmbeds.editorLive(false));
		await settle(page);
		expect(await widgets(page)).toEqual([]);
		expect(await editorText(page)).toBe(NOTE);
		await page.evaluate(() => window.__anyviewEmbeds.editorLive(true));
		await settle(page);
		expect(await blocks(page)).toEqual([5, 6, 7, 8, 10, 11]);
		await ready(page.locator('#editor-host'), 6);
	}
	expect(await editorDoc(page)).toBe(NOTE);
	// Six embeddings of the note, and no seventh left over from any of the passes.
	expect((await state(page)).count).toBe(6);
	expect(await page.locator('.anyview-embed').count()).toBe(6);
});

test('E04 an editor that shows no note shows no embedding, and closing the note ends every one', async ({ page }) => {
	await open(page);
	await editor(page, NOTE, { file: null });
	await settle(page);
	expect(await widgets(page)).toEqual([]);
	await page.evaluate(() => window.__anyviewEmbeds.editorFile('笔记/验收.md'));
	await expect.poll(() => blocks(page)).toEqual([5, 6, 7, 8, 10, 11]);
	// Taken to another note: what was known about the first one is not shown there.
	await page.evaluate(() => window.__anyviewEmbeds.editorFile('别的笔记.md'));
	await expect.poll(() => blocks(page)).toEqual([5, 6, 7, 8, 10, 11]);
	// Seen from a note at the root of the vault, the link written relative to the first note leaves the vault.
	await expect(embeds(page).nth(4)).toHaveAttribute('data-anyview-state', 'missing');
	await expect(embeds(page).nth(4)).toHaveAttribute('data-anyview-path', '../资料/中文.txt');
	await page.evaluate(() => window.__anyviewEmbeds.editorFile('笔记/验收.md'));
	await ready(page.locator('#editor-host'), 6);
	await page.evaluate(() => window.__anyviewEmbeds.closeEditor());
	await settle(page);
	expect(await page.locator('.anyview-embed').count()).toBe(0);
	expect((await state(page)).count).toBe(0);
});

test('E04 keys pressed with the focus inside an embedding never reach the note', async ({ page }) => {
	await open(page);
	await editor(page, NOTE);
	await ready(page.locator('#editor-host'), 6);
	await page.locator('#editor-host .anyview-embed-open').first().focus();
	await page.keyboard.type('abc');
	await page.keyboard.press('Backspace');
	await page.keyboard.press('Enter');
	await page.keyboard.press('ArrowDown');
	await page.keyboard.press('ArrowUp');
	expect(await editorDoc(page)).toBe(NOTE);
	// The editor's own keys still work in the note itself.
	await page.evaluate(() => window.__anyviewEmbeds.editorCursors([[1, 3]]));
	await page.evaluate(() => window.__anyviewEmbeds.editorType('字'));
	expect(await editorDoc(page)).toBe(NOTE.replace('[[资料', '[[资字料'));
	await settle(page);
	expect(await blocks(page)).toEqual([5, 6, 7, 8, 10, 11]);
});

test('E04 a changed file is shown again in live preview, and a file that appears fills the embedding that waited for it', async ({ page }) => {
	await open(page);
	await editor(page, '![[资料/中文.txt]]\n![[资料/新.txt]]\n', { cursor: [3, 0] });
	await expect(page.locator('#editor-host .anyview-embed').nth(1)).toHaveAttribute('data-anyview-state', 'missing');
	await expect(embeds(page).first().locator('.anyview-text-pre')).toHaveText('第一行\n第二行\n');
	await putText(page, '资料/中文.txt', '改过了');
	await putText(page, '资料/新.txt', '后来才有');
	await page.evaluate(() => {
		window.__anyviewEmbeds.changed('资料/中文.txt');
		window.__anyviewEmbeds.changed('资料/新.txt');
		window.__anyviewEmbeds.follow();
	});
	await expect(embeds(page).first().locator('.anyview-text-pre')).toHaveText('改过了');
	await expect(embeds(page).nth(1)).toHaveAttribute('data-anyview-state', 'ready');
	await expect(embeds(page).nth(1).locator('.anyview-text-pre')).toHaveText('后来才有');
});

test('E04 when the host draws an embed widget of its own, the embedding goes inside it and the editor adds no second one', async ({ page }) => {
	await open(page);
	await editor(page, '![[资料/中文.txt]]\n![[资料/客户.csv]]\n', { hostLines: ['![[资料/中文.txt]]'], cursor: [3, 0] });
	// The host's widget for the first line holds the embedding the reading path stood there; the editor's own block is not added.
	await expect.poll(() => page.locator('#editor-host .anyview-embed[data-anyview-state="ready"]').count()).toBe(2);
	expect(await page.locator('#editor-host .cm-embed-block .anyview-embed').count()).toBe(1);
	expect(await page.locator('#editor-host .anyview-embed-slot').count()).toBe(1);
	const kinds = (await widgets(page)).map((item) => `${item.kind}:${item.line}`);
	expect(kinds).toEqual(['host:1', 'block:2']);
	expect(await editorDoc(page)).toBe('![[资料/中文.txt]]\n![[资料/客户.csv]]\n');
});

/** The shapes the host draws for the test note in reading mode. */
const READING = [
	`<p id="l1">${link('资料/项目.docx|打开文档')}</p>`,
	`<p id="l2">${embedSpan('资料/项目.docx')}</p>`,
	'<p id="l3">' + link('资料/销量.xlsx') + '</p>',
	`<p id="l4"><span class="internal-embed file-embed is-loaded" src="资料/演示.pptx" alt="640x360">${link('资料/演示.pptx')}</span></p>`,
	`<p id="l5">${embedSpan('资料/客户.csv')}</p>`,
	`<p id="l6">${embedSpan('资料/交互.html')}</p>`,
	'<p id="l7">' + link('资料/示例.py') + '</p>',
	`<p id="l8"><span class="internal-embed file-embed" src="资料/中文.txt" alt="中文.txt">${link('资料/中文.txt')}</span></p>`,
	'<p id="l9"><span class="internal-embed pdf-embed"><iframe class="pdf-embed" src="资料/合同.pdf#page=2&height=400"></iframe></span></p>',
	`<p id="l10"><span class="internal-embed file-embed" src="资料/中文.txt" alt="文本">${link('资料/中文.txt')}</span></p>`,
	`<p id="l11">行内引用 <span id="i11" class="internal-embed file-embed mod-unaligned">${link('资料/客户.csv')}</span> 后面还有文字。</p>`,
	'<p id="l12">' + link('资料/不存在.docx', ' is-unresolved') + '</p>',
].join('');

test('E03 reading mode stands an embedding in place of what the host drew for the shown formats, and leaves everything else as drawn', async ({ page }) => {
	await open(page);
	await reading(page, { html: READING, text: NOTE, id: 'r' });
	expect(await readingState(page, 'r')).toMatchObject({ embeds: 6, notes: [] });
	await shownByScrolling(page.locator('#r'));
	// The plain link still opens the file; a format switched off, the PDF and the missing one are as the host drew them.
	await expect(page.locator('#r #l1 a.internal-link')).toBeVisible();
	await expect(page.locator('#r #l2 .internal-embed')).toBeVisible();
	await expect(page.locator('#r #l3 a.internal-link')).toBeVisible();
	await expect(page.locator('#r #l4 .internal-embed')).toBeVisible();
	await expect(page.locator('#r #l9 iframe')).toHaveCount(1);
	await expect(page.locator('#r #l9 iframe')).toHaveAttribute('src', '资料/合同.pdf#page=2&height=400');
	await expect(page.locator('#r #l12 a.is-unresolved')).toBeVisible();
	// An embed with a line of its own takes the place of its paragraph, whatever the host drew: a link, or an embed node.
	for (const line of [5, 6, 7, 8, 10]) {
		await expect(page.locator(`#r #l${line}`)).toBeHidden();
		expect(await page.locator(`#r #l${line}`).evaluate((el) => el.previousElementSibling?.className ?? '')).toContain('anyview-embed');
	}
	// The sizes and titles come from the note, not from the drawing.
	expect(await page.locator('#r .anyview-embed').evaluateAll((nodes) => nodes.map((node) => [node.querySelector('.anyview-embed-title')?.textContent, node.getAttribute('data-anyview-path')]))).toEqual([
		['客户.csv', '资料/客户.csv'], ['交互.html', '资料/交互.html'], ['示例.py', '资料/示例.py'], ['中文.txt', '资料/中文.txt'], ['文本', '资料/中文.txt'], ['客户.csv', '资料/客户.csv'],
	]);
	expect(await page.locator('#r .anyview-embed').nth(4).getAttribute('aria-label')).toBe('文本');
	// An inline embed keeps the host's link in the sentence and hangs the display below the line.
	await expect(page.locator('#r #i11 a.internal-link')).toBeVisible();
	expect(await page.locator('#r #l11').textContent()).toBe('行内引用 资料/客户.csv 后面还有文字。');
	expect(await page.locator('#r #l11 + .anyview-embed').count()).toBe(1);
});

test('E03 being handed the same nodes again, or parts of them, adds nothing; unloading gives every node back', async ({ page }) => {
	await open(page);
	await reading(page, { html: READING, text: NOTE, id: 'r', pass: 'twice' });
	await reading(page, { html: READING, text: NOTE, id: 'n', pass: 'nested' });
	expect(await readingState(page, 'r')).toMatchObject({ embeds: 6, owned: 6, hidden: 5 });
	expect(await readingState(page, 'n')).toMatchObject({ embeds: 6, owned: 6, hidden: 5 });
	await shownByScrolling(page.locator('#r'));
	// The renderer lets go of the first note: its embeddings end and the host's nodes are theirs again.
	await page.evaluate(() => window.__anyviewEmbeds.unloadReading('r'));
	expect(await readingState(page, 'r')).toMatchObject({ embeds: 0, owned: 0, hidden: 0, notes: [] });
	await expect(page.locator('#r #l5 .internal-embed')).toBeVisible();
	await expect(page.locator('#r #l11 + .anyview-embed')).toHaveCount(0);
	// The other note keeps what it shows.
	expect((await readingState(page, 'n')).embeds).toBe(6);
	expect((await state(page)).count).toBe(6);
});

test('E03 without the lines of the note only a node that says it is an embed is taken, and a name that is not unique is not guessed', async ({ page }) => {
	await open(page);
	const html = `<p id="p1">${link('资料/项目.docx|打开文档')}</p><p id="p2">${embedSpan('资料/客户.csv')}</p><p id="p3">${embedSpan('中文.txt')}</p>`;
	await reading(page, { html, id: 'r' });
	await expect(page.locator('#r .anyview-embed')).toHaveAttribute('data-anyview-state', 'ready');
	expect(await page.locator('#r .anyview-embed').getAttribute('data-anyview-path')).toBe('资料/客户.csv');
	// A plain link is never taken without the note's text saying it is an embed.
	await expect(page.locator('#r #p1 a.internal-link')).toBeVisible();
	// Two files are called 中文.txt: the link stays, and a note names them both.
	await expect(page.locator('#r #p3 .internal-embed')).toBeVisible();
	await expect(page.locator('#r .anyview-embed-note')).toHaveCount(1);
	const note = (await readingState(page, 'r')).notes[0] ?? '';
	expect(note).toContain('资料/中文.txt');
	expect(note).toContain('重复/中文.txt');
	expect((await state(page)).count).toBe(1);
});

test('E03 with the lines of the note, a short name between same-named files is reported and left to the host', async ({ page }) => {
	await open(page);
	await reading(page, { html: `<p id="p">${embedSpan('中文.txt')}</p>`, text: '![[中文.txt]]', id: 'r' });
	expect(await readingState(page, 'r')).toMatchObject({ embeds: 0, owned: 0, notes: ['AnyView：有多个同名文件，未嵌入。请在链接里写明所在文件夹：资料/中文.txt、重复/中文.txt'] });
	await expect(page.locator('#r #p a.internal-link')).toBeVisible();
	// One of them goes away: the name belongs to one file now, and the link is followed.
	await page.evaluate(() => window.__anyviewEmbeds.removeFile('重复/中文.txt'));
	await page.evaluate(() => window.__anyviewEmbeds.follow());
	await expect(page.locator('#r .anyview-embed')).toHaveAttribute('data-anyview-state', 'ready');
	await expect(page.locator('#r .anyview-embed-note')).toHaveCount(0);
});

test('E03 an embed on its own line that the host drew as bare text, or as nothing, is taken only when nothing else could be meant', async ({ page }) => {
	await open(page);
	// The host left the syntax as text.
	await reading(page, { html: '<p id="a">![[资料/客户.csv]]</p>', text: '![[资料/客户.csv]]', id: 'a' });
	// The host drew nothing for the line, and the section is that one line.
	await reading(page, { html: '<p id="b"></p>', text: '![[资料/客户.csv]]', id: 'b' });
	await expect(page.locator('#a .anyview-embed')).toHaveAttribute('data-anyview-state', 'ready');
	await expect(page.locator('#b .anyview-embed')).toHaveAttribute('data-anyview-state', 'ready');
	// The line that held the syntax is taken out of view; the empty one is only marked as spoken for.
	await expect(page.locator('#a p')).toHaveClass(/anyview-embed-original/);
	await expect(page.locator('#b p')).not.toHaveClass(/anyview-embed-original/);
	// Two empty lines and two embeds: nothing says which is which, so both are left and the reason is recorded.
	await reading(page, { html: '<p></p><p></p>', text: '![[资料/客户.csv]]\n![[资料/客户.csv|别名]]', id: 'c' });
	expect(await readingState(page, 'c')).toMatchObject({ embeds: 0, owned: 0 });
	const lines = (await page.evaluate(() => window.__anyviewEmbeds.problems())).filter((item) => item.reason === 'unmatched-own-line').map((item) => item.line);
	expect([...new Set(lines)]).toEqual([1, 2]);
});

test('E03 a missing file is waited for in its place, and shown when it appears', async ({ page }) => {
	await open(page);
	await reading(page, { html: `<p id="p">${link('资料/新建.txt', ' is-unresolved')}</p>`, text: '![[资料/新建.txt]]', id: 'r' });
	await expect(page.locator('#r .anyview-embed')).toHaveAttribute('data-anyview-state', 'missing');
	await expect(page.locator('#r .anyview-embed-status')).toContainText('找不到文件：资料/新建.txt');
	await putText(page, '资料/新建.txt', '后来才有');
	await page.evaluate(() => {
		window.__anyviewEmbeds.changed('资料/新建.txt');
		window.__anyviewEmbeds.follow();
	});
	await expect(page.locator('#r .anyview-embed')).toHaveAttribute('data-anyview-state', 'ready');
	await expect(page.locator('#r .anyview-embed .anyview-text-pre')).toHaveText('后来才有');
});

test("E03 a Word embedding in reading mode is read-only, and the host's node comes back when the note is closed", async ({ page }) => {
	test.setTimeout(90_000);
	await open(page, ['docx']);
	await page.evaluate(([at, bytes]) => window.__anyviewEmbeds.setFileBase64(at, bytes), ['资料/项目.docx', fixture('项目.docx')] as const);
	await reading(page, { html: `<p id="p">${embedSpan('资料/项目.docx')}</p>`, text: '![[资料/项目.docx]]', id: 'r' });
	await expect(page.locator('#r .anyview-embed')).toHaveAttribute('data-anyview-state', 'ready', { timeout: 60_000 });
	expect(await page.evaluate(() => window.__anyviewEmbeds.refuses(0))).toEqual({ serialize: true, undo: true, redo: true });
	// Nothing edits; the pager and playback of a document with pages are there to read it, as for a PDF.
	await expect(page.locator('#r .anyview-embed-bar button:visible')).toHaveText(['‹', '›', '播放', '在标签页编辑']);
	await page.evaluate(() => window.__anyviewEmbeds.unloadReading('r'));
	await expect(page.locator('#r .anyview-embed')).toHaveCount(0);
	await expect(page.locator('#r #p .internal-embed')).toBeVisible();
	expect((await state(page)).count).toBe(0);
});
