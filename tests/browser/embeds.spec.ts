import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { expect, test as base, type Page } from '@playwright/test';
import { Uint8ArrayReader, Uint8ArrayWriter, ZipReader } from '@zip.js/zip.js';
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

/** Opens the page with the embedding side started and the note's sample files in the fake vault. */
async function open(page: Page, options: { mobile?: boolean; defaultHeight?: number } = {}) {
	await page.goto('/');
	await page.evaluate(async (settings) => {
		await window.__anyviewEmbeds.start(settings);
	}, options);
	await putText(page, '资料/中文.txt', '第一行\n\t第二行 😀\n');
	await putText(page, '资料/客户.csv', '姓名,金额\n甲,10\n乙,20\n');
	await putText(page, '资料/交互.html', '<!doctype html><button id="n">0</button><script>const b=document.querySelector("#n");b.addEventListener("click",()=>b.textContent=String(Number(b.textContent)+1))</script>');
}

async function putText(page: Page, path: string, text: string): Promise<void> {
	await page.evaluate(([at, content]) => window.__anyviewEmbeds.setFile(at, content), [path, text] as const);
}

async function putFixture(page: Page, path: string, name: string): Promise<void> {
	await page.evaluate(([at, bytes]) => window.__anyviewEmbeds.setFileBase64(at, bytes), [path, fixture(name)] as const);
}

type EmbedOptions = { title?: string; width?: number; height?: number; gap?: number };

const embed = (page: Page, path: string, options: EmbedOptions = {}) =>
	page.evaluate(([at, size]) => window.__anyviewEmbeds.embed(at, size), [path, options] as const);

const state = (page: Page) => page.evaluate(() => window.__anyviewEmbeds.state());

const containers = (page: Page) => page.evaluate(() => window.__anyviewEmbeds.containers());

const states = (page: Page) => page.evaluate(() => window.__anyviewEmbeds.containers().map((item) => item.state));

const opened = (page: Page) => page.evaluate(() => window.__anyviewEmbeds.opens().map((item) => item.path));

const refused = (page: Page, index = 0) => page.evaluate((at) => window.__anyviewEmbeds.refuses(at), index);

const next = (host: import('@playwright/test').Locator) => host.locator('.anyview-embed-page-button[aria-label="下一页"]');

/** One part of an Office file, read in the test itself. */
async function partOf(bytes: number[], name: string): Promise<string> {
	const reader = new ZipReader(new Uint8ArrayReader(new Uint8Array(bytes)), { useWebWorkers: false });
	try {
		const entry = (await reader.getEntries()).find((item) => item.filename === name);
		if (!entry || entry.directory) throw new Error(`missing ${name}`);
		return new TextDecoder().decode(await entry.getData(new Uint8ArrayWriter()));
	} finally {
		await reader.close();
	}
}

test('E02 a text embedding shows the saved file read-only at the default height, and opens a tab only when asked', async ({ page }) => {
	await open(page);
	await embed(page, '资料/中文.txt');
	expect(await containers(page)).toMatchObject([{ path: '资料/中文.txt', format: 'text', state: 'ready', title: '中文.txt', height: 420 }]);
	const host = page.locator('.anyview-embed').first();
	// Spaces and the tab of the saved text are kept, and there is nothing to type into.
	expect(await host.locator('.anyview-text-pre').textContent()).toContain('第一行\n\t第二行 😀');
	await expect(host.locator('textarea, input, [contenteditable="true"]')).toHaveCount(0);
	await expect(host.locator('.anyview-embed-pager')).toBeHidden();
	// Nothing asked for a tab yet; the only control offered is the one way into an editor.
	expect(await opened(page)).toEqual([]);
	expect(await host.locator('button:visible').allInnerTexts()).toEqual(['在标签页编辑']);
	await host.locator('.anyview-embed-open').click();
	expect(await opened(page)).toEqual(['资料/中文.txt']);
});

test('E02 a code file is shown as text too, and nothing in it is run', async ({ page }) => {
	await open(page);
	await putText(page, '资料/示例.py', 'print("你好")\n');
	await embed(page, '资料/示例.py');
	await expect.poll(() => states(page)).toEqual(['ready']);
	expect(await page.locator('.anyview-embed .anyview-text-pre').textContent()).toContain('print("你好")');
	expect((await state(page)).workersStarted).toBe(0);
});

test('E02 a size written in the note is honoured inside the allowed ranges and never grows past the note column', async ({ page }) => {
	await open(page);
	// No size at all: the embedding is as wide as the note's column and as high as the default.
	await embed(page, '资料/客户.csv');
	await embed(page, '资料/中文.txt', { title: '打开文档', width: 640, height: 360 });
	await embed(page, '资料/中文.txt', { width: 10, height: 10 });
	await embed(page, '资料/中文.txt', { width: 5000, height: 5000 });
	await expect.poll(() => states(page)).toEqual(['ready', 'ready', 'ready', 'ready']);
	const shown = await containers(page);
	expect(shown[0]).toMatchObject({ width: 700, height: 420 });
	// The title is the one the note gives.
	expect(shown[1]).toMatchObject({ title: '打开文档', width: 640, height: 360 });
	// Far outside the ranges: brought to their edges, and to the width of the note's column.
	expect(shown[2]).toMatchObject({ title: '中文.txt', width: 240, height: 120 });
	expect(shown[3]).toMatchObject({ width: 700, height: 1200 });
});

test('E02 on a phone an embedding is 300 high unless the note says otherwise; the desktop default follows the setting', async ({ page }) => {
	await open(page, { defaultHeight: 600 });
	await embed(page, '资料/中文.txt');
	await expect.poll(() => states(page)).toEqual(['ready']);
	expect((await containers(page))[0]?.height).toBe(600);
	await page.evaluate(() => window.__anyviewEmbeds.stop());
	await page.evaluate(() => window.__anyviewEmbeds.start({ mobile: true }));
	await embed(page, '资料/中文.txt');
	await embed(page, '资料/客户.csv', { height: 5000 });
	await expect.poll(() => states(page)).toEqual(['ready', 'ready']);
	// The phone's default is its own; a size the note writes is kept within the same range as on desktop.
	expect((await containers(page)).map((item) => item.height)).toEqual([300, 1200]);
	// On a phone one heavy file is opened at a time.
	await putText(page, '资料/页.html', '<!doctype html><p>x</p><script>document.querySelector("p").textContent+="!"</script>');
	await page.evaluate(() => window.__anyviewEmbeds.stop());
	await page.evaluate(() => window.__anyviewEmbeds.start({ mobile: true }));
	for (let index = 0; index < 4; index++) {
		await putText(page, `资料/页${index}.html`, '<!doctype html><p>x</p><script>document.querySelector("p").textContent+="!"</script>');
		await embed(page, `资料/页${index}.html`, { height: 120, gap: 0 });
	}
	await expect.poll(() => states(page)).toEqual(['ready', 'ready', 'ready', 'ready']);
	expect((await state(page)).peak).toBe(1);
});

test('E02 a CSV embedding shows the table for browsing and has no way to change a cell', async ({ page }) => {
	await open(page);
	await embed(page, '资料/客户.csv');
	const host = page.locator('.anyview-embed').first();
	await expect(host).toHaveAttribute('data-anyview-state', 'ready');
	// The saved rows, the header among them, each with its row number.
	expect(await host.locator('tbody tr').count()).toBe(3);
	expect(await host.locator('tbody tr').nth(1).locator('td').allTextContents()).toEqual(['2', '甲', '10']);
	// What edits a cell in the tab view does nothing here.
	await host.locator('tbody tr').nth(1).locator('td').nth(1).dblclick();
	await expect(host.locator('textarea')).toHaveCount(0);
	expect(await host.locator('button:visible').allInnerTexts()).toEqual(['在标签页编辑']);
	// Selecting text is allowed.
	expect(await host.locator('.anyview-embed-body').evaluate((el) => getComputedStyle(el).userSelect)).not.toBe('none');
});

test('E02 an HTML embedding runs the page once it is in view, takes its input, and offers no script of its own', async ({ page }) => {
	await open(page);
	await embed(page, '资料/交互.html');
	const host = page.locator('.anyview-embed').first();
	await expect(host).toHaveAttribute('data-anyview-state', 'ready');
	// The frame's own window runs no script: the page's script runs in the isolated runtime.
	expect(await host.locator('iframe').getAttribute('sandbox')).toBe('allow-same-origin');
	const frame = page.frameLocator('.anyview-embed iframe');
	await expect(frame.locator('#n')).toHaveText('0');
	await frame.locator('#n').click();
	await frame.locator('#n').click();
	await expect(frame.locator('#n')).toHaveText('2');
	// No source to edit, and nothing to write a changed page back with.
	await expect(host.locator('textarea')).toHaveCount(0);
	expect(await host.locator('button:visible').allInnerTexts()).toEqual(['在标签页编辑']);
	expect((await state(page)).workers).toBe(1);
});

test('E02 an embedding below the fold waits, and starts only when it comes near', async ({ page }) => {
	await open(page);
	await embed(page, '资料/交互.html', { gap: 1600 });
	expect(await states(page)).toEqual(['idle']);
	expect((await state(page)).workersStarted).toBe(0);
	await page.evaluate(() => window.scrollTo(0, document.body.scrollHeight));
	await expect.poll(() => states(page)).toEqual(['ready']);
	expect((await state(page)).workers).toBe(1);
});

test('E02 a missing file shows a message that can be retried, creates nothing, and shows the file once it exists', async ({ page }) => {
	await open(page);
	await embed(page, '资料/不存在.docx');
	const host = page.locator('.anyview-embed').first();
	await expect(host).toHaveAttribute('data-anyview-state', 'missing');
	await expect(host.locator('.anyview-embed-status')).toContainText('找不到文件：资料/不存在.docx');
	// Retrying without the file stays with the message; no empty document is ever made.
	await host.locator('.anyview-embed-retry').click();
	await expect(host).toHaveAttribute('data-anyview-state', 'missing');
	expect(await page.evaluate(() => window.__anyviewEmbeds.files())).not.toContain('资料/不存在.docx');
	// A second embedding waits for a file of another format.
	await embed(page, '资料/不存在.txt');
	await expect.poll(() => states(page)).toEqual(['missing', 'missing']);
	// The file appears: the embedding that waited for it shows it, the other one is untouched.
	await putText(page, '资料/不存在.txt', '后来才有');
	expect(await page.evaluate(() => window.__anyviewEmbeds.changed('资料/不存在.txt'))).toBe(1);
	await expect.poll(() => states(page)).toEqual(['missing', 'ready']);
	expect(await page.locator('.anyview-embed').nth(1).locator('.anyview-text-pre').textContent()).toBe('后来才有');
	await expect(page.locator('.anyview-embed').nth(1).locator('.anyview-embed-status')).toBeHidden();
});

test('E02 a file that cannot be shown says why and can be retried', async ({ page }) => {
	await open(page);
	// Bytes with a document's name but not a document's content.
	await putText(page, '资料/损坏.docx', '这不是文档');
	await embed(page, '资料/损坏.docx');
	const host = page.locator('.anyview-embed').first();
	await expect(host).toHaveAttribute('data-anyview-state', 'failed');
	await expect(host.locator('.anyview-embed-status')).toContainText('无法显示 损坏.docx');
	await expect(host.locator('.anyview-embed-retry')).toBeVisible();
	// Nothing is left running behind a failed embedding.
	expect((await state(page)).active).toBe(0);
	await putFixture(page, '资料/损坏.docx', '项目.docx');
	await host.locator('.anyview-embed-retry').click();
	await expect(host).toHaveAttribute('data-anyview-state', 'ready');
});

test('E02 a Word embedding is read-only: the engine fills the embedding, shows no toolbar, and refuses to export, undo or redo', async ({ page }) => {
	test.setTimeout(90_000);
	await open(page);
	await putFixture(page, '资料/项目.docx', '项目.docx');
	await embed(page, '资料/项目.docx');
	const host = page.locator('.anyview-embed').first();
	await expect(host).toHaveAttribute('data-anyview-state', 'ready', { timeout: 60_000 });
	// The engine was started read-only and given the embedding's height: its area is not collapsed.
	const area = await host.locator('.anyview-office-host').boundingBox();
	expect(area?.height).toBeGreaterThan(300);
	expect(await refused(page)).toEqual({ serialize: true, undo: true, redo: true });
	const engine = page.locator('.anyview-embed .anyview-office-shadow-host');
	await expect(engine.locator('[role="toolbar"]')).toHaveCount(0);
	// Tracked changes are still shown for reading; the buttons that would accept or reject one are not offered.
	expect(await engine.locator('[role="insertion"], [role="deletion"]').count()).toBeGreaterThan(0);
	expect(await engine.locator('.docx-review-accept:visible, .docx-review-reject:visible').count()).toBe(0);
	// Every control left is a way of reading: the outline, or the document as text. The engine's interface is in Chinese, as the plugin's is.
	const controls = await engine.locator('button:visible').evaluateAll((buttons) => buttons.map((button) => button.getAttribute('aria-label') ?? button.textContent ?? ''));
	expect(controls.filter((label) => label !== '读取文档文本' && !label.startsWith('显示文档大纲') && !label.startsWith('隐藏文档大纲'))).toEqual([]);
	// The host's own pager is there for a document of pages, as it is for a PDF: it turns to the second page and offers playback.
	const pager = host.locator('.anyview-embed-pager');
	await expect(pager).toBeVisible();
	await expect(host.locator('.anyview-embed-page')).toHaveText('1 / 2');
	await expect(host.getByRole('button', { name: '上一页' })).toBeDisabled();
	await host.getByRole('button', { name: '下一页' }).click();
	await expect(host.locator('.anyview-embed-page')).toHaveText('2 / 2');
	await expect(host.getByRole('button', { name: '上一页' })).toBeEnabled();
	await expect(host.getByRole('button', { name: '下一页' })).toBeDisabled();
	await expect(host.getByRole('button', { name: /播放/ })).toBeVisible();
});

test('E02 a read-only Word engine takes no typing and no decision on a tracked change', async ({ page }) => {
	test.setTimeout(90_000);
	await page.goto('/');
	const bytes = fixture('项目.docx');
	await page.evaluate(async (data) => {
		await window.__anyviewHarness.createOffice('docx', data, true);
	}, bytes);
	// The document part of the file the engine would save. (The container around it carries the time of saving, so the whole file is not compared.)
	const documentPart = async (): Promise<string> =>
		partOf(Array.from(new Uint8Array(await page.evaluate(() => window.__anyviewHarness.officeExport()))), 'word/document.xml');
	const before = await documentPart();
	expect((before.match(/<w:ins /g) ?? []).length).toBeGreaterThan(0);
	const engine = page.locator('.anyview-office-shadow-host');
	// The buttons are out of sight in a read-only engine; the page still has them, and the engine is asked directly.
	await engine.locator('.docx-review-accept').first().dispatchEvent('click');
	await engine.locator('.docx-review-reject').first().dispatchEvent('click');
	await engine.locator('[role="document"]').first().click({ force: true });
	await page.keyboard.type('在只读里输入');
	await page.keyboard.press('Backspace');
	await page.waitForTimeout(1000);
	// No change reached the host, and what the engine would save still holds every tracked change and none of the typing.
	expect(await page.evaluate(() => window.__anyviewHarness.officeChanged())).toBe(0);
	const after = await documentPart();
	expect((after.match(/<w:ins /g) ?? []).length).toBe((before.match(/<w:ins /g) ?? []).length);
	expect((after.match(/<w:del /g) ?? []).length).toBe((before.match(/<w:del /g) ?? []).length);
	expect(after).not.toContain('在只读里输入');
	await page.evaluate(() => window.__anyviewHarness.officeDispose());
});

test('E02 an Excel embedding is read-only at the engine: a change sent to a read-only engine is refused', async ({ page }) => {
	test.setTimeout(90_000);
	await open(page);
	await putFixture(page, '资料/销量.xlsx', '销量.xlsx');
	await embed(page, '资料/销量.xlsx');
	const host = page.locator('.anyview-embed').first();
	await expect(host).toHaveAttribute('data-anyview-state', 'ready', { timeout: 60_000 });
	expect(await refused(page)).toEqual({ serialize: true, undo: true, redo: true });
	// The same engine, mounted read-only the way the embedding mounts it, refuses an edit.
	await page.evaluate(() => window.__anyviewEmbeds.stop());
	const readOnly = await page.evaluate(async (bytes) => {
		await window.__anyviewHarness.createOffice('xlsx', bytes, true);
		return window.__anyviewHarness.officeXlsxSetC2('4');
	}, fixture('销量.xlsx'));
	expect(readOnly.ok).toBe(false);
	await page.evaluate(() => window.__anyviewHarness.officeDispose());
});

test('E02 a PowerPoint embedding pages with its own buttons and plays read-only with the arrow keys', async ({ page }) => {
	test.setTimeout(90_000);
	await open(page);
	await putFixture(page, '资料/演示.pptx', '演示.pptx');
	await embed(page, '资料/演示.pptx', { width: 640, height: 360 });
	const host = page.locator('.anyview-embed').first();
	await expect(host).toHaveAttribute('data-anyview-state', 'ready', { timeout: 60_000 });
	const first = (await containers(page))[0]!;
	const count = first.pageCount;
	expect(count).toBeGreaterThanOrEqual(3);
	expect(first.page).toBe(1);
	expect(first.width).toBe(640);
	await expect(host.locator('.anyview-embed-page')).toHaveText(`1 / ${count}`);
	await expect(host.locator('.anyview-embed-page-button[aria-label="上一页"]')).toBeDisabled();
	await host.locator('.anyview-embed-page-button[aria-label="上一页"]').click({ force: true });
	await expect(host.locator('.anyview-embed-page')).toHaveText(`1 / ${count}`);
	await next(host).click();
	await expect(host.locator('.anyview-embed-page')).toHaveText(`2 / ${count}`);
	// Playback takes the arrow keys of the embedding only, and Esc gives them back.
	await host.locator('.anyview-embed-page-button', { hasText: '播放' }).click();
	await expect(host).toHaveClass(/is-playing/);
	await page.keyboard.press('ArrowRight');
	await expect(host.locator('.anyview-embed-page')).toHaveText(`3 / ${count}`);
	await page.keyboard.press('Escape');
	await expect(host).not.toHaveClass(/is-playing/);
	await page.keyboard.press('ArrowLeft');
	await expect(host.locator('.anyview-embed-page')).toHaveText(`3 / ${count}`);
	expect(await refused(page)).toEqual({ serialize: true, undo: true, redo: true });
});

test('E02 the same file embedded twice keeps a page of its own at each place', async ({ page }) => {
	test.setTimeout(90_000);
	await open(page);
	await putFixture(page, '资料/演示.pptx', '演示.pptx');
	await embed(page, '资料/演示.pptx', { height: 300 });
	await embed(page, '资料/演示.pptx', { height: 300 });
	await expect.poll(() => states(page), { timeout: 60_000 }).toEqual(['ready', 'ready']);
	const second = page.locator('.anyview-embed').nth(1);
	const count = (await containers(page))[0]!.pageCount;
	await next(second).click();
	await expect(second.locator('.anyview-embed-page')).toHaveText(`2 / ${count}`);
	await expect(page.locator('.anyview-embed').nth(0).locator('.anyview-embed-page')).toHaveText(`1 / ${count}`);
	// Two embeddings are two displays: the engine was asked for each.
	expect((await state(page)).previews).toBe(2);
});

test('E02 an embedding that goes out of view lets go of its page and engine, and comes back at the newest saved version', async ({ page }) => {
	await open(page);
	await putText(page, '资料/计数.html', '<!doctype html><p id="t">0</p><script>let n=0;const t=document.querySelector("#t");t.addEventListener("click",()=>{n++;t.textContent=String(n)})</script>');
	await embed(page, '资料/中文.txt');
	await embed(page, '资料/计数.html', { gap: 1600 });
	// At the top of the note only the first is near.
	await expect.poll(() => states(page)).toEqual(['ready', 'idle']);
	await page.evaluate(() => window.scrollTo(0, document.body.scrollHeight));
	await expect.poll(() => states(page)).toEqual(['idle', 'ready']);
	const frame = page.frameLocator('.anyview-embed iframe');
	await frame.locator('#t').click();
	await expect(frame.locator('#t')).toHaveText('1');
	expect((await state(page)).workers).toBe(1);
	const before = (await state(page)).previews;
	// Back to the top: the page below lets go of its engine; the one above is shown again.
	await page.evaluate(() => window.scrollTo(0, 0));
	await expect.poll(() => states(page)).toEqual(['ready', 'idle']);
	expect((await state(page)).workers).toBe(0);
	// The file is saved elsewhere meanwhile; coming near again shows that version, not the one seen before.
	await putText(page, '资料/计数.html', '<!doctype html><p id="t">新版本</p>');
	await page.evaluate(() => window.scrollTo(0, document.body.scrollHeight));
	await expect.poll(() => states(page)).toEqual(['idle', 'ready']);
	await expect(frame.locator('#t')).toHaveText('新版本');
	expect((await state(page)).previews).toBe(before + 2);
});

test('E05 a changed file reloads only the embeddings that show it, and the same saved version reloads nothing', async ({ page }) => {
	await open(page);
	await embed(page, '资料/中文.txt');
	await embed(page, '资料/客户.csv');
	await embed(page, '资料/客户.csv');
	await expect.poll(() => states(page)).toEqual(['ready', 'ready', 'ready']);
	const before = (await state(page)).previews;
	// The CSV was saved by an editor tab elsewhere: its two embeddings look again, the text one does not.
	await putText(page, '资料/客户.csv', '姓名,金额\n甲,10\n乙,20\n丙,30\n');
	expect(await page.evaluate(() => window.__anyviewEmbeds.changed('资料/客户.csv'))).toBe(2);
	await expect(page.locator('.anyview-embed').nth(1).locator('tbody tr')).toHaveCount(4);
	await expect(page.locator('.anyview-embed').nth(2).locator('tbody tr')).toHaveCount(4);
	expect((await state(page)).previews).toBe(before + 2);
	// The host reports the same change twice for one saved version: nothing is shown a second time.
	expect(await page.evaluate(() => window.__anyviewEmbeds.changed('资料/客户.csv'))).toBe(2);
	await page.evaluate(() => window.__anyviewEmbeds.settle());
	expect((await state(page)).previews).toBe(before + 2);
	expect(await page.evaluate(() => window.__anyviewEmbeds.readCount('资料/中文.txt'))).toBe(1);
});

test('E05 a renamed file is followed to its new path; a deleted one leaves a message that lifts when it is back', async ({ page }) => {
	await open(page);
	await embed(page, '资料/中文.txt');
	await expect(page.locator('.anyview-embed').first()).toHaveAttribute('data-anyview-state', 'ready');
	await page.evaluate(() => window.__anyviewEmbeds.renameFile('资料/中文.txt', '资料/改名.txt'));
	expect(await page.evaluate(() => window.__anyviewEmbeds.renamed('资料/中文.txt', '资料/改名.txt'))).toBe(1);
	await expect(page.locator('.anyview-embed').first()).toHaveAttribute('data-anyview-path', '资料/改名.txt');
	await expect(page.locator('.anyview-embed').first().locator('.anyview-embed-title')).toHaveText('改名.txt');
	await page.evaluate(() => window.__anyviewEmbeds.removeFile('资料/改名.txt'));
	expect(await page.evaluate(() => window.__anyviewEmbeds.deleted('资料/改名.txt'))).toBe(1);
	await expect(page.locator('.anyview-embed').first()).toHaveAttribute('data-anyview-state', 'missing');
	await expect(page.locator('.anyview-embed').first().locator('.anyview-embed-status')).toContainText('文件已不存在');
	// The embedding keeps its place, and shows the file again when it is back.
	await putText(page, '资料/改名.txt', '回来');
	expect(await page.evaluate(() => window.__anyviewEmbeds.changed('资料/改名.txt'))).toBe(1);
	await expect(page.locator('.anyview-embed').first()).toHaveAttribute('data-anyview-state', 'ready');
	expect(await page.locator('.anyview-embed').first().locator('.anyview-text-pre').textContent()).toBe('回来');
});

test('E05 a reload lands on the last page when the page it was on no longer exists, and the tab opens where the embedding is', async ({ page }) => {
	await open(page);
	await putFixture(page, '资料/合同.pdf', '合同.pdf');
	await embed(page, '资料/合同.pdf', { height: 520 });
	const host = page.locator('.anyview-embed').first();
	await expect(host).toHaveAttribute('data-anyview-state', 'ready');
	const count = (await containers(page))[0]!.pageCount;
	expect(count).toBeGreaterThanOrEqual(2);
	await next(host).click();
	await expect(host.locator('.anyview-embed-page')).toHaveText(`2 / ${count}`);
	expect(await opened(page)).toEqual([]);
	// "在标签页编辑" opens the PDF at the page the embedding is on.
	await host.locator('.anyview-embed-open').click();
	expect(await page.evaluate(() => window.__anyviewEmbeds.opens())).toMatchObject([{ path: '资料/合同.pdf', page: 2 }]);
	// The saved file now has fewer pages: the embedding lands on the last one, not past the end.
	await putFixture(page, '资料/合同.pdf', '边界/扫描页.pdf');
	expect(await page.evaluate(() => window.__anyviewEmbeds.changed('资料/合同.pdf'))).toBe(1);
	await expect(host.locator('.anyview-embed-page')).toHaveText('1 / 1');
	expect((await containers(page))[0]?.page).toBe(1);
});

test('E05 twenty heavy embeddings open two at a time, let go when far away, and leave nothing running when closed', async ({ page }) => {
	test.setTimeout(120_000);
	await open(page);
	for (let index = 0; index < 20; index++) {
		await putText(page, `资料/页${index}.html`, `<!doctype html><p id="t">${index}</p><script>document.querySelector("#t").textContent+="!"</script>`);
	}
	for (let index = 0; index < 20; index++) {
		await embed(page, `资料/页${index}.html`, { height: 120, gap: 0 });
		// However many wait for their turn, two engines are opened at most.
		const now = await state(page);
		expect(now.active).toBeLessThanOrEqual(2);
		expect(now.inFlight).toBeLessThanOrEqual(2);
	}
	const seenReady = new Set<number>();
	const remember = async (): Promise<void> => {
		(await containers(page)).forEach((item, index) => {
			if (item.state === 'ready') seenReady.add(index);
		});
	};
	// Scroll the note through: every embedding shows once it is near, and the ones left behind let go.
	for (let step = 0; step < 10; step++) {
		await page.evaluate((at) => window.scrollTo(0, at * 350), step);
		await page.waitForTimeout(450);
		await remember();
		const now = await state(page);
		expect(now.active).toBeLessThanOrEqual(2);
		expect(now.inFlight).toBeLessThanOrEqual(2);
	}
	expect((await state(page)).peak).toBe(2);
	await page.evaluate(() => window.scrollTo(0, document.body.scrollHeight));
	await expect.poll(async () => (await containers(page))[19]?.state, { timeout: 30_000 }).toBe('ready');
	await remember();
	expect([...seenReady].sort((a, b) => a - b)).toEqual(Array.from({ length: 20 }, (_, index) => index));
	// At the end of the note the ones far above have let go of their engines; the near ones keep theirs.
	await expect.poll(async () => (await containers(page)).filter((item) => item.state === 'idle').length, { timeout: 15_000 }).toBeGreaterThan(5);
	const after = await containers(page);
	const near = after.filter((item) => item.state === 'ready').length;
	expect(after.filter((item) => item.state === 'idle').length + near).toBe(20);
	// Exactly the embeddings on screen keep a running page script.
	expect((await state(page)).workers).toBe(near);
	// Closing the note ends every embedding and every page script.
	await page.evaluate(() => window.__anyviewEmbeds.stop());
	expect((await state(page)).workers).toBe(0);
	expect((await state(page)).count).toBe(0);
	await expect(page.locator('.anyview-embed')).toHaveCount(0);
});

test('E05 nothing done inside an embedding writes a file or asks for a tab', async ({ page }) => {
	await open(page);
	await embed(page, '资料/客户.csv');
	await embed(page, '资料/交互.html');
	await expect.poll(() => states(page)).toEqual(['ready', 'ready']);
	const before = await page.evaluate(() => window.__anyviewEmbeds.files());
	// Typing, pasting cells, dropping a picture and asking to save, all with the focus inside an embedding.
	await page.locator('.anyview-embed').first().locator('tbody td').first().click();
	await page.keyboard.type('改过的');
	await page.keyboard.press('Control+s');
	await page.keyboard.press('Control+Shift+s');
	await page.evaluate(() => {
		const table = document.querySelector('.anyview-embed table')!;
		const clip = new DataTransfer();
		clip.setData('text/plain', 'x\ty\n1\t2');
		table.dispatchEvent(new ClipboardEvent('paste', { bubbles: true, cancelable: true, clipboardData: clip }));
		const drop = new DataTransfer();
		drop.items.add(new File(['not an image'], '图片.png', { type: 'image/png' }));
		table.dispatchEvent(new DragEvent('drop', { bubbles: true, cancelable: true, dataTransfer: drop }));
		table.dispatchEvent(new KeyboardEvent('keydown', { key: 's', ctrlKey: true, bubbles: true }));
	});
	const frame = page.frameLocator('.anyview-embed iframe');
	await frame.locator('#n').click();
	await expect(frame.locator('#n')).toHaveText('1');
	// No file was added, none was changed, and no tab was asked for.
	expect(await page.evaluate(() => window.__anyviewEmbeds.files())).toEqual(before);
	expect(await page.evaluate(() => window.__anyviewEmbeds.fileText('资料/客户.csv'))).toBe('姓名,金额\n甲,10\n乙,20\n');
	expect(await page.evaluate(() => window.__anyviewEmbeds.fileText('资料/交互.html'))).toContain('0</button>');
	expect(await opened(page)).toEqual([]);
	await expect(page.locator('.anyview-embed textarea')).toHaveCount(0);
});
