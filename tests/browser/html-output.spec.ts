/**
 * Scribe S13, at the boundary the report was made at: the page with a picture and a script, shown by the display page from
 * the source a tab holds. The community edition runs no script of the page: the picture is shown, the scripts are said to
 * be not run, the counters stay as the source wrote them, and rendering again shows the same source afresh.
 */
import { expect, test } from './watch';

/** The report's page 01, as it is: a result in an `output`, written as its text — and a second one written as its value. */
const PAGE = `<!doctype html><html><head><title>图文页</title><style>body{font-family:sans-serif}</style></head><body>
<h2>本周进度</h2>
<table><tr><th>工作项</th><th>负责人</th><th>进度</th></tr><tr><td>用户访谈</td><td>李明</td><td>100%</td></tr></table>
<img src="风景.png" alt="风景" width="120">
<h3>试一试交互</h3>
<button id="add">点我计数</button> <output id="count" for="add" aria-live="polite">0</output>
<input id="name" placeholder="你的名字"> <span id="greet">你好，访客</span>
<output id="twice" name="twice">0</output>
<script>
  let n = 0;
  const count = document.getElementById('count');
  document.getElementById('add').addEventListener('click', () => {
    n += 1;
    count.textContent = String(n);
  });
  const name = document.getElementById('name');
  const greet = document.getElementById('greet');
  name.addEventListener('input', () => {
    greet.textContent = '你好，' + (name.value || '访客');
  });
  // A result written as the output's value, as a browser takes it, and read back from the count's text.
  const twice = document.getElementById('twice');
  document.getElementById('add').addEventListener('click', () => {
    twice.value = String(Number(count.textContent) * 2);
  });
</script>
<script src="https://evil.example/counter.js"></script>
</body></html>`;

const shown = (selector: string) => `window.__anyviewHarness.htmlText('${selector}')`;
const click = (selector: string) => `window.__anyviewHarness.htmlClick('${selector}')`;

test('S13.1 the picture page is shown as it is; its scripts are said to be not run, and nothing of them executes', async ({ page }) => {
	const errors: string[] = [];
	page.on('pageerror', (error) => errors.push(error.message));
	page.on('request', (request) => {
		if (request.url().includes('evil.example')) errors.push(`unexpected request ${request.url()}`);
	});
	await page.goto('/');
	// A PNG signature, as the vault's picture: the loader checks the magic bytes and makes a blob of it.
	const png = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0]).toString('base64');
	await page.evaluate(([source, image]) => window.__anyviewHarness.createHtmlPreview(source, { '资料/风景.png': image }), [PAGE, png] as [string, string]);
	// The output is the element it is, with what says what it is the result of; no code sits in an attribute.
	expect(await page.evaluate(() => window.__anyviewHarness.htmlCount('output#count'))).toBe(1);
	expect(await page.evaluate(() => window.__anyviewHarness.htmlAttr('#count', 'for'))).toBe('add');
	expect(await page.evaluate(() => window.__anyviewHarness.htmlAttr('#count', 'aria-live'))).toBe('polite');
	expect(await page.evaluate(() => window.__anyviewHarness.htmlAttr('#add', 'onclick'))).toBeNull();
	expect(await page.evaluate(shown('#count'))).toBe('0');
	expect(await page.evaluate(shown('#greet'))).toBe('你好，访客');
	// The picture is loaded from the vault; the scripts are read out and said to be not run.
	expect(await page.evaluate(() => window.__anyviewHarness.htmlAttr('img', 'src'))).toMatch(/^blob:/);
	const diagnostics = await page.evaluate(() => window.__anyviewHarness.htmlDiagnostics());
	expect(diagnostics.join('\n')).toContain('社区版不执行脚本');
	expect(diagnostics.join('\n')).not.toContain('未知元素 output');

	// Pressed and typed into: nothing of the page's script answers, for none of it runs.
	await page.evaluate(click('#add'));
	await page.evaluate(click('#add'));
	expect(await page.evaluate(shown('#count'))).toBe('0');
	expect(await page.evaluate(shown('#twice'))).toBe('0');
	const frame = page.frameLocator('#html-host iframe');
	await frame.locator('#name').fill('青禾');
	await expect(frame.locator('#greet')).toHaveText('你好，访客');
	expect(errors).toEqual([]);
});

test('S13.2 in the tab, the counters stay as the source wrote them; rendering again shows the same source afresh; the source is not touched', async ({ page }) => {
	await page.goto('/');
	await page.evaluate((source) => window.__anyviewHarness.createHtmlEditor(source), PAGE);
	await page.evaluate(() => window.__anyviewHarness.htmlEditorClick('预览'));
	const frame = page.frameLocator('#html-host iframe');
	await expect(frame.locator('#count')).toHaveText('0');
	// The tab is the panes alone: no toolbar, no status row, no diagnostics panel standing in the content.
	await expect(page.locator('#html-host .anyview-html-toolbar')).toHaveCount(0);
	await expect(page.locator('#html-host .anyview-html-diagnostics')).toHaveCount(0);
	await frame.locator('#add').click();
	await frame.locator('#add').click();
	await expect(frame.locator('#count')).toHaveText('0');
	await expect(frame.locator('#twice')).toHaveText('0');
	expect(await page.evaluate(() => window.__anyviewHarness.htmlEditorChanges())).toBe(0);
	expect(await page.evaluate(() => window.__anyviewHarness.htmlEditorSource())).toBe(PAGE);
	expect(await page.evaluate(() => window.__anyviewHarness.htmlEditorSerialize())).toBe(PAGE);
	// Render again: from the source, as it is.
	await page.evaluate(() => window.__anyviewHarness.htmlEditorClick('重新渲染预览'));
	await expect(frame.locator('#count')).toHaveText('0');
	await expect(frame.locator('#twice')).toHaveText('0');
	await expect(frame.locator('#greet')).toHaveText('你好，访客');
	expect(await page.evaluate(() => window.__anyviewHarness.htmlEditorSource())).toBe(PAGE);
});
