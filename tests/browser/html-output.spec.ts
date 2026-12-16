/**
 * Scribe S13, at the boundary the report was made at: the page with a picture and a script, shown by the display page from
 * the source a tab holds, its script running apart from the note. Its `output` counters count; the name is answered; running
 * again starts over; the source is not touched; a script from outside is never fetched.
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

test('S13.1 the result of the picture page’s script counts, as text and as the output’s value, and the name is answered', async ({ page }) => {
	const errors: string[] = [];
	page.on('pageerror', (error) => errors.push(error.message));
	page.on('request', (request) => {
		if (request.url().includes('evil.example')) errors.push(`unexpected request ${request.url()}`);
	});
	await page.goto('/');
	await page.evaluate((source) => window.__anyviewHarness.createHtmlPreview(source, { '风景.png': '' }), PAGE);
	// The output is the element it is, with what says what it is the result of; no code sits in an attribute.
	expect(await page.evaluate(() => window.__anyviewHarness.htmlCount('output#count'))).toBe(1);
	expect(await page.evaluate(() => window.__anyviewHarness.htmlAttr('#count', 'for'))).toBe('add');
	expect(await page.evaluate(() => window.__anyviewHarness.htmlAttr('#count', 'aria-live'))).toBe('polite');
	expect(await page.evaluate(() => window.__anyviewHarness.htmlAttr('#add', 'onclick'))).toBeNull();
	expect(await page.evaluate(shown('#count'))).toBe('0');
	expect(await page.evaluate(shown('#greet'))).toBe('你好，访客');
	// The page no longer says the element was unknown, and nothing went wrong with the events.
	const status = await page.evaluate(() => window.__anyviewHarness.htmlStatus());
	expect(status).not.toContain('未知元素 output');
	expect(status).not.toContain('output');

	await page.evaluate(click('#add'));
	await page.evaluate(click('#add'));
	await expect.poll(() => page.evaluate(shown('#count'))).toBe('2');
	await expect.poll(() => page.evaluate(shown('#twice'))).toBe('4');

	// The name: typed in the display page, answered by the script.
	const frame = page.frameLocator('#html-host iframe');
	await frame.locator('#name').fill('青禾');
	await expect(frame.locator('#greet')).toHaveText('你好，青禾');
	await frame.locator('#name').fill('');
	await expect(frame.locator('#greet')).toHaveText('你好，访客');
	expect(errors).toEqual([]);
});

test('S13.2 in the tab, the counters count and start over when the page is run again; the source is not touched', async ({ page }) => {
	await page.goto('/');
	await page.evaluate((source) => window.__anyviewHarness.createHtmlEditor(source), PAGE);
	const frame = page.frameLocator('#html-host iframe');
	// At once, while the page's script is still being started: nothing of what the user does with the page then is dropped.
	await frame.locator('#add').click();
	await frame.locator('#add').click();
	await expect(frame.locator('#count')).toHaveText('2');
	await expect(frame.locator('#twice')).toHaveText('4');
	const diagnostics = await page.evaluate(() => document.querySelector('#html-host .anyview-html-diagnostics')?.textContent ?? '');
	expect(diagnostics).not.toContain('脚本请求尚未完成');
	expect(diagnostics).not.toContain('未知元素');
	// What the script wrote is shown, not written into the source.
	expect(await page.evaluate(() => window.__anyviewHarness.htmlEditorChanges())).toBe(0);
	expect(await page.evaluate(() => window.__anyviewHarness.htmlEditorSource())).toBe(PAGE);
	expect(await page.evaluate(() => window.__anyviewHarness.htmlEditorSerialize())).toBe(PAGE);
	// Run again: from the source, as it is.
	await page.evaluate(() => window.__anyviewHarness.htmlEditorClick('重新运行'));
	await expect(frame.locator('#count')).toHaveText('0');
	await expect(frame.locator('#twice')).toHaveText('0');
	await expect(frame.locator('#greet')).toHaveText('你好，访客');
	expect(await page.evaluate(() => window.__anyviewHarness.htmlEditorSource())).toBe(PAGE);
});
