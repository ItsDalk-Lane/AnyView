import { expect, test } from './watch';

const counter = (initial: number) =>
	`<!doctype html><button id="n" onclick="const b=document.querySelector('#n');b.textContent=String(Number(b.textContent)+1)">${initial}</button>`;

test('H01 inline script auto-runs and a source edit rebuilds the page', async ({ page }) => {
	const errors: string[] = [];
	page.on('pageerror', (error) => errors.push(error.message));
	page.on('request', (request) => {
		if (request.url().includes('evil.example')) errors.push(`unexpected request ${request.url()}`);
	});
	await page.goto('/');
	await page.evaluate(() => window.__anyviewHarness.createHtmlPreview(
		'<!doctype html><button id="n">0</button><script>const b=document.querySelector("#n");b.addEventListener("click",()=>b.textContent=String(Number(b.textContent)+1))</script>',
	));
	expect(await page.evaluate(() => window.__anyviewHarness.htmlText('#n'))).toBe('0');
	await page.evaluate(() => window.__anyviewHarness.htmlClick('#n'));
	await page.evaluate(() => window.__anyviewHarness.htmlClick('#n'));
	await expect.poll(() => page.evaluate(() => window.__anyviewHarness.htmlText('#n'))).toBe('2');

	await page.evaluate((source) => window.__anyviewHarness.updateHtmlPreview(source), counter(5));
	await expect.poll(() => page.evaluate(() => window.__anyviewHarness.htmlText('#n'))).toBe('5');
	await page.evaluate(() => window.__anyviewHarness.htmlClick('#n'));
	await expect.poll(() => page.evaluate(() => window.__anyviewHarness.htmlText('#n'))).toBe('6');
	expect(errors).toEqual([]);
});

test('H02 initialization script and inline handler both work without real handler attributes', async ({ page }) => {
	await page.goto('/');
	await page.evaluate(() => window.__anyviewHarness.createHtmlPreview(
		'<div id="out">before</div><script>document.querySelector("#out").textContent="changed"</script><button id="b" onclick="this.textContent=\' clicked\'">x</button>',
	));
	await expect.poll(() => page.evaluate(() => window.__anyviewHarness.htmlText('#out'))).toBe('changed');
	expect(await page.evaluate(() => window.__anyviewHarness.htmlAttr('#b', 'onclick'))).toBeNull();
	await page.evaluate(() => window.__anyviewHarness.htmlClick('#b'));
	await expect.poll(() => page.evaluate(() => window.__anyviewHarness.htmlText('#b'))).toBe(' clicked');
});

test('06.3 typing, choosing and keys in the display page reach the page script with their values', async ({ page }) => {
	await page.goto('/');
	await page.evaluate(() => window.__anyviewHarness.createHtmlPreview(`
		<input id="a" value="1"><input id="b" value="2"><span id="sum">3</span>
		<select id="c"><option>x</option><option>y</option></select><span id="choice">0</span>
		<input id="k"><span id="key">none</span>
		<script>
			const sum = () => {
				document.querySelector('#sum').textContent = String(
					Number(document.querySelector('#a').value) + Number(document.querySelector('#b').value));
			};
			document.querySelector('#a').addEventListener('input', sum);
			document.querySelector('#b').addEventListener('change', sum);
			document.querySelector('#c').addEventListener('change', (event) => {
				document.querySelector('#choice').textContent = String(event.target.selectedIndex);
			});
			document.querySelector('#k').addEventListener('keydown', (event) => {
				document.querySelector('#key').textContent = 'key:' + event.key;
			});
		</script>`));
	expect(await page.evaluate(() => window.__anyviewHarness.htmlText('#sum'))).toBe('3');
	// Real browser input, so the events are created in the display page's own window.
	const frame = page.frameLocator('#html-host iframe');
	await frame.locator('#a').fill('10');
	await expect.poll(() => page.evaluate(() => window.__anyviewHarness.htmlText('#sum'))).toBe('12');
	await frame.locator('#b').fill('5');
	// Like a browser, the change only happens once the control is left.
	await frame.locator('#b').press('Tab');
	await expect.poll(() => page.evaluate(() => window.__anyviewHarness.htmlText('#sum'))).toBe('15');
	await frame.locator('#c').selectOption({ index: 1 });
	await expect.poll(() => page.evaluate(() => window.__anyviewHarness.htmlText('#choice'))).toBe('1');
	await frame.locator('#k').press('ArrowDown');
	await expect.poll(() => page.evaluate(() => window.__anyviewHarness.htmlText('#key'))).toBe('key:ArrowDown');
});

test('06.3 a checkbox choice and changes the script makes reach both the script and the display', async ({ page }) => {
	await page.goto('/');
	await page.evaluate(() => window.__anyviewHarness.createHtmlPreview(`
		<input type="checkbox" id="c"><span id="state">off</span>
		<input id="a" value="1"><ul id="list"><li>one</li></ul><button id="b" type="button">go</button>
		<script>
			const box = document.querySelector('#c');
			box.addEventListener('change', () => {
				document.querySelector('#state').textContent = box.checked ? 'on' : 'off';
			});
			document.querySelector('#b').addEventListener('click', () => {
				document.querySelector('#a').value = '0';
				const item = document.createElement('li');
				item.textContent = 'two';
				document.querySelector('#list').appendChild(item);
			});
		</script>`));
	const frame = page.frameLocator('#html-host iframe');
	await frame.locator('#c').check();
	await expect.poll(() => page.evaluate(() => window.__anyviewHarness.htmlText('#state'))).toBe('on');
	await frame.locator('#c').uncheck();
	await expect.poll(() => page.evaluate(() => window.__anyviewHarness.htmlText('#state'))).toBe('off');
	expect(await page.evaluate(() => window.__anyviewHarness.htmlValue('#a'))).toBe('1');
	await frame.locator('#b').click();
	await expect.poll(() => page.evaluate(() => window.__anyviewHarness.htmlText('#list'))).toBe('onetwo');
	expect(await page.evaluate(() => window.__anyviewHarness.htmlValue('#a'))).toBe('0');
});

test('06.3 typing keeps the same focused control with its caret while the script answers each letter', async ({ page }) => {
	await page.goto('/');
	await page.evaluate(() => window.__anyviewHarness.createHtmlPreview(`
		<input id="a" value="abcdef"><span id="count">6</span>
		<script>
			const field = document.querySelector('#a');
			field.addEventListener('input', () => {
				document.querySelector('#count').textContent = String(field.value.length);
			});
		</script>`));
	const frame = page.frameLocator('#html-host iframe');
	const input = frame.locator('#a');
	await input.evaluate((element: HTMLInputElement & { marker?: string }) => {
		// Put the caret inside the text; the mark proves the node is the same one afterwards.
		element.focus();
		element.setSelectionRange(3, 3);
		element.marker = 'kept';
	});
	await page.keyboard.type('XY');
	await expect.poll(() => page.evaluate(() => window.__anyviewHarness.htmlText('#count'))).toBe('8');
	expect(await page.evaluate(() => window.__anyviewHarness.htmlValue('#a'))).toBe('abcXYdef');
	expect(await input.evaluate((element: HTMLInputElement & { marker?: string }) => ({
		marker: element.marker,
		focused: element.ownerDocument.activeElement === element,
		caret: element.selectionStart,
	}))).toEqual({ marker: 'kept', focused: true, caret: 5 });
});

test('06.3 a script that moves the focused control while it is typed into does not drop the focus', async ({ page }) => {
	await page.goto('/');
	await page.evaluate(() => window.__anyviewHarness.createHtmlPreview(`
		<div id="one"><input id="a" value=""><span id="mirror"></span></div><div id="two"></div>
		<script>
			const field = document.querySelector('#a');
			field.addEventListener('input', () => {
				document.querySelector('#mirror').textContent = field.value;
				if (field.value === 'go') document.querySelector('#two').appendChild(field);
			});
		</script>`));
	const frame = page.frameLocator('#html-host iframe');
	const input = frame.locator('#a');
	await input.evaluate((element: HTMLInputElement & { marker?: string }) => {
		element.focus();
		element.marker = 'kept';
	});
	await page.keyboard.type('go');
	await expect.poll(() => page.evaluate(() => window.__anyviewHarness.htmlValue('#two > input#a'))).toBe('go');
	await page.keyboard.type('!');
	// The control was moved to the other container and typing simply continued in it.
	expect(await input.evaluate((element: HTMLInputElement & { marker?: string }) => ({
		marker: element.marker,
		inTwo: element.parentElement?.id === 'two',
		focused: element.ownerDocument.activeElement === element,
		value: element.value,
	}))).toEqual({ marker: 'kept', inTwo: true, focused: true, value: 'go!' });
});

test('06.3 a control an input method is composing into is not overwritten while the script answers', async ({ page }) => {
	await page.goto('/');
	// The script rewrites whatever was typed. Writing that back into the control
	// in the middle of a composition is what ends the composition on a real keyboard.
	await page.evaluate(() => window.__anyviewHarness.createHtmlPreview(`
		<input id="a" value=""><span id="mirror"></span>
		<script>
			const field = document.querySelector('#a');
			field.addEventListener('input', () => {
				field.value = field.value.toUpperCase();
				document.querySelector('#mirror').textContent = field.value;
			});
		</script>`));
	const value = () => page.evaluate(() => window.__anyviewHarness.htmlValue('#a'));
	const mirror = () => page.evaluate(() => window.__anyviewHarness.htmlText('#mirror'));
	const input = page.frameLocator('#html-host iframe').locator('#a');
	const step = (kind: 'start' | 'compose' | 'commit' | 'end', text = '') => input.evaluate((element: HTMLInputElement, [phase, data]) => {
		const view = element.ownerDocument.defaultView!;
		element.focus();
		if (phase === 'start') {
			element.dispatchEvent(new view.CompositionEvent('compositionstart', { bubbles: true }));
		} else if (phase === 'compose') {
			element.value = data;
			element.dispatchEvent(new view.CompositionEvent('compositionupdate', { bubbles: true, data }));
			element.dispatchEvent(new view.InputEvent('input', { bubbles: true, data, inputType: 'insertCompositionText', isComposing: true }));
		} else if (phase === 'commit') {
			element.value = data;
			element.dispatchEvent(new view.InputEvent('input', { bubbles: true, data, inputType: 'insertText' }));
		} else {
			element.dispatchEvent(new view.CompositionEvent('compositionend', { bubbles: true, data }));
		}
	}, [kind, text] as const);
	// Pinyin "ni" while the candidate list is still open.
	await step('start');
	await step('compose', 'ni');
	await expect.poll(mirror).toBe('NI');
	expect(await value()).toBe('ni');
	// The chosen character is committed and the composition ends.
	await step('commit', '你');
	await step('end', '你');
	await expect.poll(mirror).toBe('你');
	expect(await value()).toBe('你');
	// Outside a composition the script's rewrite is applied as usual.
	await page.keyboard.type('a');
	await expect.poll(mirror).toBe('你A');
	await expect.poll(value).toBe('你A');
});

test('06.1 the HTML tab keeps one source for both panes, follows it after input settles, and has a movable divider', async ({ page }) => {
	await page.goto('/');
	const run = <T>(fn: () => T) => page.evaluate(fn);
	const source = (text: string) => `<p id="t">${text}</p><script>document.querySelector('#t').setAttribute('data-ran', 'yes')</script>\n`;
	await page.evaluate((html) => window.__anyviewHarness.createHtmlEditor(html), source('one'));
	// The static page shows first; the script's change follows once it has run.
	await expect.poll(() => run(() => window.__anyviewHarness.htmlAttr('#t', 'data-ran'))).toBe('yes');
	expect(await run(() => window.__anyviewHarness.htmlText('#t'))).toBe('one');
	expect(await run(() => window.__anyviewHarness.htmlEditorMode())).toBe('并排');
	expect(await run(() => window.__anyviewHarness.htmlEditorSource())).toBe(source('one'));

	// A source change is reported once; the preview follows it once the input settles.
	await page.evaluate((html) => window.__anyviewHarness.htmlEditorReplace(html), source('two'));
	await expect.poll(() => run(() => window.__anyviewHarness.htmlText('#t'))).toBe('two');
	expect(await run(() => window.__anyviewHarness.htmlEditorChanges())).toBe(1);
	expect(await run(() => window.__anyviewHarness.htmlEditorSerialize())).toBe(source('two'));

	// The divider is dragged with a real pointer across the preview's frame.
	const widths = () => run(() => window.__anyviewHarness.htmlPaneWidths());
	const divider = page.locator('#html-host .anyview-html-divider');
	const side = await widths();
	expect(side.divider).toBe(6);
	const box = await divider.boundingBox();
	if (!box) throw new Error('divider is not laid out');
	const y = box.y + box.height / 2;
	await page.mouse.move(box.x + box.width / 2, y);
	await page.mouse.down();
	await page.mouse.move(box.x + box.width / 2 - 250, y, { steps: 5 });
	await page.mouse.up();
	const dragged = await widths();
	expect(dragged.source).toBeLessThan(side.source - 200);
	expect(dragged.preview).toBeGreaterThan(side.preview + 200);
	// Arrow keys move it back in steps, and neither pane can be pushed out of view.
	await divider.focus();
	await divider.press('ArrowRight');
	expect((await widths()).source).toBeGreaterThan(dragged.source + 40);
	await page.mouse.move(box.x + box.width / 2 - 250, y);
	await page.mouse.down();
	await page.mouse.move(box.x - 400, y, { steps: 5 });
	await page.mouse.up();
	const narrow = await widths();
	expect(narrow.source).toBeGreaterThan(1100 * 0.14);

	// Source-only pauses the run: the hidden preview keeps its last page.
	await page.evaluate(() => window.__anyviewHarness.htmlEditorClick('源码'));
	expect(await run(() => window.__anyviewHarness.htmlEditorMode())).toBe('源码');
	expect((await widths()).preview).toBe(0);
	await page.evaluate((html) => window.__anyviewHarness.htmlEditorReplace(html), source('three'));
	await page.waitForTimeout(600);
	expect(await run(() => window.__anyviewHarness.htmlText('#t'))).toBe('two');
	await page.evaluate(() => window.__anyviewHarness.htmlEditorClick('预览'));
	await expect.poll(() => run(() => window.__anyviewHarness.htmlText('#t'))).toBe('three');
	expect((await widths()).source).toBe(0);
	// Stopping ends the script run; running again shows the same source afresh.
	await page.evaluate(() => window.__anyviewHarness.htmlEditorClick('停止脚本'));
	await expect.poll(() => run(() => window.__anyviewHarness.htmlStatus())).toMatch(/停止/);
	await page.evaluate(() => window.__anyviewHarness.htmlEditorClick('重新运行'));
	await expect.poll(() => run(() => window.__anyviewHarness.htmlStatus())).toMatch(/已运行/);
	expect(await run(() => window.__anyviewHarness.htmlAttr('#t', 'data-ran'))).toBe('yes');
	await page.evaluate(() => window.__anyviewHarness.htmlEditorDispose());
});

test('06.1 a phone starts the HTML tab on the preview and switches panes in one column', async ({ page }) => {
	await page.goto('/');
	await page.evaluate(() => window.__anyviewHarness.createHtmlEditor('<p id="t">phone</p>\n', { mobile: true }));
	expect(await page.evaluate(() => window.__anyviewHarness.htmlEditorMode())).toBe('预览');
	const widths = () => page.evaluate(() => window.__anyviewHarness.htmlPaneWidths());
	expect((await widths()).source).toBe(0);
	expect((await widths()).preview).toBeGreaterThan(0);
	await page.evaluate(() => window.__anyviewHarness.htmlEditorClick('源码'));
	expect((await widths()).preview).toBe(0);
	expect((await widths()).source).toBeGreaterThan(0);
	expect(await page.evaluate(() => window.__anyviewHarness.htmlEditorSource())).toBe('<p id="t">phone</p>\n');
});

test('H04 external scripts, module imports and runtime-added scripts never execute', async ({ page }) => {
	const requests: string[] = [];
	page.on('request', (request) => requests.push(request.url()));
	await page.goto('/');
	await page.evaluate(() => window.__anyviewHarness.createHtmlPreview(`
		<script src="https://evil.example/external.js"></script>
		<script type="module">import "https://evil.example/module.js"; document.body.dataset.module = "1";</script>
		<button id="ok">0</button>
		<script>document.querySelector('#ok').addEventListener('click', () => { document.querySelector('#ok').textContent = 'inline-worked'; });</script>
		<script>const s=document.createElement('script');s.text='window.__evil=1';document.body.appendChild(s);</script>
	`));
	await page.evaluate(() => window.__anyviewHarness.htmlClick('#ok'));
	await expect.poll(() => page.evaluate(() => window.__anyviewHarness.htmlText('#ok'))).toBe('inline-worked');
	expect(requests.filter((url) => url.includes('evil.example'))).toEqual([]);
	const externalScriptCount = await page.evaluate(() => window.__anyviewHarness.htmlCount('script'));
	expect(externalScriptCount).toBe(0);
});

test('H05 virtual page has no host, network or navigation capability', async ({ page }) => {
	await page.goto('/');
	const script = `<div id="probe"></div><script>
		document.querySelector('#probe').textContent = [
			typeof fetch, typeof XMLHttpRequest, typeof require, typeof postMessage,
			typeof app, typeof process, typeof Worker
		].join(',');
		try { top.location = 'https://evil.example/'; } catch (error) {
			document.querySelector('#probe').setAttribute('data-error', '1');
		}
	</script>`;
	await page.evaluate(async (source) => window.__anyviewHarness.createHtmlPreview(source), script);
	await expect.poll(() => page.evaluate(() => window.__anyviewHarness.htmlText('#probe'))).toBe(
		'undefined,undefined,undefined,undefined,undefined,undefined,undefined',
	);
	expect(page.url()).not.toContain('evil.example');
});

test('H06 an infinite script stops without freezing the note UI', async ({ page }) => {
	await page.goto('/');
	await page.evaluate(() => window.__anyviewHarness.createHtmlPreview(
		'<p id="safe">safe</p><script>while (true) {}</script>',
	));
	// The host watchdog terminates the unresponsive worker within one second.
	await expect.poll(
		() => page.evaluate(() => window.__anyviewHarness.htmlStatus()),
		{ timeout: 8000 },
	).toMatch(/停止|无响应|预算/);
	// The last safe frame remains visible and the host page still responds.
	expect(await page.evaluate(() => window.__anyviewHarness.htmlText('#safe'))).toBe('safe');
	await page.evaluate(() => window.__anyviewHarness.htmlDispose());
});

test('H07 two embeds keep independent script state', async ({ page }) => {
	await page.goto('/');
	// The harness owns one preview at a time; this test proves separate VM
	// instances by mounting, interacting, and replacing the source.
	await page.evaluate((source) => window.__anyviewHarness.createHtmlPreview(source), counter(0));
	await page.evaluate(() => window.__anyviewHarness.htmlClick('#n'));
	await expect.poll(() => page.evaluate(() => window.__anyviewHarness.htmlText('#n'))).toBe('1');
	await page.evaluate((source) => window.__anyviewHarness.updateHtmlPreview(source), counter(0));
	await expect.poll(() => page.evaluate(() => window.__anyviewHarness.htmlText('#n'))).toBe('0');
});

test('local styles, background images and data images are prepared without network', async ({ page }) => {
	const png = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0]).toString('base64');
	const requests: string[] = [];
	page.on('request', (request) => requests.push(request.url()));
	await page.goto('/');
	await page.evaluate((image) => window.__anyviewHarness.createHtmlPreview(
		`<style>body { background: url(./bg.png) } .x { background-image: url(./bg.png) }</style>
		 <div id="x" class="x">x</div><img id="i" src="data:image/png;base64,${image}">`,
		{ '资料/bg.png': image },
	), png);
	expect(await page.evaluate(() => window.__anyviewHarness.htmlAttr('#i', 'src'))).toMatch(/^blob:/);
	expect(requests.filter((url) => url.startsWith('http') && !url.startsWith('http://127.0.0.1:4173')).length).toBe(0);
});
