import { expect, test } from './watch';

test('native text control receives focus, keys and composition events', async ({ page }) => {
	await page.goto('/');
	await expect(page.locator('#harness-ready')).toHaveText('ready');
	await page.evaluate(() => window.__anyviewHarness.create());
	const input = page.getByTestId('text-input');
	await input.focus();
	await input.pressSequentially('中文');
	await input.press('Enter');
	// Simulate an input method composition event pair.
	await input.dispatchEvent('compositionstart');
	await input.dispatchEvent('compositionend');
	const events = await page.evaluate(() => window.__anyviewHarness.events());
	expect(events).toContain('focus');
	expect(events).toContain('enter');
	expect(events).toContain('compositionstart');
	expect(events).toContain('compositionend');
	await expect(input).toHaveValue('中文\n');
});

test('destroy removes controls and listeners without unhandled errors', async ({ page }) => {
	const errors: string[] = [];
	page.on('pageerror', (error) => errors.push(error.message));
	await page.goto('/');
	await page.evaluate(() => window.__anyviewHarness.create());
	await page.getByTestId('text-input').pressSequentially('abc');
	await page.evaluate(() => window.__anyviewHarness.destroy());
	await expect(page.locator('#harness-input')).toHaveCount(0);
	await page.evaluate(() => window.__anyviewHarness.destroy());
	expect(errors).toEqual([]);
});

test('sha256 helper works in the browser', async ({ page }) => {
	await page.goto('/');
	const hash = await page.evaluate(() => window.__anyviewHarness.hash('abc'));
	expect(hash).toBe('ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad');
});

test('text editor keeps line endings, undo/redo and composition input', async ({ page }) => {
	const errors: string[] = [];
	page.on('pageerror', (error) => errors.push(error.message));
	await page.goto('/');
	await page.evaluate(() => window.__anyviewHarness.createEditor('A\r\nB\nC\rD'));
	await page.evaluate(() => window.__anyviewHarness.type(' changed'));
	await page.evaluate(() => window.__anyviewHarness.editorUndo());
	expect(await page.evaluate(() => window.__anyviewHarness.editorValue())).toBe('A\nB\nC\nD');
	await page.evaluate(() => window.__anyviewHarness.editorRedo());
	expect(await page.evaluate(() => window.__anyviewHarness.editorValue())).toBe('A\nB\nC\nD changed');

	// Composition text is ignored until compositionend commits one operation.
	await page.evaluate(() => {
		const area = document.querySelector('#editor-host textarea');
		if (!(area instanceof HTMLTextAreaElement)) throw new Error('missing editor');
		area.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true }));
		area.value = '';
		area.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertCompositionText' }));
		area.value = '中文';
		area.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true, data: '中文' }));
	});
	expect(await page.evaluate(() => window.__anyviewHarness.editorValue())).toBe('中文');
	await page.evaluate(() => window.__anyviewHarness.editorUndo());
	expect(await page.evaluate(() => window.__anyviewHarness.editorValue())).toBe('A\nB\nC\nD changed');
	await page.evaluate(() => window.__anyviewHarness.editorRedo());
	expect(await page.evaluate(() => window.__anyviewHarness.editorValue())).toBe('中文');
	expect(errors).toEqual([]);
});

test('serializing the browser editor preserves the original CRLF markers', async ({ page }) => {
	await page.goto('/');
	await page.evaluate(() => window.__anyviewHarness.createEditor('A\r\nB\nC\rD'));
	const bytes = await page.evaluate(() => window.__anyviewHarness.editorBytes());
	const text = new TextDecoder().decode(new Uint8Array(bytes));
	expect(text).toBe('A\r\nB\nC\rD');
	await page.evaluate(() => window.__anyviewHarness.editorDispose());
});
