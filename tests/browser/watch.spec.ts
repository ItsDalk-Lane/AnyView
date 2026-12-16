import { expect, test } from '@playwright/test';
import { expectClean, watch } from './watch';

test('a clean harness page has no outside request and no error', async ({ page }) => {
	const record = watch(page);
	await page.goto('/');
	await expect(page.locator('#harness-ready')).toHaveText('ready');
	expectClean(record);
});

test('console errors, uncaught errors and outside requests are each reported', async ({ page }) => {
	const record = watch(page);
	// Answered inside the test browser: nothing is sent anywhere.
	await page.route('https://outside.invalid/**', (route) => route.abort());
	await page.goto('/');
	await page.evaluate(() => {
		console.error('deliberate console error');
		void fetch('https://outside.invalid/never-sent').catch(() => undefined);
	});
	await expect.poll(() => record.external).toEqual(['https://outside.invalid/never-sent']);
	await page.evaluate(() => {
		setTimeout(() => {
			throw new Error('deliberate page error');
		}, 0);
	});
	// The refused request is reported twice: once as the request, once as the browser's own error line.
	await expect.poll(() => record.errors).toEqual([
		'console: deliberate console error',
		'console: Failed to load resource: net::ERR_FAILED',
		'pageerror: deliberate page error',
	]);
	expect(() => expectClean(record)).toThrow();
});
