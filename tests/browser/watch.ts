import { expect, test as base, type Page } from '@playwright/test';

/**
 * The test every suite of the harness is to be written with: the page is recorded from before its first navigation, and the test fails
 * unless it ended without a request to anything but the loopback server and without an error.
 */
export const test = base.extend<{ watch: Watch }>({
	watch: [async ({ page }, use) => {
		const record = watch(page);
		await use(record);
		expectClean(record);
	}, { auto: true }],
});

/** Addresses of this project's own test server; nothing else may be contacted. */
const LOCAL_SERVER = 'http://127.0.0.1:4173';

/** What the test page did that a user's vault must never see. */
export type Watch = {
	/** Requests that left the loopback server. */
	external: string[];
	/** Uncaught errors and console errors, each with where it was reported. */
	errors: string[];
};

/** Starts recording the page's network and script failures. */
export function watch(page: Page): Watch {
	const record: Watch = { external: [], errors: [] };
	page.on('request', (request) => {
		if (/^https?:/i.test(request.url()) && !request.url().startsWith(LOCAL_SERVER)) record.external.push(request.url());
	});
	page.on('pageerror', (error) => record.errors.push(`pageerror: ${error.message}`));
	page.on('console', (message) => {
		if (message.type() === 'error') record.errors.push(`console: ${message.text()}`);
	});
	return record;
}

/** Fails unless the page contacted nothing else and reported no error. */
export function expectClean(record: Watch): void {
	expect(record.external).toEqual([]);
	expect(record.errors).toEqual([]);
}

export { expect };
