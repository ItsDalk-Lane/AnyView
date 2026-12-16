import { defineConfig } from '@playwright/test';

export default defineConfig({
	testDir: 'tests/browser',
	timeout: 30_000,
	fullyParallel: false,
	reporter: 'list',
	use: {
		baseURL: 'http://127.0.0.1:4173',
		headless: true,
	},
	webServer: {
		command: 'node scripts/browser-server.mjs',
		url: 'http://127.0.0.1:4173/',
		reuseExistingServer: false,
		timeout: 60_000,
	},
});
