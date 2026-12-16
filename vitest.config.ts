import { resolve } from 'node:path';
import { defineConfig } from 'vitest/config';

export default defineConfig({
	resolve: {
		alias: {
			'virtual:html-worker': resolve(import.meta.dirname, 'tests/unit/worker-stub.ts'),
			'virtual:office-assets': resolve(import.meta.dirname, 'tests/unit/office-stub.ts'),
			'virtual:pdf-edit-worker': resolve(import.meta.dirname, 'tests/unit/pdf-worker-stub.ts'),
		},
	},
	test: {
		include: ['tests/unit/**/*.test.ts'],
	},
});
