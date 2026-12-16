import { describe, expect, it } from 'vitest';
import { acceptsExtension, extensionsFor, registrableExtensions } from '../../src/core/formats';
import type { Format } from '../../src/core/contracts';

/**
 * Scribe S10: from a tab that showed a text file, a PDF opened in the plugin's editor instead of the
 * host's reader. The host opens a file onto a tab whose view accepts the file's extension, and the
 * plugin's tab accepted every format that was enabled, PDF among them.
 */

const ALL: ReadonlySet<Format> = new Set<Format>(['text', 'html', 'csv', 'docx', 'xlsx', 'pptx', 'pdf']);

describe('what a tab of the plugin takes onto itself (Scribe S10)', () => {
	it('S10.1 a PDF is never taken onto a tab, however it is enabled', () => {
		expect(acceptsExtension('pdf', ALL)).toBe(false);
		expect(acceptsExtension('PDF', ALL)).toBe(false);
		// Nor is it registered as what opens a PDF, in either path.
		expect(registrableExtensions(ALL)).not.toContain('pdf');
	});

	it('S10.2 every other enabled format is taken onto a tab, and none that is disabled', () => {
		for (const format of ['text', 'html', 'csv', 'docx', 'xlsx', 'pptx'] as const) {
			for (const extension of extensionsFor(format)) expect(acceptsExtension(extension, ALL), extension).toBe(true);
			expect(acceptsExtension(extensionsFor(format)[0]!, new Set<Format>([])), format).toBe(false);
		}
		expect(acceptsExtension('TXT', ALL)).toBe(true);
		expect(acceptsExtension('png', ALL)).toBe(false);
		expect(acceptsExtension('', ALL)).toBe(false);
	});
});
