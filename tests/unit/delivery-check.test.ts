import { createHash } from 'node:crypto';
import { mkdir, mkdtemp, rm, writeFile } from 'node:fs/promises';
import { homedir, tmpdir } from 'node:os';
import { join } from 'node:path';
import { afterEach, describe, expect, it } from 'vitest';
import { checkDelivery } from '../../scripts/delivery-check.mjs';

const MAIN = 'const anyview = "community";\n';
const MANIFEST = JSON.stringify({
	id: 'anyview',
	name: 'AnyView',
	version: '1.0.0',
	minAppVersion: '1.15.1',
	description: 'Open and edit text, code, CSV and HTML files, and preview DOCX, XLSX and PPTX files read-only inside the app.',
	author: 'study_superior',
	isDesktopOnly: false,
});
const WHOLE: Record<string, string> = {
	'main.js': MAIN,
	'manifest.json': MANIFEST,
	'styles.css': '.anyview-embed { display: block; }\n',
};

const roots: string[] = [];
afterEach(async () => {
	for (const root of roots.splice(0)) await rm(root, { recursive: true, force: true });
});

async function written(changes: Record<string, string | null>): Promise<string> {
	const root = await mkdtemp(join(tmpdir(), 'anyview-delivery-'));
	roots.push(root);
	for (const [path, content] of Object.entries({ ...WHOLE, ...changes })) {
		if (content === null) continue;
		await mkdir(join(root, path, '..'), { recursive: true });
		await writeFile(join(root, path), content);
	}
	return root;
}

const problemsOf = async (changes: Record<string, string | null>): Promise<string[]> => (await checkDelivery(await written(changes))).problems;
const digestOf = (text: string): string => createHash('sha256').update(text).digest('hex');

describe('the community-edition delivery check: exactly three files, self-contained', () => {
	it('accepts the three files, reports their size and digests, and produces a stable whole digest', async () => {
		const { problems, files, whole, size } = await checkDelivery(await written({}));
		expect(problems).toEqual([]);
		expect(files.map((one) => one.path)).toEqual(['main.js', 'manifest.json', 'styles.css']);
		expect(files.find((one) => one.path === 'main.js')).toEqual({
			path: 'main.js',
			bytes: Buffer.byteLength(MAIN),
			sha256: digestOf(MAIN),
		});
		expect(size).toBe(Object.values(WHOLE).reduce((sum, one) => sum + one.length, 0));
		expect(whole).toMatch(/^[0-9a-f]{64}$/);
		const again = await checkDelivery(await written({}));
		expect(again.whole).toBe(whole);
	});

	it('changes the digest when any byte, file or name changes', async () => {
		const whole = (await checkDelivery(await written({}))).whole;
		expect((await checkDelivery(await written({ 'main.js': `${MAIN}// more\n` }))).whole).not.toBe(whole);
		expect((await checkDelivery(await written({ 'styles.css': '.other {}\n' }))).whole).not.toBe(whole);
		expect((await checkDelivery(await written({ 'assets/extra.txt': 'x' }))).whole).not.toBe(whole);
	});

	it('requires exactly main.js, manifest.json and styles.css and rejects an assets directory or extra files', async () => {
		expect(await problemsOf({ 'main.js': null })).toEqual(['missing: main.js']);
		expect(await problemsOf({ 'styles.css': null, 'notes.txt': 'stray' })).toEqual([
			'missing: styles.css',
			'delivered but not part of a community plugin: notes.txt',
		]);
		expect(await problemsOf({ 'assets/office-manifest.json': '{}' })).toEqual([
			'delivered but not part of a community plugin: assets',
		]);
	});

	it('checks manifest identity and description rules', async () => {
		const withManifest = (changes: Record<string, unknown>): string => JSON.stringify({ ...JSON.parse(MANIFEST), ...changes });
		expect(await problemsOf({ 'manifest.json': withManifest({ id: 'other' }) })).toEqual(['manifest.json has id "other", not "anyview"']);
		expect(await problemsOf({ 'manifest.json': withManifest({ isDesktopOnly: true }) })).toEqual(['manifest.json has isDesktopOnly true, not false']);
		expect(await problemsOf({ 'manifest.json': withManifest({ main: 'plugin.js' }) })).toEqual(['manifest.json names "plugin.js" as its script']);
		expect(await problemsOf({ 'manifest.json': withManifest({ description: 'No period' }) })).toEqual([
			'manifest.json description does not end with a period',
		]);
		expect(await problemsOf({ 'manifest.json': withManifest({ description: `Too long. ${'x'.repeat(250)}.` }) })).toEqual([
			'manifest.json description is over 250 characters',
		]);
		expect(await problemsOf({ 'manifest.json': withManifest({ description: 'Preview docs 😀.' }) })).toEqual([
			'manifest.json description contains emoji',
		]);
		expect(await problemsOf({ 'manifest.json': 'no json here' })).toEqual([expect.stringMatching(/^manifest\.json is not JSON: /)]);
	});

	it('rejects engine, asset, source-map and build-machine references in main.js', async () => {
		const holding = (line: string): Promise<string[]> => problemsOf({ 'main.js': `${MAIN}// ${line}\n` });
		expect(await holding('node_modules/anything')).toEqual(['main.js holds "node_modules/", which is outside the delivery']);
		expect(await holding('http://127.0.0.1:4173/harness.js')).toEqual(['main.js holds "127.0.0.1:4173", which is outside the delivery']);
		expect(await holding('//# sourceMappingURL=main.js.map')).toEqual(['main.js holds "sourceMappingURL", which is outside the delivery']);
		expect(await holding('assets/office-manifest.json')).toEqual(['main.js holds "assets/", which is outside the delivery']);
		expect(await holding(homedir())).toEqual([`main.js holds "${homedir()}", which is outside the delivery`]);
		expect(await holding('load("pdfium.wasm")')).toContain('main.js contains PDFium ("pdfium")');
		expect(await holding('import("@betteroffice/docx")')).toContain('main.js contains the BetterOffice engine ("@betteroffice")');
		expect(await holding('embedpdf')).toContain('main.js contains EmbedPDF ("embedpdf")');
		expect(await holding('harfbuzz-subset')).toContain('main.js contains HarfBuzz ("harfbuzz")');
		expect(await holding('docxWorker')).toContain('main.js contains the legacy Word worker ("docxWorker")');
		expect(await holding('zlib-streams.wasm')).toContain('main.js contains the ZIP reader WebAssembly module ("zlib-streams.wasm")');
		expect(await holding('zlib-wasm/zlib-streams-loader.js')).toContain('main.js contains the ZIP reader WebAssembly loader ("zlib-wasm")');
		expect(await holding('await import(codecURI)')).toContain('main.js contains a dynamic module import ("import(")');
		// The name of a parser method of the CSS library is no constructor: `this.Function(` is a method call.
		expect(await holding('this.Function(this.readSequence, context.recognizer)')).toEqual([]);
	});
});
