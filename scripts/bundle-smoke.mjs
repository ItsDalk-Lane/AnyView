// Smoke test of the read-only Office preview in the form that ships. The unit
// tests run against the ZIP reader's unpatched source; the plugin build applies
// two build-time patches to it (scripts/zip-native-defaults-plugin.mjs), so only
// a bundled copy proves that what is delivered still opens a document. The
// package is bundled here with the same patch, loaded in Node over a minimal DOM,
// and asked to render one sample of each format.
import { build } from 'esbuild';
import { mkdtemp, readFile, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { parseHTML } from 'linkedom';
import { zipNativeDefaultsPlugin } from './zip-native-defaults-plugin.mjs';

// Read-only is said by the tab's header lock and status bar, not a badge over the content:
// the shell marks itself with data-readonly, and the content is the document alone.
const SAMPLES = [
	{ file: '项目.docx', kind: 'docx', expects: ['计划甲', '合并标题', '内测'] },
	{ file: '销量.xlsx', kind: 'xlsx', expects: ['华东', '20'] },
	{ file: '演示.pptx', kind: 'pptx', expects: ['甲'] },
];

/** What must not be in the bundled package either: the delivery check looks for it in main.js, this in the package alone. */
const FORBIDDEN = [
	['import(', 'a dynamic module import'],
	['zlib-wasm', 'the ZIP reader WebAssembly loader'],
	['WebAssembly', 'a WebAssembly module'],
];

export async function bundleSmoke() {
	const problems = [];
	const outdir = await mkdtemp(join(tmpdir(), 'anyview-smoke-'));
	try {
		const outfile = join(outdir, 'bundle.mjs');
		await build({
			stdin: {
				contents: "export { ReadOnlyOfficeHandler } from './src/office/readonly/handler';",
				resolveDir: process.cwd(),
				loader: 'ts',
			},
			bundle: true,
			format: 'esm',
			platform: 'node',
			target: 'es2021',
			outfile,
			external: ['obsidian'],
			logLevel: 'silent',
			plugins: [zipNativeDefaultsPlugin()],
		});
		const source = await readFile(outfile, 'utf8');
		for (const [marker, label] of FORBIDDEN) {
			if (source.includes(marker)) problems.push(`the bundled read-only package holds ${label} ("${marker}")`);
		}
		const { ReadOnlyOfficeHandler } = await import(pathToFileURL(outfile).href);
		for (const sample of SAMPLES) {
			const bytes = new Uint8Array(await readFile(join('tests/fixtures/source', sample.file)));
			const { document } = parseHTML('<!doctype html><html><body><div id="host"></div></body></html>');
			const host = document.getElementById('host');
			const display = await new ReadOnlyOfficeHandler(sample.kind).preview(
				{ id: `smoke:${sample.file}`, path: sample.file, format: sample.kind, bytes, hash: 'smoke' },
				{
					host,
					signal: new AbortController().signal,
					warn: () => undefined,
					resourceHost: { readLocal: async () => null, allowRemote: false, mobile: false },
				},
			);
			const text = host.textContent ?? '';
			for (const expected of sample.expects) {
				if (!text.includes(expected)) problems.push(`${sample.file}: the bundled preview does not show "${expected}"`);
			}
			if (host.querySelector('.anyview-office-readonly')?.getAttribute('data-readonly') !== 'true') {
				problems.push(`${sample.file}: the bundled preview is not marked read-only`);
			}
			display.dispose();
			if ((host.textContent ?? '').includes(sample.expects[0])) problems.push(`${sample.file}: the bundled preview left its content after being disposed`);
		}
	} catch (error) {
		problems.push(`the bundled read-only preview could not be run: ${error instanceof Error ? error.message : String(error)}`);
	} finally {
		// Only the directory created here is removed.
		await rm(outdir, { recursive: true, force: true });
	}
	return { problems };
}

if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) {
	const { problems } = await bundleSmoke();
	for (const problem of problems) console.error(`bundle-smoke ${problem}`);
	if (problems.length > 0) process.exitCode = 1;
	else console.log(`bundle-smoke OK: the patched, bundled read-only preview renders ${SAMPLES.length} samples`);
}
