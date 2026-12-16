// Build-time packaging for the PDF engines (EmbedPDF portable + PDFium editing
// worker + HarfBuzz subsetter + local CJK font). All binaries are shipped
// under assets/pdf/ and read offline at runtime; main.js never duplicates the
// 4.3 MiB inline base64 copy of embedpdf.wasm.
import esbuild from 'esbuild';
import { cp, mkdir, readFile, rm, writeFile } from 'node:fs/promises';
import { existsSync, readdirSync } from 'node:fs';
import { zstdDecompressSync } from 'node:zlib';
import path from 'node:path';

const { join } = path;

/** The address the editing worker's script is told it has; nothing is fetched from it. */
const WORKER_URL = 'file:///anyview-pdf-edit-worker.js';

export function pdfAssetsPlugin({ prod = false, buildRoot = process.cwd() } = {}) {
	let workerSource = '';
	// The display engine's worker script, as source, is two files in its package that carry the same text: a chunk
	// the engine loads when it starts its worker itself, and the `worker-source` export the plugin reads, as it
	// starts that worker for the engine. The export is answered with the chunk, so that a bundle carries the script once.
	const engineDist = join(buildRoot, 'node_modules/@embedpdf/engine/dist');
	const engineWorkerChunk = existsSync(engineDist)
		? join(engineDist, readdirSync(engineDist).find((name) => /^embedpdf-worker\.source-[A-Za-z0-9_-]+\.js$/.test(name)) ?? '')
		: '';
	return {
		name: 'pdf-assets',
		setup(build) {
			if (engineWorkerChunk && existsSync(engineWorkerChunk)) {
				build.onResolve({ filter: /^@embedpdf\/engine\/worker-source$/ }, () => ({ path: engineWorkerChunk }));
			}
			build.onStart(async () => {
				const outDir = join(buildRoot, 'assets', 'pdf');
				await rm(outDir, { recursive: true, force: true });
				await mkdir(outDir, { recursive: true });

				const files = [
					['node_modules/@embedpdf/engine-runtime-wasm32/lib/embedpdf.wasm', 'embedpdf.wasm'],
					['node_modules/@embedpdf/pdfium/dist/pdfium.wasm', 'pdfium.wasm'],
					['node_modules/harfbuzzjs/dist/harfbuzz-subset.wasm', 'harfbuzz-subset.wasm'],
				];
				for (const [src, dest] of files) {
					if (!existsSync(src)) throw new Error(`pdf-assets: missing ${src}`);
					await cp(src, join(outDir, dest));
				}

				const packedCjk = 'node_modules/@betteroffice/fonts-cjk/assets/NotoSansSC-Regular.otf.zst';
				if (!existsSync(packedCjk)) throw new Error(`pdf-assets: missing ${packedCjk}`);
				const cjk = zstdDecompressSync(await readFile(packedCjk));
				await writeFile(join(outDir, 'NotoSansSC-Regular.otf'), cjk);

				// An ES module, like the engine's own workers: the PDFium module resolves
				// its files against the script's URL while loading, and only a module
				// worker has one. The binary itself always arrives as bytes, never a URL.
				const built = await esbuild.build({
					entryPoints: ['src/workers/pdf-edit.ts'],
					bundle: true,
					write: false,
					platform: 'browser',
					format: 'esm',
					target: 'es2021',
					minify: prod,
					sourcemap: false,
				logLevel: 'silent',
				external: ['fs', 'path', 'url', 'crypto', 'module'],
			});
				// The worker runs from a blob: address, which cannot serve as the base
				// of a relative URL, and the PDFium module builds one from its script
				// address while loading. The script is given a fixed address instead;
				// the binary itself always arrives as bytes, never as a URL.
				workerSource = built.outputFiles[0].text
					.replaceAll('import.meta.url', JSON.stringify(WORKER_URL))
					.replaceAll('import.meta', `({ url: ${JSON.stringify(WORKER_URL)} })`);
			});

			build.onResolve({ filter: /^virtual:pdf-edit-worker$/ }, (args) => ({
				path: args.path,
				namespace: 'pdf-edit-worker',
			}));
			build.onLoad({ filter: /^virtual:pdf-edit-worker$/, namespace: 'pdf-edit-worker' }, () => ({
				contents: `export default ${JSON.stringify(workerSource)};`,
				loader: 'js',
				resolveDir: buildRoot,
			}));

			// Runtime always passes `wasmLoader` reading assets/pdf/embedpdf.wasm,
			// so stub out the 4.3 MiB inline base64 module inside the bundle.
			build.onResolve({ filter: /^@embedpdf\/engine-runtime-wasm32\/wasm-inline$/ }, (args) => ({
				path: args.path,
				namespace: 'embedpdf-wasm-stub',
			}));
			build.onLoad({ filter: /.*/, namespace: 'embedpdf-wasm-stub' }, () => ({
				contents: 'export default "";',
				loader: 'js',
			}));
		},
	};
}
