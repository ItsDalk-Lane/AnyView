// Build-time packaging for the BetterOffice engines. Worker scripts and every
// static `new URL(relative, import.meta.url)` asset are rewritten to a runtime
// asset key, copied into assets/, and exposed through a virtual module. No
// network fetch and no Node.js path lookup happen at runtime.
import esbuild from 'esbuild';
import { createHash } from 'node:crypto';
import { cp, mkdir, readFile, readdir, rm, writeFile } from 'node:fs/promises';
import { existsSync, statSync } from 'node:fs';
import path from 'node:path';

const { join, resolve, dirname, basename, extname } = path;

const KINDS = [
	{ kind: 'docx', worker: 'node_modules/@betteroffice/docx/dist/docxWorker.mjs', dirs: ['node_modules/@betteroffice/docx/dist'] },
	// A workbook has a second thread of its own: the one that recalculates every formula apart from the editor. It is given the engine's core by the
	// page and fetches nothing: without `assets: true` above a thread's own entry, what the entry names — through the engine's main entry, every
	// font the engine can paint with — would be shipped for it.
	{
		kind: 'xlsx',
		worker: 'node_modules/@betteroffice/xlsx/dist/xlsxSessionWorker.mjs',
		dirs: ['node_modules/@betteroffice/xlsx/dist'],
		extra: [{ name: 'recalc', worker: 'src/office/xlsx/recalc-worker.ts' }],
	},
	{ kind: 'pptx', worker: 'node_modules/@betteroffice/pptx/dist/pptxSessionWorker.mjs', dirs: ['node_modules/@betteroffice/pptx/dist'] },
];

const SHARED_DIRS = [
	'node_modules/@betteroffice/fonts/dist',
	'node_modules/@betteroffice/fonts/assets',
	'node_modules/@betteroffice/fonts-latin/dist',
	'node_modules/@betteroffice/fonts-latin/assets',
	'node_modules/@betteroffice/fonts-cjk/dist',
	'node_modules/@betteroffice/fonts-cjk/assets',
];

function mimeFor(file) {
	if (file.endsWith('.wasm')) return 'application/wasm';
	if (file.endsWith('.zst')) return 'application/octet-stream';
	if (file.endsWith('.woff2')) return 'font/woff2';
	if (file.endsWith('.woff')) return 'font/woff';
	if (file.endsWith('.ttf')) return 'font/ttf';
	if (file.endsWith('.css')) return 'text/css';
	if (file.endsWith('.mjs') || file.endsWith('.js')) return 'text/javascript';
	return 'application/octet-stream';
}

function safeRelative(relative) {
	return relative.replace(/\\/g, '/').replace(/^\.\//, '')
		.split('/').filter((part) => part && part !== '.' && part !== '..').join('/');
}

function isFile(file) {
	try {
		return statSync(file).isFile();
	} catch {
		return false;
	}
}

function findAsset(relative, dirs) {
	const clean = relative.replace(/\\/g, '/');
	for (const dir of dirs) {
		const candidate = resolve(dir, clean);
		if (isFile(candidate)) return candidate;
	}
	for (const dir of SHARED_DIRS) {
		const candidate = resolve(dir, clean);
		if (isFile(candidate)) return candidate;
	}
	// `../assets/foo` from a package dist directory resolves in the sibling
	// assets directory.
	for (const dir of dirs) {
		const parent = resolve(dir, '..');
		const candidate = resolve(parent, clean.replace(/^\.\.\//, ''));
		if (isFile(candidate)) return candidate;
	}
	return null;
}

function keyFor(namespace, relative, worker = false) {
	const clean = safeRelative(relative);
	const hash = createHash('sha1').update(`${namespace}:${clean}`).digest('hex').slice(0, 10);
	return `${namespace}:${worker ? 'worker:' : 'asset:'}${clean}#${hash}`;
}

function rewrite(text, resolveKey) {
	return text.replace(/new URL\("([^"]+)"\s*,\s*[^)]*\)/g, (whole, relative) => {
		if (!/^(\.\/|\.\.\/|decoder\/)/.test(relative)) return whole;
		const key = resolveKey(relative);
		return key ? `new URL(__anyview_asset_url("${key}"))` : whole;
	});
}

export function officeAssetsPlugin({ prod = false, buildRoot = process.cwd(), mainFile = 'main.js' } = {}) {
	let workerTexts = {};
	let workerKeys = {};
	let manifest = {};
	let docxCss = '';
	return {
		name: 'office-assets',
		setup(build) {
			const registered = new Map();
			const register = (namespace, relative, source, outName) => {
				const key = keyFor(namespace, relative);
				if (registered.has(key)) return key;
				const destination = join(namespace, outName);
				registered.set(key, { source, destination });
				manifest[key] = { path: destination, mime: mimeFor(source) };
				return key;
			};

			build.onStart(async () => {
				// Plugins run their start hooks concurrently and each owns a subtree of
				// assets/: this one clears everything except pdf/, which the PDF
				// plugin rebuilds at the same time.
				const assetsDir = join(buildRoot, 'assets');
				await mkdir(assetsDir, { recursive: true });
				for (const entry of await readdir(assetsDir)) {
					if (entry !== 'pdf') await rm(join(assetsDir, entry), { recursive: true, force: true });
				}
				workerTexts = {};
				workerKeys = {};
				registered.clear();
				manifest = {};

				// Pre-register shared fonts so the main bundle's URL literals always
				// correspond to manifest entries.
				for (const dir of SHARED_DIRS) {
					if (!existsSync(dir)) continue;
					const files = await readdir(dir, { withFileTypes: true });
					for (const entry of files) {
						if (!entry.isFile()) continue;
						collectShared(dir, entry.name);
					}
				}
				if (existsSync('node_modules/@betteroffice/fonts/assets')) {
					for (const name of await readdir('node_modules/@betteroffice/fonts/assets')) {
						collectShared('node_modules/@betteroffice/fonts/dist', `../assets/${name}`);
					}
				}
				if (existsSync('node_modules/@betteroffice/fonts-latin/assets')) {
					for (const name of await readdir('node_modules/@betteroffice/fonts-latin/assets')) {
						collectShared('node_modules/@betteroffice/fonts-latin/dist', `../assets/${name}`);
					}
				}
				if (existsSync('node_modules/@betteroffice/fonts-cjk/assets')) {
					for (const name of await readdir('node_modules/@betteroffice/fonts-cjk/assets')) {
						collectShared('node_modules/@betteroffice/fonts-cjk/dist', `../assets/${name}`);
					}
				}
				const decoder = findAsset('decoder/fontpack.wasm', SHARED_DIRS);
				if (decoder) register('shared', 'decoder/fontpack.wasm', decoder, 'fontpack.wasm');

				function collectShared(dir, relative) {
					if (relative.endsWith('.d.ts') || relative.endsWith('.map')) return;
					const source = findAsset(relative, [dir]);
					if (!source) return;
					register('shared', relative, source, basename(safeRelative(relative)));
				}

				for (const format of KINDS) {
					const dirs = format.dirs;
					// A thread of the format, bundled on its own with every asset it names rewritten to a key of the format's.
					const buildWorker = async (entry, ship = true) => {
						const worker = await esbuild.build({
							entryPoints: [entry],
							bundle: true,
							write: false,
							platform: 'browser',
							format: 'iife',
							target: 'es2021',
							minify: prod,
							sourcemap: false,
							logLevel: 'silent',
							external: ['fs', 'path', 'url', 'crypto'],
						});
						let code = worker.outputFiles[0].text;
						code = code.replace(/new URL\("\.\/",\s*[^)]*\)/g, 'new URL("about:blank")');
						return rewrite(code, (relative) => {
							// Nothing is shipped for a thread the page gives what it needs: what it names is left as it wrote it, and never asked for.
							if (!ship) return null;
							const file = findAsset(relative, dirs);
							if (!file) {
								console.warn(`office-assets: worker ${format.kind} cannot resolve ${relative}`);
								return null;
							}
							return register(format.kind, relative, file, `${keyFor(format.kind, relative).split('#')[1]}${extname(file)}`);
						});
					};
					workerTexts[format.kind] = await buildWorker(format.worker);
					workerKeys[format.kind] = keyFor(format.kind, basename(format.worker), true);
					for (const one of format.extra ?? []) {
						const name = `${format.kind}-${one.name}`;
						workerTexts[name] = await buildWorker(resolve(process.cwd(), one.worker), one.assets === true);
						workerKeys[name] = keyFor(format.kind, `${one.name}-${basename(one.worker)}`, true);
					}
				}
				for (const asset of registered.values()) {
					const destination = join(buildRoot, 'assets', asset.destination);
					await mkdir(dirname(destination), { recursive: true });
					await cp(asset.source, destination);
				}
				docxCss = await readFile('node_modules/@betteroffice/docx-react/dist/styles.css', 'utf8');
			});

			build.onEnd(async (result) => {
				if (result.errors.length > 0) return;
				const mainPath = resolve(buildRoot, mainFile);
				if (!existsSync(mainPath)) return;
				const source = await readFile(mainPath, 'utf8');
				const rewritten = rewrite(source, (relative) => {
					const kind = relative.includes('docxWorker') ? 'docx'
						: relative.includes('xlsxSessionWorker') ? 'xlsx'
							: relative.includes('pptxSessionWorker') ? 'pptx'
								: 'shared';
					if (kind !== 'shared') return workerKeys[kind] ?? null;
					const file = findAsset(relative, [...SHARED_DIRS, ...KINDS.flatMap((item) => item.dirs)]);
					if (!file) return null;
					const owned = /xlsx/.test(relative) ? 'xlsx' : /pptx/.test(relative) ? 'pptx' : /docx/.test(relative) ? 'docx' : 'shared';
					const candidate = keyFor(owned, relative);
					return manifest[candidate] ? candidate : keyFor('shared', relative);
				});
				await writeFile(mainPath, rewritten);
				await writeFile(
					join(buildRoot, 'assets', 'office-manifest.json'),
					JSON.stringify({ workers: workerKeys, assets: manifest }, null, 2),
				);
			});

			build.onResolve({ filter: /^virtual:office-assets/ }, (args) => ({
				path: args.path,
				namespace: 'office-assets',
			}));
			build.onLoad({ filter: /^virtual:office-assets/, namespace: 'office-assets' }, () => ({
				contents: `export default ${JSON.stringify({
					workers: workerTexts,
					workerKeys,
					assets: manifest,
					css: docxCss,
				})};`,
				loader: 'js',
				resolveDir: buildRoot,
			}));
		},
	};
}
