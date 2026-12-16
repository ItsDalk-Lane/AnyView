// Serves an isolated browser test page. The harness is bundled with the
// repository's esbuild into a temporary directory on every start.
import { build } from 'esbuild';
import { htmlWorkerPlugin } from './html-worker-plugin.mjs';
import { officeAssetsPlugin } from './office-assets-plugin.mjs';
import { pdfAssetsPlugin } from './pdf-assets-plugin.mjs';
import { createServer } from 'node:http';
import { mkdtemp, readFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

const outdir = await mkdtemp(join(tmpdir(), 'anyview-browser-'));
await build({
	entryPoints: ['tests/browser/harness.ts'],
	bundle: true,
	format: 'iife',
	platform: 'browser',
	target: 'es2021',
	outfile: join(outdir, 'harness.js'),
	logLevel: 'silent',
	banner: {
		js: `globalThis.__anyview_asset_url = globalThis.__anyview_asset_url || function (key) { const lookup = globalThis.__anyview_lookup_asset; return lookup ? lookup(key) : ''; };\n`,
	},
	external: ['fs', 'path', 'url', 'crypto'],
	loader: { '.css': 'text' },
	jsx: 'automatic',
	plugins: [htmlWorkerPlugin({ prod: false }), officeAssetsPlugin({ prod: false, mainFile: join(outdir, 'harness.js') }), pdfAssetsPlugin({ prod: false, buildRoot: process.cwd() })],
});

// The page says it is made for the screen's width, as a host's window on a phone does; without it a browser waits after every tap, to see whether another follows.
const page = `<!doctype html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<link rel="stylesheet" href="/styles.css">
<link rel="stylesheet" href="/harness.css">
<title>AnyView browser harness</title></head>
<body><script src="/harness.js"></script></body></html>`;

// The plugin's own stylesheet, then the test page's layout.
const stylesheets = {
	'/styles.css': 'styles.css',
	'/harness.css': 'tests/browser/harness.css',
};

const server = createServer((request, response) => {
	const stylesheet = stylesheets[request.url];
	if (stylesheet) {
		readFile(join(process.cwd(), stylesheet)).then((data) => {
			response.writeHead(200, { 'content-type': 'text/css; charset=utf-8' });
			response.end(data);
		}).catch(() => {
			response.writeHead(404);
			response.end('stylesheet missing');
		});
		return;
	}
	if (request.url?.startsWith('/assets/')) {
		const file = join(process.cwd(), 'assets', request.url.slice('/assets/'.length));
		readFile(file).then((data) => {
			response.writeHead(200, { 'content-type': file.endsWith('.wasm') ? 'application/wasm' : 'application/octet-stream' });
			response.end(data);
		}).catch(() => {
			response.writeHead(404);
			response.end('asset missing');
		});
		return;
	}
	if (request.url === '/harness.js') {
		readFile(join(outdir, 'harness.js')).then((data) => {
			response.writeHead(200, { 'content-type': 'text/javascript' });
			response.end(data);
		}).catch(() => {
			response.writeHead(500);
			response.end('bundle missing');
		});
		return;
	}
	response.writeHead(200, { 'content-type': 'text/html; charset=utf-8' });
	response.end(page);
});

server.listen(4173, '127.0.0.1');
const shutdown = () => {
	server.close(() => process.exit(0));
};
process.on('SIGTERM', shutdown);
process.on('SIGINT', shutdown);
