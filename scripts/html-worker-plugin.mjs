// Shared esbuild plugin: bundles the isolated QuickJS HTML worker and exposes
// its source through a virtual module. Used by the plugin build and by the
// standalone browser test server.
import esbuild from 'esbuild';
import process from 'node:process';

export function htmlWorkerPlugin({ prod = false } = {}) {
	return {
		name: 'html-worker',
		setup(build) {
			let workerText = '';
			build.onStart(async () => {
				const linkedom = await esbuild.build({
					stdin: {
						contents: 'import {parseHTML} from "linkedom/worker"; globalThis.parsePage = parseHTML',
						resolveDir: process.cwd(),
					},
					bundle: true,
					write: false,
					platform: 'browser',
					format: 'iife',
					target: 'es2021',
					minify: prod,
					logLevel: 'silent',
				});
				const worker = await esbuild.build({
					entryPoints: ['src/workers/html-runtime.ts'],
					bundle: true,
					write: false,
					platform: 'browser',
					format: 'iife',
					target: 'es2021',
					minify: prod,
					sourcemap: false,
					logLevel: 'silent',
					external: ['fs', 'path', 'url', 'crypto'],
					define: {
						__ANYVIEW_LINKEDOM_BUNDLE__: JSON.stringify(linkedom.outputFiles[0].text),
					},
				});
				workerText = worker.outputFiles[0].text;
			});
			build.onResolve({ filter: /^virtual:html-worker/ }, (args) => ({
				path: args.path,
				namespace: 'html-worker',
			}));
			build.onLoad({ filter: /^virtual:html-worker/, namespace: 'html-worker' }, () => ({
				contents: `export default ${JSON.stringify(workerText)};`,
				loader: 'js',
			}));
		},
	};
}
