/**
 * Starts a script in a worker of the page's own, as a worker of the web and of nothing else.
 *
 * Obsidian's windows have Node in them, and so have the workers they start: `process` is there for any
 * script in them to see, with Node's version in it. The PDF engines are built for the web and the worker
 * alone, and the module each of them loads refuses a worker that looks like Node — "node environment
 * detected but not enabled at build time". So the script runs with `process` left out of its scope: it
 * sees the web worker it was built for, and nothing the host lets into its workers reaches an engine.
 *
 * The script is wrapped; the worker's global is not touched, for whether `process` can be had off it is
 * the host's to say, while a name in a function's scope hides it either way. The engines' scripts are
 * bundles of their own, with nothing to import or export at the top, and so run inside a function.
 */

export function startWebWorker(source: string, name?: string): Worker {
	if (typeof Worker === 'undefined' || typeof Blob === 'undefined' || typeof URL === 'undefined' || typeof URL.createObjectURL !== 'function') {
		throw new Error('当前设备不支持后台线程');
	}
	const script = `(function (process) {\n${source}\n})(undefined)`;
	const url = URL.createObjectURL(new Blob([script], { type: 'text/javascript' }));
	try {
		// A module worker, as the engines' own workers are started: their PDFium modules read the script's URL while loading.
		return new Worker(url, { type: 'module', name });
	} finally {
		URL.revokeObjectURL(url);
	}
}
