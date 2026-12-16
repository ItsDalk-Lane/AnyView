// Build-time hygiene for the ZIP reader. Two of its facilities have no place in a
// three-file, offline plugin, and both would otherwise leave a trace in main.js:
//
//   1. Its shared defaults name a WebAssembly module and a worker script by relative
//      path. The community build imports the native entry, which overrides both with
//      null and ships neither; blanking the two unused constants keeps every engine
//      path out of the bundle.
//   2. It can load a compression codec as a module from an address the host gives it
//      when registering one. This plugin registers none, so the address is never set
//      and the load never runs; replacing it with undefined leaves no dynamic module
//      load in the bundle at all.
//
// The delivery check then refuses either outright, instead of having to know which
// occurrence is unreachable.
import { readFile } from 'node:fs/promises';
import { dirname } from 'node:path';

export function zipNativeDefaultsPlugin() {
	const patch = async (path, transform) => {
		const original = await readFile(path, 'utf8');
		return { contents: transform(original), loader: 'js', resolveDir: dirname(path) };
	};

	return {
		name: 'zip-native-defaults',
		setup(build) {
			build.onLoad({ filter: /[\\/]@zip\.js[\\/]zip\.js[\\/]lib[\\/]core[\\/]configuration\.js$/ }, (args) =>
				patch(args.path, (source) => source
					.replace(/workerURI:\s*["']\.\/core\/web-worker-wasm\.js["']/, 'workerURI: null')
					.replace(/wasmURI:\s*["']\.\/core\/streams\/zlib-wasm\/zlib-streams\.wasm["']/, 'wasmURI: null')));
			build.onLoad({ filter: /[\\/]@zip\.js[\\/]zip\.js[\\/]lib[\\/]core[\\/]codec-registry\.js$/ }, (args) =>
				patch(args.path, (source) => source.replace(
					/await import\((?:\s*\/\*[\s\S]*?\*\/)*\s*codecURI\)/,
					'undefined /* the community build loads no codec module */',
				)));
		},
	};
}
