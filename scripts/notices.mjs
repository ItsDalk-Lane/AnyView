// Writes THIRD-PARTY-NOTICES.md and licenses/<package>/ for the packages bundled in
// the community-edition main.js: each package's version and licence are read from the
// lock file and from the package itself.
//
// Usage: node scripts/notices.mjs [directory to write into]   (default: dist)
import { cp, mkdir, readdir, readFile, writeFile } from 'node:fs/promises';
import { join, resolve } from 'node:path';

const OUT = resolve(process.argv[2] ?? 'dist');
const HERE = import.meta.dirname;
const root = join(HERE, '..');
const lock = JSON.parse(await readFile(join(root, 'package-lock.json'), 'utf8'));
const manifest = JSON.parse(await readFile(join(root, 'manifest.json'), 'utf8'));
const entry = (name) => lock.packages[`node_modules/${name}`];

// Every package the plugin is built from: the direct dependencies of the root, and of each of those its own, as the lock file holds them.
// A dependency is looked for where its package would resolve it — in the package's own node_modules, then in those above it — so that a
// package installed twice in two versions is named twice, by its path.
const built = new Map();
/** The path the lock file holds a package's dependency under: nearest first; null when the lock file has none. */
function resolves(from, dependency) {
	let base = from;
	for (;;) {
		if (lock.packages[`${base}/node_modules/${dependency}`]) return `${base}/node_modules/${dependency}`;
		const cut = base.lastIndexOf('/node_modules/');
		if (cut < 0) break;
		base = base.slice(0, cut);
	}
	return lock.packages[`node_modules/${dependency}`] ? `node_modules/${dependency}` : null;
}
const walk = (path) => {
	if (built.has(path)) return;
	const pkg = lock.packages[path];
	if (!pkg) return;
	built.set(path, pkg);
	for (const dep of [...Object.keys(pkg.dependencies ?? {}), ...Object.keys(pkg.optionalDependencies ?? {}), ...Object.keys(pkg.peerDependencies ?? {})]) {
		const found = resolves(path, dep);
		if (found) walk(found);
	}
};
for (const name of Object.keys(lock.packages[''].dependencies ?? {})) walk(`node_modules/${name}`);

const NAME = /(^|[/\\])(licen[cs]e|notice|copying|copyright|unlicense)([.-].*)?$/i;
/** The licence files a package ships: LICENSE, LICENCE, NOTICE and the like at its root, and a LICENSES directory. */
async function licenceFiles(directory) {
	const found = [];
	let entries;
	try {
		entries = await readdir(directory, { withFileTypes: true });
	} catch {
		return found;
	}
	for (const one of entries) {
		if (one.isFile() && NAME.test(one.name)) found.push(one.name);
		else if (one.isDirectory() && /^licen[cs]es$/i.test(one.name)) {
			for (const inner of await licenceFiles(join(directory, one.name))) found.push(join(one.name, inner));
		}
	}
	return found.sort();
}

const rows = [];
const withoutText = [];
await mkdir(join(OUT, 'licenses'), { recursive: true });
for (const [path, pkg] of [...built].sort(([a], [b]) => a.localeCompare(b))) {
	const name = path.slice(path.lastIndexOf('node_modules/') + 'node_modules/'.length);
	const directory = join(root, path);
	const licence = typeof pkg.license === 'string' ? pkg.license : Array.isArray(pkg.license) ? pkg.license.join(' OR ') : '(none stated)';
	const source = (pkg.resolved ?? '').replace(/^https?:\/\/registry\.npmjs\.org\//, 'npm:') || (pkg.repository?.url ?? '');
	rows.push(`| ${name} | ${pkg.version ?? ''} | ${licence} | ${source} |`);
	const files = await licenceFiles(directory);
	if (files.length === 0) withoutText.push(name);
	for (const file of files) {
		await mkdir(join(OUT, 'licenses', name, file, '..'), { recursive: true });
		await cp(join(directory, file), join(OUT, 'licenses', name, file));
	}
}

const text = `# Third-party notices

AnyView ${manifest.version} bundles the packages below into its single community-edition \`main.js\`. The table names each package with
the version the lock file holds and the licence its metadata states. The licence files the packages ship are copied as they are into
\`licenses/<package>/\`, beside this file; a package with no file there ships none, and is named by its licence in the table only.

No WebAssembly module, Office or PDF engine, office-suite font or remote font is delivered or used: the read-only Office previews
and the static HTML preview run on plain JavaScript, and nothing is fetched or started from outside \`main.js\`.

## Packages

| Package | Version | Licence | Where from |
| --- | --- | --- | --- |
${rows.join('\n')}

## Packages that ship no licence file

${withoutText.length > 0 ? withoutText.map((one) => `- ${one}`).join('\n') : '(none)'}

Those named here are covered by the licence the table states for them.

## The plugin's own licence

The plugin's own code is released under the MIT License; see \`LICENSE\` at the repository root.
`;
await writeFile(join(OUT, 'THIRD-PARTY-NOTICES.md'), text);
console.log(`notices: ${rows.length} packages, ${rows.length - withoutText.length} with licence files copied, written to ${OUT}`);
