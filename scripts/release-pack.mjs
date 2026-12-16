// Prepares the community-edition release folder: a directory holding exactly
// main.js, manifest.json and styles.css, checked on its own by the delivery check.
// No zip, assets or runtime downloads are produced.
//
// Usage: node scripts/release-pack.mjs   (after `npm run build`; writes dist/)
import { cp, mkdir, readFile, rm } from 'node:fs/promises';
import { join, resolve } from 'node:path';
import { checkDelivery } from './delivery-check.mjs';

const ROOT = resolve(import.meta.dirname, '..');
const OUT = join(ROOT, 'dist');
const FILES = ['main.js', 'manifest.json', 'styles.css'];

async function main() {
	for (const file of FILES) {
		await readFile(join(ROOT, file)).catch(() => {
			throw new Error(`release-pack: ${file} is not built; run \`npm run build\` first`);
		});
	}
	await rm(OUT, { recursive: true, force: true });
	const manifest = JSON.parse(await readFile(join(ROOT, 'manifest.json'), 'utf8'));
	const name = `anyview-${manifest.version}`;
	const folder = join(OUT, name);
	await mkdir(folder, { recursive: true });
	for (const file of FILES) await cp(join(ROOT, file), join(folder, file));
	const { problems, warnings, files, whole } = await checkDelivery(folder);
	for (const warning of warnings) console.warn(`release-pack warning: ${warning}`);
	for (const problem of problems) console.error(`release-pack ${problem}`);
	if (problems.length > 0) {
		process.exitCode = 1;
		return;
	}
	console.log(`release-pack OK: ${files.length} files in ${folder}, main.js ${files.find((one) => one.path === 'main.js')?.bytes ?? 0} bytes, whole-delivery digest ${whole}, written to ${OUT}`);
}

await main();
