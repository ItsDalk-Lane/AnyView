// Checks a community-edition delivery of the plugin on its own: exactly the three files
// (main.js, manifest.json, styles.css), no assets directory, manifest rules, and no
// references in main.js to engines, external folders, source maps or build-machine paths.
//
// Usage: node scripts/delivery-check.mjs <plugin directory> [--list]
import { createHash } from 'node:crypto';
import { readdir, readFile, stat } from 'node:fs/promises';
import { homedir } from 'node:os';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';

const FILES = ['main.js', 'manifest.json', 'styles.css'];
export const RELEASE_NOTICES = [];
const IDENTITY = { id: 'anyview', name: 'AnyView', minAppVersion: '1.15.1', isDesktopOnly: false };
const DEVELOPMENT_SERVER = '127.0.0.1:4173';
const MAX_SCRIPT_BYTES = 15 * 1024 * 1024;
const RECOMMENDED_SCRIPT_BYTES = 8 * 1024 * 1024;
/** Strings that must not appear in the community build: heavy engines, external assets and local build paths. */
const FORBIDDEN_MARKERS = [
	['@betteroffice', 'the BetterOffice engine'],
	['@embedpdf', 'the EmbedPDF engine'],
	['embedpdf', 'EmbedPDF'],
	['pdfium', 'PDFium'],
	['harfbuzz', 'HarfBuzz'],
	['NotoSansSC', 'the bundled CJK font'],
	['xlsx_wasm_bg', 'the spreadsheet WebAssembly core'],
	['zlib-streams.wasm', 'the ZIP reader WebAssembly module'],
	['zlib-wasm', 'the ZIP reader WebAssembly loader'],
	['quickjs', 'the HTML script runtime'],
	['QuickJS', 'the HTML script runtime'],
	['linkedom', 'the HTML script runtime DOM'],
	['import(', 'a dynamic module import'],
	['docxWorker', 'the legacy Word worker'],
	['xlsxSessionWorker', 'the legacy spreadsheet worker'],
	['pptxSessionWorker', 'the legacy presentation worker'],
];

const digestOf = (bytes) => createHash('sha256').update(bytes).digest('hex');

function parse(bytes, path, problems) {
	try {
		return JSON.parse(bytes.toString('utf8'));
	} catch (error) {
		problems.push(`${path} is not JSON: ${error.message}`);
		return null;
	}
}

function hasEmoji(text) {
	return /\p{Extended_Pictographic}/u.test(text);
}

async function listAllFiles(directory, prefix = '') {
	const entries = await readdir(join(directory, prefix), { withFileTypes: true });
	const found = [];
	for (const entry of entries) {
		const name = prefix ? `${prefix}/${entry.name}` : entry.name;
		if (entry.isDirectory()) found.push(...await listAllFiles(directory, name));
		else if (entry.isFile()) found.push(name);
	}
	return found.sort();
}

export async function checkDelivery(target, { extra = [] } = {}) {
	const problems = [];
	const warnings = [];
	const files = [];
	let top = [];
	try {
		top = (await readdir(target, { withFileTypes: true })).map((entry) => entry.name).sort();
	} catch (error) {
		return { problems: [`cannot read delivery: ${error.message}`], warnings, files, whole: '', size: 0 };
	}
	for (const name of FILES) if (!top.includes(name)) problems.push(`missing: ${name}`);
	const allowed = new Set([...FILES, ...extra]);
	for (const name of top) if (!allowed.has(name)) problems.push(`delivered but not part of a community plugin: ${name}`);
	const missing = problems.some((one) => one.startsWith('missing'));
	const digests = new Map();
	const allDigests = new Map();
	for (const name of await listAllFiles(target)) {
		const bytes = await readFile(join(target, name));
		const sha256 = digestOf(bytes);
		allDigests.set(name, sha256);
		if (FILES.includes(name)) digests.set(name, sha256);
	}
	if (!missing) {
		for (const name of FILES) {
			const bytes = await readFile(join(target, name));
			files.push({ path: name, bytes: bytes.length, sha256: digests.get(name) ?? digestOf(bytes) });
		}
	}
	const whole = digestOf([...allDigests].map(([name, sha256]) => `${sha256}  ${name}\n`).join(''));

	const manifestBytes = digests.has('manifest.json') ? await readFile(join(target, 'manifest.json')) : null;
	if (manifestBytes) {
		const manifest = parse(manifestBytes, 'manifest.json', problems);
		if (manifest) {
			for (const [key, value] of Object.entries(IDENTITY)) {
				if (manifest[key] !== value) problems.push(`manifest.json has ${key} ${JSON.stringify(manifest[key])}, not ${JSON.stringify(value)}`);
			}
			if ('main' in manifest && manifest.main !== 'main.js') problems.push(`manifest.json names ${JSON.stringify(manifest.main)} as its script`);
			if ('version' in manifest && !/^\d+\.\d+\.\d+(?:[-+][0-9A-Za-z.-]+)?$/.test(String(manifest.version))) {
				problems.push(`manifest.json version ${JSON.stringify(manifest.version)} is not a semantic version`);
			}
			if (typeof manifest.description !== 'string' || manifest.description.trim() === '') {
				problems.push('manifest.json description is missing');
			} else {
				if (manifest.description.length > 250) problems.push('manifest.json description is over 250 characters');
				if (!/[.。]$/.test(manifest.description)) problems.push('manifest.json description does not end with a period');
				if (hasEmoji(manifest.description)) problems.push('manifest.json description contains emoji');
			}
			if (typeof manifest.author !== 'string' || manifest.author.trim() === '') problems.push('manifest.json author is missing');
		}
	}

	const scriptBytes = digests.has('main.js') ? await readFile(join(target, 'main.js')) : null;
	const script = scriptBytes ? scriptBytes.toString('utf8') : '';
	if (scriptBytes) {
		for (const needle of ['node_modules/', 'sourceMappingURL', DEVELOPMENT_SERVER, homedir(), process.cwd(), 'assets/']) {
			if (needle.length > 1 && script.includes(needle)) problems.push(`main.js holds "${needle}", which is outside the delivery`);
		}
		for (const [marker, label] of FORBIDDEN_MARKERS) {
			if (script.includes(marker)) problems.push(`main.js contains ${label} ("${marker}")`);
		}
		if (scriptBytes.length > MAX_SCRIPT_BYTES) {
			problems.push(`main.js is ${scriptBytes.length} bytes, over the hard limit of ${MAX_SCRIPT_BYTES}`);
		} else if (scriptBytes.length > RECOMMENDED_SCRIPT_BYTES) {
			warnings.push(`main.js is ${scriptBytes.length} bytes, above the recommended ${RECOMMENDED_SCRIPT_BYTES}`);
		}
	}

	const size = files.reduce((sum, one) => sum + one.bytes, 0);
	return { problems, warnings, files, whole, size };
}

async function main() {
	const [target, ...flags] = process.argv.slice(2);
	if (!target) {
		console.error('usage: node scripts/delivery-check.mjs <plugin directory> [--list]');
		process.exitCode = 2;
		return;
	}
	const found = await stat(target).catch(() => null);
	if (!found?.isDirectory()) {
		console.error(`delivery-check: ${target} is not a directory`);
		process.exitCode = 2;
		return;
	}
	const { problems, warnings, files, whole, size } = await checkDelivery(target);
	for (const warning of warnings) console.warn(`delivery-check warning: ${warning}`);
	for (const problem of problems) console.error(`delivery-check ${problem}`);
	if (problems.length > 0) {
		process.exitCode = 1;
		return;
	}
	if (flags.includes('--list')) for (const one of files) console.log(`${String(one.bytes).padStart(10)}  ${one.sha256}  ${one.path}`);
	console.log(`delivery OK, ${files.length} files, ${size} bytes, whole-delivery digest ${whole}`);
}

if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) await main();
