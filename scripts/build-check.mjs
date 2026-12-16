// Verifies that a production build can be produced in an isolated directory
// and copied there byte-for-byte, that the copy then stands on its own — as a
// vault's plugins/anyview/ would hold it: exactly main.js, manifest.json and
// styles.css — and that the read-only Office preview still opens a document in
// the patched, bundled form that ships. The repository build output is left intact.
import { spawn } from 'node:child_process';
import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { compareOutput } from './build-compare.mjs';
import { checkDelivery } from './delivery-check.mjs';

function runNpmBuild(target) {
	return new Promise((resolve) => {
		const npmPath = process.env.npm_execpath;
		if (!npmPath) {
			resolve({ error: new Error('npm_execpath is not set; run this via `npm run build:check`') });
			return;
		}
		const child = spawn(process.execPath, [npmPath, 'run', 'build'], {
			env: { ...process.env, ANYVIEW_VAULT_PLUGIN_DIR: target },
			stdio: ['ignore', 'pipe', 'pipe'],
		});
		let stdout = '';
		let stderr = '';
		child.stdout.on('data', (chunk) => { stdout += chunk; });
		child.stderr.on('data', (chunk) => { stderr += chunk; });
		child.on('error', (error) => resolve({ error }));
		child.on('close', (code, signal) => resolve({ code, signal, stdout, stderr }));
	});
}

async function main() {
	const target = await mkdtemp(join(tmpdir(), 'anyview-'));
	let failed = false;
	try {
		const result = await runNpmBuild(target);
		if (result.error) {
			console.error(`build:check spawn failed: ${result.error.message}`);
			failed = true;
		} else if (result.signal) {
			console.error(`build:check terminated by signal ${result.signal}`);
			failed = true;
		} else if (result.code !== 0) {
			console.error(`build:check build exited with ${result.code}`);
			process.stderr.write(result.stderr);
			process.stdout.write(result.stdout);
			failed = true;
		}
		if (!failed) {
			const { problems } = await compareOutput(target);
			for (const problem of problems) console.error(`build:check ${problem}`);
			failed = problems.length > 0;
			if (failed) process.exitCode = 1;
		}
		// The copy is then looked at on its own, without the repository: nothing it needs may be outside it.
		if (!failed) {
			const delivery = await checkDelivery(target);
			for (const warning of delivery.warnings) console.warn(`build:check warning ${warning}`);
			for (const problem of delivery.problems) console.error(`build:check delivery ${problem}`);
			failed = delivery.problems.length > 0;
			if (!failed) {
				const main = delivery.files.find((one) => one.path === 'main.js');
				console.log(`build:check OK, ${delivery.files.length} files delivered, main.js ${main?.bytes ?? 0} bytes, whole-delivery digest ${delivery.whole}, isolated output at ${target}`);
			}
		}
		// Last, the read-only preview in the patched, bundled form it ships in is run against one sample of each format.
		if (!failed) {
			const { bundleSmoke } = await import('./bundle-smoke.mjs');
			const { problems } = await bundleSmoke();
			for (const problem of problems) console.error(`build:check ${problem}`);
			if (problems.length > 0) failed = true;
		}
		if (failed) process.exitCode = 1;
	} finally {
		// Only the directory created by this script is removed.
		await rm(target, { recursive: true, force: true });
	}
}

await main();
