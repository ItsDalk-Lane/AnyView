// Compares a deployed community-edition copy of the build with the repository's
// build output: the three delivered files and nothing else.
import { readdir, readFile } from 'node:fs/promises';
import { join } from 'node:path';

const files = ['main.js', 'manifest.json', 'styles.css'];

function sameBytes(a, b) {
	if (a.length !== b.length) return false;
	for (let i = 0; i < a.length; i++) {
		if (a[i] !== b[i]) return false;
	}
	return true;
}

/**
 * Describes every difference between the repository output and the copy in
 * `target`: each of the three delivered files, with none missing and no extra files.
 */
export async function compareOutput(target) {
	const problems = [];
	for (const file of files) {
		try {
			const [built, deployed] = await Promise.all([readFile(file), readFile(join(target, file))]);
			if (!sameBytes(built, deployed)) problems.push(`mismatch: ${file}`);
		} catch (error) {
			problems.push(`cannot compare ${file}: ${error.message}`);
		}
	}
	let deployed;
	try {
		deployed = (await readdir(target)).sort();
	} catch (error) {
		return { problems: [...problems, `cannot list target: ${error.message}`], files: 0 };
	}
	for (const name of deployed) {
		if (!files.includes(name)) problems.push(`copied but not built: ${name}`);
	}
	return { problems, files: files.length };
}
