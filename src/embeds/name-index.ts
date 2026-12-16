/**
 * Which vault files carry a name. Between files of one name a link has to
 * say the folder, so a lookup never has to guess: it only lists.
 */
export type NameIndex = Map<string, string[]>;

/** Indexes files by their lower-cased name, with and without the extension. */
export function indexNames(files: readonly { path: string; name: string }[]): NameIndex {
	const index: NameIndex = new Map();
	for (const entry of files) {
		const name = entry.name.toLowerCase();
		const stem = name.replace(/\.[^.]+$/, '');
		for (const key of stem !== '' && stem !== name ? [name, stem] : [name]) {
			const paths = index.get(key) ?? [];
			if (!paths.includes(entry.path)) paths.push(entry.path);
			index.set(key, paths);
		}
	}
	return index;
}

/** The files carrying this name as written, or its name without the extension. */
export function filesNamed(index: NameIndex, name: string): string[] {
	const wanted = name.trim().toLowerCase();
	const stem = wanted.replace(/\.[^.]+$/, '');
	return [...new Set([...(index.get(wanted) ?? []), ...(stem !== '' && stem !== wanted ? index.get(stem) ?? [] : [])])];
}
