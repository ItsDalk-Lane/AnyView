import { generate, parse, walk, type Atrule, type CssNode, type Declaration, type Url } from 'css-tree';
import { AppError } from '../../core/contracts';
import { ResourceLoader, type ResourceKind } from './resource';

export type StyleSource = {
	kind: 'inline' | 'link';
	css?: string;
	spec?: string;
	basePath: string;
	origin: string;
};

const MAX_IMPORT_DEPTH = 8;

function badProperty(property: string): boolean {
	const name = property.toLowerCase();
	return name === 'behavior' || name === '-moz-binding' || name.indexOf('expression') >= 0;
}

function badValue(value: string): boolean {
	return /expression\s*\(|javascript:|vbscript:/i.test(value);
}

function extractImportSpec(prelude: CssNode): string | null {
	const text = generate(prelude).trim();
	const urlMatch = text.match(/^url\(\s*(?:'|")?([^'")]+)(?:'|")?\s*\)/i);
	if (urlMatch?.[1]) return urlMatch[1].trim();
	const stringMatch = text.match(/^(['"])(.+?)\1/);
	return stringMatch?.[2]?.trim() ?? null;
}

function cssUrlKind(property: string | null): ResourceKind {
	if (!property) return 'image';
	const name = property.toLowerCase();
	if (name === 'src' || name.includes('font')) return 'font';
	return 'image';
}

/**
 * Processes a stylesheet: expands static imports, drops unsafe declarations,
 * and converts every URL into a prepared resource key. No raw URL ever reaches
 * the display page.
 */
export async function sanitizeStylesheet(
	css: string,
	basePath: string,
	loader: ResourceLoader,
	origin: string,
	depth = 0,
	seen = new Set<string>(),
): Promise<string> {
	if (depth > MAX_IMPORT_DEPTH) throw new AppError('resource-limit', '样式表导入层级过深');
	let ast: CssNode;
	try {
		ast = parse(css, { positions: false });
	} catch {
		throw new AppError('format-mismatch', 'CSS 无法解析');
	}
	const imports: Array<{ spec: string }> = [];
	walk(ast, {
		visit: 'Atrule',
		enter(node: Atrule, item, list) {
			if (node.name.toLowerCase() !== 'import') return;
			const spec = extractImportSpec(node.prelude as CssNode);
			if (!spec) {
				list.remove(item);
				return;
			}
			imports.push({ spec });
			list.remove(item);
		},
	});
	const importedText: string[] = [];
	for (const item of imports) {
		const identity = `${basePath}@@${item.spec}`;
		if (seen.has(identity)) continue;
		seen.add(identity);
		const loaded = await loader.loadText(item.spec, basePath, 'style');
		importedText.push(
			await sanitizeStylesheet(loaded.text, loaded.basePath, loader, origin, depth + 1, seen),
		);
	}
	walk(ast, {
		visit: 'Declaration',
		enter(node: Declaration, item, list) {
			if (badProperty(node.property) || badValue(generate(node.value))) {
				list.remove(item);
			}
		},
	});
	walk(ast, {
		visit: 'Url',
		enter(node: Url) {
			const spec = node.value.trim();
			if (!spec || spec.startsWith('#') || spec.startsWith('res:')) return;
			const kind = cssUrlKind(this.declaration?.property ?? null);
			const key = loader.register(kind, spec, basePath, origin);
			node.value = `res:${key}`;
		},
	});
	const output = generate(ast);
	return importedText.join('\n') + (importedText.length > 0 ? '\n' : '') + output;
}

/** Processes a style="…" attribute synchronously. */
export function sanitizeInlineStyle(
	css: string,
	basePath: string,
	loader: ResourceLoader,
	origin: string,
): string {
	let ast: CssNode;
	try {
		ast = parse(css, { context: 'declarationList', positions: false });
	} catch {
		return '';
	}
	walk(ast, {
		visit: 'Declaration',
		enter(node: Declaration, item, list) {
			if (badProperty(node.property) || badValue(generate(node.value))) list.remove(item);
		},
	});
	walk(ast, {
		visit: 'Url',
		enter(node: Url) {
			const spec = node.value.trim();
			if (!spec || spec.startsWith('#') || spec.startsWith('res:')) return;
			const key = loader.register(cssUrlKind(this.declaration?.property ?? null), spec, basePath, origin);
			node.value = `res:${key}`;
		},
	});
	return generate(ast);
}

/** Replaces resource keys with temporary blob URLs and drops failed uses. */
export function finalizeCss(css: string, loader: ResourceLoader): string {
	let ast: CssNode;
	try {
		ast = parse(css, { positions: false });
	} catch {
		return '';
	}
	walk(ast, {
		visit: 'Declaration',
		enter(node: Declaration, item, list) {
			let removedAny = false;
			let keptUrl = false;
			walk(node.value, {
				visit: 'Url',
				enter(url: Url, urlItem, urlList) {
					const value = url.value;
					if (!value.startsWith('res:')) {
						keptUrl = true;
						return;
					}
					const key = value.slice(4);
					const resolved = loader.url(key);
					if (resolved) {
						url.value = resolved;
						keptUrl = true;
					} else {
						urlList.remove(urlItem);
						removedAny = true;
					}
				},
			});
			if (removedAny && !keptUrl) list.remove(item);
		},
	});
	return generate(ast);
}


/** Runtime style values may only reuse already-prepared resource keys. */
export function sanitizeRuntimeStyle(css: string, isKnownKey: (key: string) => boolean): string {
	let ast: CssNode;
	try {
		ast = parse(css, { context: 'declarationList', positions: false });
	} catch {
		return '';
	}
	walk(ast, {
		visit: 'Declaration',
		enter(node: Declaration, item, list) {
			if (badProperty(node.property) || badValue(generate(node.value))) {
				list.remove(item);
				return;
			}
			let unsafe = false;
			walk(node.value, {
				visit: 'Url',
				enter(url: Url) {
					if (!url.value.startsWith('res:') || !isKnownKey(url.value.slice(4))) unsafe = true;
				},
			});
			if (unsafe) list.remove(item);
		},
	});
	return generate(ast);
}
