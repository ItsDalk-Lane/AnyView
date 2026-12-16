/**
 * Fidelity comparison of two PDF files, each read back through the high-level
 * engine. It runs before a page-content rewrite is applied and again before a
 * candidate is written to the vault: whatever an edit did not set out to
 * change must come back unchanged.
 *
 * What an edit set out to change is given as intents. Without the "pages"
 * intent the page structure must be identical; without "content" every page
 * must read the same text; without "forms" the fields must be the same fields
 * with the same values; without "annotate" and "pages" the annotations must
 * be the same. Titles, links and the document's descriptive metadata must
 * always survive.
 */
import type { LocalEngine } from '@embedpdf/engine/portable';
import type { PdfDocument } from './document';

export type PdfIntents = {
	annotate: boolean;
	forms: boolean;
	pages: boolean;
	content: boolean;
};

/** The intents a candidate declares, from the part names it carries. */
export function intentsOf(parts: readonly string[]): PdfIntents {
	const has = (name: string): boolean => parts.some((part) => part === name || part.startsWith(`${name}:`));
	return { annotate: has('annotate'), forms: has('forms'), pages: has('pages'), content: has('content') };
}

/** The pages (by their object number in the file being compared) whose original text an edit may change. */
export function contentPagesOf(parts: readonly string[]): Set<number> {
	const pages = new Set<number>();
	for (const part of parts) {
		if (!part.startsWith('content:')) continue;
		for (const number of part.slice('content:'.length).split(',')) {
			const value = Number(number);
			if (Number.isFinite(value)) pages.add(value);
		}
	}
	return pages;
}

export type FidelityReport = {
	/** What must be the same and is not. */
	problems: string[];
	/** What differs between the two files, whether allowed or not. */
	changed: string[];
};

type PageDesc = {
	objectNumber: number;
	width: number;
	height: number;
	rotation: number;
	text: string;
	/** Every annotation except widgets and links, in page order. */
	annotations: string[];
	/** Links with the page they go to, when they go to a page. */
	links: string[];
	widgets: number;
};

type DocDesc = {
	encrypted: boolean;
	pageCount: number;
	pages: PageDesc[];
	fields: Array<{ name: string; kind: string; value: string; widgets: number }>;
	outline: string[];
	metadata: string[];
};

const round = (value: number): number => Math.round(value * 100) / 100;
const rectText = (rect: { x: number; y: number; width: number; height: number }): string =>
	`${round(rect.x)},${round(rect.y)},${round(rect.width)},${round(rect.height)}`;

/** What a page and the document hold, reduced to text that can be compared. */
async function describe(doc: PdfDocument): Promise<DocDesc> {
	const { pages } = await doc.pages.list();
	const forms = await doc.forms.list().catch(() => null);
	const pageDescs: PageDesc[] = [];
	for (const page of pages) {
		const [text, annotations] = await Promise.all([doc.page(page.ref).text.get(), doc.page(page.ref).annotations.list()]);
		const pageDesc: PageDesc = {
			objectNumber: page.ref.objectNumber,
			width: round(page.size.width),
			height: round(page.size.height),
			rotation: page.rotation,
			text: text.text,
			annotations: [],
			links: [],
			widgets: 0,
		};
		for (const annotation of annotations.annotations) {
			const record = annotation as unknown as AnnotRecord;
			if (annotation.subtype === 'widget') pageDesc.widgets++;
			else if (annotation.subtype === 'link') {
				const target = record.target;
				pageDesc.links.push(`${rectText(annotation.rect)}>${target?.kind === 'goto' ? target.destination?.page?.objectNumber ?? '?' : target?.kind ?? '?'}`);
			} else {
				pageDesc.annotations.push([
					annotation.subtype,
					rectText(annotation.rect),
					record.contents ?? '',
					record.color ?? '',
					String(record.opacity ?? ''),
					String(record.quadPoints?.length ?? ''),
					String(record.inkList?.length ?? ''),
					record.reply?.to ? 'reply' : '',
				].join('|'));
			}
		}
		pageDescs.push(pageDesc);
	}
	const outline: string[] = [];
	const metadata = await doc.metadata.get().catch(() => null);
	return {
		encrypted: doc.security.state.encryption.requiresPassword === true,
		pageCount: pages.length,
		pages: pageDescs,
		fields: (forms?.fields ?? []).map((field) => {
			const value = field.kind === 'text' || field.kind === 'combobox' || field.kind === 'radio'
				? field.value
				: field.kind === 'checkbox' ? String(field.checked) : field.kind === 'listbox' ? field.selectedValues.join(',') : '';
			return { name: field.name, kind: field.kind, value, widgets: (field as { widgets: unknown[] }).widgets.length };
		}),
		outline,
		metadata: metadata ? [metadata.title, metadata.author, metadata.subject, metadata.keywords, metadata.creator].map((value) => value ?? '') : [],
	};
}

/** Flattens the outline to "title@page-object-number" lines. */
async function outlineOf(doc: PdfDocument): Promise<string[]> {
	const lines: string[] = [];
	const outline = await doc.outline.get().catch(() => null);
	const walk = (items: OutlineItemLike[]): void => {
		for (const item of items) {
			const target = item.target as { kind?: string; destination?: { page?: { objectNumber: number } } } | null;
			const page = target?.kind === 'goto' ? target.destination?.page?.objectNumber ?? '?' : target?.kind ?? 'none';
			lines.push(`${item.title}@${page}`);
			walk(item.children ?? []);
		}
	};
	walk(outline?.items ?? []);
	return lines;
}

type AnnotRecord = {
	contents?: string | null;
	color?: string | null;
	opacity?: number | null;
	quadPoints?: unknown[];
	inkList?: unknown[];
	reply?: { to?: unknown } | null;
	target?: { kind?: string; destination?: { page?: { objectNumber: number } } } | null;
};

type OutlineItemLike = { title: string; target: unknown; children?: OutlineItemLike[] };

/** True when the two files are byte-for-byte the same. */
export function sameBytes(a: Uint8Array, b: Uint8Array): boolean {
	return a.length === b.length && a.every((byte, index) => byte === b[index]);
}

/**
 * Compares `after` with `before`. Both are opened on their own and closed
 * again; neither is changed. `contentPages` names the pages, by their object
 * number in `before`, whose text an edit was allowed to change.
 */
export async function comparePdfFidelity(
	engine: LocalEngine,
	before: Uint8Array,
	after: Uint8Array,
	intents: PdfIntents,
	contentPages: ReadonlySet<number>,
	password?: string,
): Promise<FidelityReport> {
	const problems: string[] = [];
	const changed: string[] = [];
	const open = async (bytes: Uint8Array): Promise<PdfDocument> => {
		const doc = await engine.open({ kind: 'bytes', bytes: bytes.slice(0) }, password === undefined ? {} : { password });
		if (doc.security.state.encryption.requiresPassword === true && password !== undefined) {
			await doc.security.unlock({ password }).catch(() => undefined);
		}
		return doc;
	};
	const first = await open(before);
	let second: PdfDocument | null = null;
	try {
		second = await open(after);
		const [a, b] = [await describe(first), await describe(second)];
		a.outline = await outlineOf(first);
		b.outline = await outlineOf(second);
		if (a.encrypted !== b.encrypted) {
			problems.push(b.encrypted ? '候选文件变成了加密文件' : '候选文件失去了原有加密保护');
		}
		if (a.metadata.join('\u0000') !== b.metadata.join('\u0000')) {
			changed.push('metadata');
			problems.push('标题、作者、主题、关键词或创建程序发生了非预期改变');
		}
		// Fields are compared by name: a page operation may bring fields along or
		// take them away, but a field that exists in both files must hold the same.
		type FieldDesc = DocDesc['fields'][number];
		const fieldsOf = (list: FieldDesc[]): Map<string, FieldDesc> => new Map(list.map((field) => [field.name, field]));
		const beforeFields = fieldsOf(a.fields);
		const afterFields = fieldsOf(b.fields);
		const shared = [...beforeFields].filter(([name]) => afterFields.has(name));
		const sameField = (x: FieldDesc, y: FieldDesc): boolean => x.kind === y.kind && x.value === y.value;
		const valuesChanged = shared.some(([name, field]) => !sameField(field, afterFields.get(name)!));
		const setChanged = shared.length !== a.fields.length || shared.length !== b.fields.length
			|| shared.some(([name, field]) => field.widgets !== afterFields.get(name)!.widgets);
		if (valuesChanged || setChanged) changed.push('forms');
		if (!intents.forms && valuesChanged) {
			problems.push('表单字段的当前值或类型发生了非预期改变');
		}
		if (!intents.forms && !intents.pages && setChanged) {
			problems.push('表单字段被添加、删除或失去了控件');
		}
		if (!intents.pages) {
			if (a.pageCount !== b.pageCount) {
				problems.push(`页数从 ${a.pageCount} 变成了 ${b.pageCount}`);
			} else if (a.pages.some((page, index) => page.objectNumber !== b.pages[index]?.objectNumber)) {
				problems.push('页面顺序发生了非预期改变');
			}
			if (a.outline.join('\n') !== b.outline.join('\n')) {
				changed.push('outline');
				problems.push('目录（书签）发生了非预期改变');
			}
		} else if (a.outline.join('\n') !== b.outline.join('\n')) {
			changed.push('outline');
		}
		const structure = a.pageCount === b.pageCount
			&& a.pages.every((page, index) => page.objectNumber === b.pages[index]?.objectNumber
				&& page.width === b.pages[index]?.width && page.height === b.pages[index]?.height && page.rotation === b.pages[index]?.rotation);
		if (!intents.pages && !structure) {
			problems.push('页面尺寸或页面方向发生了非预期改变');
		}
		if (a.pages.some((page, index) => page.width !== b.pages[index]?.width || page.height !== b.pages[index]?.height || page.rotation !== b.pages[index]?.rotation)) {
			changed.push('pages');
		}
		const textOf = (page: PageDesc): string => page.text;
		let textDifferences = 0;
		let annotationDifferences = 0;
		let linkDifferences = 0;
		let widgetDifferences = 0;
		if (structure) {
			for (let index = 0; index < a.pages.length; index++) {
				const pa = a.pages[index]!;
				const pb = b.pages[index]!;
				if (textOf(pa) !== textOf(pb)) {
					textDifferences++;
					if (!intents.content || !contentPages.has(pa.objectNumber)) {
						problems.push(`第 ${index + 1} 页的文字在非原内容编辑中发生了改变`);
					}
				}
				if (pa.annotations.join('\n') !== pb.annotations.join('\n')) {
					annotationDifferences++;
					if (!intents.annotate) problems.push(`第 ${index + 1} 页的批注发生了非预期改变`);
				}
				if (pa.links.join('\n') !== pb.links.join('\n')) {
					linkDifferences++;
					problems.push(`第 ${index + 1} 页的链接发生了非预期改变`);
				}
				if (pa.widgets !== pb.widgets) {
					widgetDifferences++;
					if (!intents.forms) problems.push(`第 ${index + 1} 页的表单控件数量发生了非预期改变`);
				}
			}
		} else if (!intents.pages) {
			problems.push('无法逐页比对：页面结构不一致');
		}
		if (textDifferences > 0) changed.push('content');
		if (annotationDifferences > 0) changed.push('annotate');
		if (linkDifferences > 0) changed.push('links');
		if (widgetDifferences > 0) changed.push('forms');
		if (sameBytes(before, after)) problems.push('候选文件与原件完全相同');
		return { problems: [...new Set(problems)], changed: [...new Set(changed)] };
	} finally {
		await second?.close().catch(() => undefined);
		await first.close().catch(() => undefined);
	}
}
