/**
 * What every package the plugin hands on gets, whoever wrote it: an id for
 * every paragraph, by which the editor and the package agree on a paragraph
 * across edits and reloads, and dates in the form Word's schema names. The
 * engine writes the date of a tracked change as a JavaScript date string,
 * which is no date to Word.
 */
import type { Attr, Document as XmlDocument, Element as XmlElement } from '@xmldom/xmldom';
import { DocxPackage, NS, REL, elementsIn, joinPart, mainPartOf, rootOf, serializeXml, setAttrIn } from './package';

/** The parts that hold paragraphs: the document and what hangs on it. */
export function storyParts(pkg: DocxPackage): string[] {
	const main = mainPartOf(pkg);
	const parts = new Set<string>([main]);
	for (const type of [REL.header, REL.footer, REL.footnotes, REL.endnotes, REL.comments]) {
		for (const one of pkg.relationshipsOfType(main, type)) parts.add(joinPart(main, one.target));
	}
	return [...parts].filter((name) => pkg.has(name));
}

/** A paragraph id as Word writes it: one to eight hex digits below 0x80000000. */
export function isParagraphId(value: string | null): value is string {
	if (value === null || !/^[0-9A-Fa-f]{1,8}$/.test(value)) return false;
	return Number.parseInt(value, 16) < 0x80000000;
}

/** Names a vocabulary on the root as one a reader may ignore when it does not know it. */
function markIgnorable(doc: XmlDocument, prefix: string): void {
	const root = rootOf(doc);
	const tokens = (root.getAttributeNS(NS.mc, 'Ignorable') ?? '').split(/\s+/).filter((token) => token !== '');
	if (tokens.includes(prefix)) return;
	setAttrIn(doc, root, 'mc', NS.mc, 'Ignorable', [...tokens, prefix].join(' '));
}

/**
 * Gives every paragraph of every story an id that it keeps from then on, in
 * the document, its headers, footers, footnotes, endnotes and comments. One
 * that is not a Word paragraph id, or that another paragraph already has,
 * is replaced; an id is one paragraph's in the whole document, not only in
 * its own part. Returns how many were written.
 */
export function ensureParagraphIds(pkg: DocxPackage): number {
	let written = 0;
	const stories = storyParts(pkg)
		.map((name) => ({ name, doc: pkg.xml(name) }))
		.filter((one): one is { name: string; doc: XmlDocument } => one.doc !== null);
	// Every id a paragraph has is taken before any is given, so that none is given twice.
	const taken = new Set<string>();
	for (const { doc } of stories) {
		for (const paragraph of elementsIn(doc, NS.w, 'p')) {
			const id = paragraph.getAttributeNS(NS.w14, 'paraId');
			if (isParagraphId(id)) taken.add(id.toUpperCase());
		}
	}
	let next = 0x40000000;
	const allocate = (): string => {
		while (taken.has(next.toString(16).toUpperCase())) next += 1;
		const id = (next++).toString(16).toUpperCase();
		taken.add(id);
		return id;
	};
	for (const { name, doc } of stories) {
		const paragraphs = elementsIn(doc, NS.w, 'p');
		const seen = new Set<string>();
		let changed = false;
		for (const paragraph of paragraphs) {
			const id = paragraph.getAttributeNS(NS.w14, 'paraId');
			if (isParagraphId(id)) {
				// The first paragraph with an id keeps it; a later one with the same id gets its own.
				if (!seen.has(id.toUpperCase())) {
					seen.add(id.toUpperCase());
					continue;
				}
			}
			setAttrIn(doc, paragraph, 'w14', NS.w14, 'paraId', allocate());
			changed = true;
			written++;
		}
		const before = serializeXml(doc);
		// Wherever a paragraph carries an id, a reader that does not know the vocabulary is told it may ignore it.
		if (taken.size > 0) markIgnorable(doc, 'w14');
		if (changed || serializeXml(doc) !== before) pkg.setXml(name, doc);
	}
	return written;
}

/** A date as Word writes it: UTC to the second. Null for text that is no date at all. */
export function wordDate(value: string): string | null {
	if (/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(\.\d+)?Z$/.test(value)) return value;
	// The form a JavaScript engine prints a date in, as "Fri Jan 02 2026 11:04:05 GMT+0800 (China Standard Time)".
	const printed = value.match(/^[A-Za-z]{3} ([A-Za-z]{3}) (\d{1,2}) (\d{4}) (\d{2}):(\d{2}):(\d{2}) GMT([+-])(\d{2})(\d{2})/);
	const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
	if (printed) {
		const month = months.indexOf(printed[1]!);
		const shift = (Number(printed[8]) * 60 + Number(printed[9])) * (printed[7] === '-' ? -1 : 1);
		if (month >= 0) {
			const utc = Date.UTC(Number(printed[3]), month, Number(printed[2]), Number(printed[4]), Number(printed[5]) - shift, Number(printed[6]));
			return new Date(utc).toISOString().replace(/\.\d{3}Z$/, 'Z');
		}
	}
	const parsed = new Date(value);
	if (Number.isNaN(parsed.getTime())) return null;
	return parsed.toISOString().replace(/\.\d{3}Z$/, 'Z');
}

export type PackageNormalisation = {
	/** Paragraphs given an id. */
	paragraphIds: number;
	/** Dates rewritten into the form Word's schema names. */
	dates: number;
	/** Dates that could not be read and were left as they are, with their part. */
	unreadableDates: Array<{ part: string; value: string }>;
};

/**
 * Rewrites every `w:date` that is not in Word's form, in every story: the
 * date of a tracked change, of a comment, of a property change. One that is
 * no date at all is left alone and reported, since nothing better can be put
 * in its place.
 */
export function normaliseDates(pkg: DocxPackage): Pick<PackageNormalisation, 'dates' | 'unreadableDates'> {
	let dates = 0;
	const unreadableDates: PackageNormalisation['unreadableDates'] = [];
	for (const name of storyParts(pkg)) {
		const doc = pkg.xml(name);
		if (!doc) continue;
		let changed = false;
		for (const element of Array.from<XmlElement>(rootOf(doc).getElementsByTagName('*'))) {
			for (const attribute of Array.from<Attr>(element.attributes)) {
				// Found by vocabulary; the local name is taken from the attribute's own name.
				if (attribute.namespaceURI !== NS.w || attribute.name.slice(attribute.name.indexOf(':') + 1) !== 'date') continue;
				const fixed = wordDate(attribute.value);
				if (fixed === null) unreadableDates.push({ part: name, value: attribute.value });
				else if (fixed !== attribute.value) {
					element.setAttributeNS(NS.w, 'w:date', fixed);
					dates++;
					changed = true;
				}
			}
		}
		if (changed) pkg.setXml(name, doc);
	}
	return { dates, unreadableDates };
}

/** Both, for a package about to be handed to the editor or to the disk. */
export function normalisePackage(pkg: DocxPackage): PackageNormalisation {
	const paragraphIds = ensureParagraphIds(pkg);
	const { dates, unreadableDates } = normaliseDates(pkg);
	return { paragraphIds, dates, unreadableDates };
}
