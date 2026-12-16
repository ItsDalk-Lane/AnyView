/**
 * Revisions: what the document records of the changes made under tracking,
 * read from the package.
 *
 * The engine resolves a revision, accepting or rejecting it at the caret,
 * and walks from one to the next; it has no way of telling a host what the
 * revisions are. This reads what Word wrote: who changed what, when and
 * where, by the id the engine knows each by, which is the id in the file.
 */
import { NS, attr, everyElement, type DocxPackage, type XmlElement } from './package';
import { storyParts } from './normalize';

/** What a revision records. A replacement is text typed over a selection, which the engine writes as a deletion and an insertion under one id. */
export type RevisionKind = 'insertion' | 'deletion' | 'replacement' | 'moveFrom' | 'moveTo' | 'format' | 'paragraphMark' | 'row' | 'cell';

export type RevisionAt = {
	/** The id in the file, by which the engine knows the revision too. */
	id: number;
	kind: RevisionKind;
	/** What was changed, for the kinds that say: which element records it, which properties for a format change, inserted or deleted for a paragraph mark or a row. */
	detail: string;
	author: string;
	date: string | null;
	/** The text it covers as Word wrote it, up to 80 characters: what was inserted, what was deleted and would come back, or both as “what was there → what is there now”. */
	text: string;
	part: string;
	paraId: string | null;
};

/** The run-level marks of a revision, by the kind they record. */
const TRACKED = new Set(['ins', 'del', 'moveFrom', 'moveTo']);

/** The elements that record a change of properties, by the properties' element. */
const PROPERTY_CHANGES = new Set(['rPrChange', 'pPrChange', 'tblPrChange', 'trPrChange', 'tcPrChange', 'sectPrChange', 'numberingChange']);

/** The paragraph a revision is in; null when it is in none, as a table's own properties are. */
function paragraphOf(element: XmlElement): XmlElement | null {
	for (let node: XmlElement | null = element; node; node = node.parentNode as XmlElement | null) if (node.localName === 'p' && node.namespaceURI === NS.w) return node;
	return null;
}

/** Whether an element lies in the properties of a paragraph mark or of a table row, where the same marks record other things. */
function markedIn(element: XmlElement, local: string): boolean {
	for (let node = element.parentNode; node && node.nodeType === 1; node = node.parentNode) {
		const one = node as XmlElement;
		if (one.localName === local && one.namespaceURI === NS.w) return true;
		// No further than the paragraph or the row: a run's properties do not hold a paragraph mark.
		if (one.localName === 'p' || one.localName === 'tr' || one.localName === 'tc') return false;
	}
	return false;
}

/** The text an element's runs hold, deleted text included. */
const textIn = (element: XmlElement): string => everyElement(element)
	.filter((one) => (one.localName === 't' || one.localName === 'delText') && one.namespaceURI === NS.w)
	.map((one) => one.textContent ?? '')
	.join('');

const kept = (text: string): string => text.slice(0, 80);

/** What a revision over runs is, from the texts its marks take away and put in: one of them, or a replacement where the same id covers a deletion and an insertion. */
function overRuns(texts: Map<string, string>): Pick<RevisionAt, 'kind' | 'detail' | 'text'> {
	const names = [...texts.keys()];
	if (names.includes('ins') && names.includes('del')) return { kind: 'replacement', detail: names.join(' '), text: names.map((one) => kept(texts.get(one) ?? '')).join(' → ') };
	const first = names[0] ?? 'ins';
	return { kind: first === 'ins' ? 'insertion' : first === 'del' ? 'deletion' : (first as 'moveFrom' | 'moveTo'), detail: names.join(' '), text: names.map((one) => kept(texts.get(one) ?? '')).join(' → ') };
}

/** Every revision of the document, in the order it has them: one for each id in each story, and for a revision over runs one however many runs it covers. */
export function revisionsIn(pkg: DocxPackage): RevisionAt[] {
	const out: RevisionAt[] = [];
	const byKey = new Map<string, { revision: RevisionAt; texts: Map<string, string> }>();
	for (const part of storyParts(pkg)) {
		const doc = pkg.xml(part);
		if (!doc) continue;
		for (const element of everyElement(doc)) {
			if (element.namespaceURI !== NS.w) continue;
			const local = element.localName ?? '';
			// A revision has the id the engine knows it by, and says who made it; the same elements without either are something else.
			const id = Number(attr(element, 'id'));
			const author = attr(element, 'author');
			if (author === null || !Number.isInteger(id)) continue;
			const date = attr(element, 'date');
			const paraId = paragraphOf(element)?.getAttributeNS(NS.w14, 'paraId') || null;
			// Where the element records its revision: over runs, or in the properties of a paragraph mark or of a row. The same id can be the id of a revision over runs and of a paragraph mark's: they are kept apart.
			const place = markedIn(element, 'rPr') ? 'mark' : markedIn(element, 'trPr') ? 'row' : TRACKED.has(local) ? 'runs' : local;
			const key = `${part}:${id}:${place}`;
			let revision: RevisionAt;
			let runs = false;
			let text = '';
			if (TRACKED.has(local)) {
				if (place === 'mark') revision = { id, kind: 'paragraphMark', detail: local === 'del' ? 'deletion' : 'insertion', author, date, text: '', part, paraId };
				else if (place === 'row') revision = { id, kind: 'row', detail: local === 'del' ? 'deletion' : local === 'ins' ? 'insertion' : local, author, date, text: '', part, paraId };
				else {
					runs = true;
					text = textIn(element);
					revision = { id, kind: 'insertion', detail: local, author, date, text: '', part, paraId };
				}
			} else if (PROPERTY_CHANGES.has(local)) {
				// The properties it changed are those of the run, the paragraph, the table, the row, the cell or the section it is in.
				const owner = element.parentNode as XmlElement | null;
				revision = { id, kind: 'format', detail: local, author, date, text: owner?.localName === 'rPr' ? kept(textIn(owner.parentNode as XmlElement)) : owner?.localName === 'pPr' ? kept(textIn(paragraphOf(element) ?? element)) : '', part, paraId };
			} else if (local === 'cellIns' || local === 'cellDel' || local === 'cellMerge') revision = { id, kind: 'cell', detail: local, author, date, text: '', part, paraId };
			else continue;
			const known = byKey.get(key);
			if (known) {
				if (runs) {
					// The same revision over several runs, or its deletion and its insertion: what it covers is read together.
					known.texts.set(local, (known.texts.get(local) ?? '') + text);
					Object.assign(known.revision, overRuns(known.texts));
				} else if (text && known.revision.text !== text) known.revision.text = kept(known.revision.text + text);
				continue;
			}
			const texts = new Map<string, string>();
			if (runs) {
				texts.set(local, text);
				Object.assign(revision, overRuns(texts));
			}
			byKey.set(key, { revision, texts });
			out.push(revision);
		}
	}
	return out;
}

/** The revisions a paragraph holds, in the order it has them. */
export function revisionsInParagraph(pkg: DocxPackage, paraId: string): RevisionAt[] {
	return revisionsIn(pkg).filter((one) => one.paraId === paraId);
}

/** Whether the document records any revision at all. */
export const hasRevisions = (pkg: DocxPackage): boolean => revisionsIn(pkg).length > 0;

/** The authors of the revisions, each once, in the order they are met. */
export function revisionAuthors(pkg: DocxPackage): string[] {
	return [...new Set(revisionsIn(pkg).map((one) => one.author))];
}

/** How many revisions of each kind a list of them has, for a line that says what is to review; a replacement is an insertion and a deletion both. */
export function countRevisions(all: RevisionAt[]): { total: number; insertions: number; deletions: number; formats: number; others: number } {
	return {
		total: all.length,
		insertions: all.filter((one) => one.kind === 'insertion' || one.kind === 'moveTo' || one.kind === 'replacement').length,
		deletions: all.filter((one) => one.kind === 'deletion' || one.kind === 'moveFrom' || one.kind === 'replacement').length,
		formats: all.filter((one) => one.kind === 'format').length,
		others: all.filter((one) => one.kind === 'paragraphMark' || one.kind === 'row' || one.kind === 'cell').length,
	};
}

/** How many revisions of each kind the document has. */
export const revisionCount = (pkg: DocxPackage): ReturnType<typeof countRevisions> => countRevisions(revisionsIn(pkg));
