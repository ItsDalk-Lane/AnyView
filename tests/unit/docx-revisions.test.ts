import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { DocxPackage, NS, appendTo, attr, childIn, childrenIn, elementsIn, type XmlDocument, type XmlElement } from '../../src/office/docx/package';
import { normalisePackage } from '../../src/office/docx/normalize';
import { paragraphById } from '../../src/office/docx/paragraphs';
import { hasRevisions, revisionAuthors, revisionCount, revisionsIn, revisionsInParagraph } from '../../src/office/docx/revisions';

const sample = (): Uint8Array => new Uint8Array(readFileSync(join(import.meta.dirname, '../fixtures/source/项目.docx')));
const PART = 'word/document.xml';

async function opened(): Promise<DocxPackage> {
	const pkg = await DocxPackage.open(sample());
	// As the document is given to the editor: the dates of the sample's revisions in Word's form.
	normalisePackage(pkg);
	return pkg;
}

/** An element in the Word vocabulary, written as a revision: with an id, an author and a date. */
function revisionElement(doc: XmlDocument, local: string, id: number, author = '审阅人'): XmlElement {
	const element = doc.createElementNS(NS.w, `w:${local}`);
	for (const [name, value] of [['id', String(id)], ['author', author], ['date', '2026-12-15T09:00:00Z']] as const) element.setAttributeNS(NS.w, `w:${name}`, value);
	return element;
}

describe('revisions: what the document records of the changes made under tracking (W05)', () => {
	it('reads the sample: an insertion and a deletion in one paragraph, by the ids the engine knows them by', async () => {
		const pkg = await opened();
		expect(revisionsIn(pkg)).toEqual([
			{ id: 1, kind: 'insertion', detail: 'ins', author: '本地用户', date: '2026-01-02T03:04:05Z', text: '（新增）', part: PART, paraId: '40000005' },
			{ id: 2, kind: 'deletion', detail: 'del', author: '本地用户', date: '2026-01-02T03:04:05Z', text: '（旧文字）', part: PART, paraId: '40000005' },
		]);
		expect(revisionsInParagraph(pkg, '40000005')).toHaveLength(2);
		expect(revisionsInParagraph(pkg, '40000001')).toEqual([]);
		expect(revisionAuthors(pkg)).toEqual(['本地用户']);
		expect(revisionCount(pkg)).toEqual({ total: 2, insertions: 1, deletions: 1, formats: 0, others: 0 });
		expect(hasRevisions(pkg)).toBe(true);
	});

	it('tells a paragraph mark, a change of properties, a row, a cell and a revision over several runs apart', async () => {
		const pkg = await opened();
		const doc = pkg.xml(PART)!;
		// A paragraph mark inserted, and the paragraph's properties changed.
		const third = paragraphById(pkg, '40000003')!.element;
		const properties = childIn(third, NS.w, 'pPr')!;
		appendTo(doc, appendTo(doc, properties, 'w', NS.w, 'rPr'), 'w', NS.w, 'ins');
		const mark = revisionElement(doc, 'ins', 3);
		childIn(properties, NS.w, 'rPr')!.appendChild(mark);
		properties.appendChild(revisionElement(doc, 'pPrChange', 4, '格式君'));
		// A run's properties changed.
		const run = childrenIn(paragraphById(pkg, '40000002')!.element, NS.w, 'r')[0]!;
		appendTo(doc, appendTo(doc, run, 'w', NS.w, 'rPr'), 'w', NS.w, 'rPrChange');
		childIn(run, NS.w, 'rPr')!.appendChild(revisionElement(doc, 'rPrChange', 5, '格式君'));
		// A row deleted, a cell inserted.
		const row = elementsIn(doc, NS.w, 'tr')[0]!;
		const rowProperties = childIn(row, NS.w, 'trPr') ?? appendTo(doc, row, 'w', NS.w, 'trPr');
		rowProperties.appendChild(revisionElement(doc, 'del', 6));
		const cell = elementsIn(row, NS.w, 'tc')[0]!;
		const cellProperties = childIn(cell, NS.w, 'tcPr') ?? appendTo(doc, cell, 'w', NS.w, 'tcPr');
		cellProperties.appendChild(revisionElement(doc, 'cellIns', 7));
		// One insertion over two runs.
		const first = paragraphById(pkg, '40000001')!.element;
		for (const text of ['新', '增']) {
			const insertion = revisionElement(doc, 'ins', 8);
			const held = appendTo(doc, insertion, 'w', NS.w, 'r');
			appendTo(doc, held, 'w', NS.w, 't').textContent = text;
			first.appendChild(insertion);
		}
		pkg.setXml(PART, doc);
		// In the order of the document: the first paragraph, the list item, the third item, the fourth paragraph, then the table's cell and the row's properties, which the test put after its cells.
		const written = '2026-12-15T09:00:00Z';
		expect(revisionsIn(pkg)).toEqual([
			{ id: 8, kind: 'insertion', detail: 'ins', author: '审阅人', date: written, text: '新增', part: PART, paraId: '40000001' },
			{ id: 5, kind: 'format', detail: 'rPrChange', author: '格式君', date: written, text: '第一步', part: PART, paraId: '40000002' },
			{ id: 3, kind: 'paragraphMark', detail: 'insertion', author: '审阅人', date: written, text: '', part: PART, paraId: '40000003' },
			{ id: 4, kind: 'format', detail: 'pPrChange', author: '格式君', date: written, text: '第二步', part: PART, paraId: '40000003' },
			{ id: 1, kind: 'insertion', detail: 'ins', author: '本地用户', date: '2026-01-02T03:04:05Z', text: '（新增）', part: PART, paraId: '40000005' },
			{ id: 2, kind: 'deletion', detail: 'del', author: '本地用户', date: '2026-01-02T03:04:05Z', text: '（旧文字）', part: PART, paraId: '40000005' },
			{ id: 7, kind: 'cell', detail: 'cellIns', author: '审阅人', date: written, text: '', part: PART, paraId: null },
			{ id: 6, kind: 'row', detail: 'deletion', author: '审阅人', date: written, text: '', part: PART, paraId: null },
		]);
		expect(revisionAuthors(pkg)).toEqual(['审阅人', '格式君', '本地用户']);
		expect(revisionCount(pkg)).toEqual({ total: 8, insertions: 2, deletions: 1, formats: 2, others: 3 });
		// The comment's range start is no revision: it has an id but no author.
		expect(attr(elementsIn(doc, NS.w, 'commentRangeStart')[0]!, 'author')).toBeNull();
	});

	it('says a document without revisions has none', async () => {
		const pkg = await opened();
		const doc = pkg.xml(PART)!;
		for (const local of ['ins', 'del']) for (const one of elementsIn(doc, NS.w, local)) one.parentNode?.replaceChild(one.firstChild as XmlElement, one);
		pkg.setXml(PART, doc);
		expect(revisionsIn(pkg)).toEqual([]);
		expect(hasRevisions(pkg)).toBe(false);
	});

	it('reads text typed over a selection as one replacement where the deletion and the insertion share an id, as the engine writes it, and as two where Word gives each its own', async () => {
		const pkg = await opened();
		const doc = pkg.xml(PART)!;
		const first = paragraphById(pkg, '40000000')!.element;
		/** The first paragraph's “甲”, as the sample's revisions in the fourth paragraph are written. */
		const replace = (idOf: (local: string) => number, author: string): void => {
			const run = childrenIn(first, NS.w, 'r')[0]!;
			const held = elementsIn(run, NS.w, 't')[0]!;
			const made = (local: string, text: string): XmlElement => {
				const mark = revisionElement(doc, local, idOf(local), author);
				const one = appendTo(doc, mark, 'w', NS.w, 'r');
				appendTo(doc, one, 'w', NS.w, local === 'del' ? 'delText' : 't').textContent = text;
				return mark;
			};
			held.textContent = '计划';
			first.appendChild(made('del', '甲'));
			first.appendChild(made('ins', '乙'));
		};
		replace(() => 9, '审阅人');
		pkg.setXml(PART, doc);
		const written = '2026-12-15T09:00:00Z';
		expect(revisionsIn(pkg)[0]).toEqual({ id: 9, kind: 'replacement', detail: 'del ins', author: '审阅人', date: written, text: '甲 → 乙', part: PART, paraId: '40000000' });
		expect(revisionCount(pkg)).toEqual({ total: 3, insertions: 2, deletions: 2, formats: 0, others: 0 });
		// Written as Word writes it, a deletion and an insertion of their own: two revisions, each on its own.
		for (const local of ['del', 'ins']) elementsIn(first, NS.w, local)[0]!.setAttributeNS(NS.w, 'w:id', local === 'del' ? '10' : '11');
		expect(revisionsIn(pkg).slice(0, 2).map((one) => [one.id, one.kind, one.text])).toEqual([
			[10, 'deletion', '甲'],
			[11, 'insertion', '乙'],
		]);
		expect(revisionCount(pkg)).toEqual({ total: 4, insertions: 2, deletions: 2, formats: 0, others: 0 });
	});
});
