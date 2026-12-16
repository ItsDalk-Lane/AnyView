import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { DocxPackage, NS, elementsIn } from '../../src/office/docx/package';
import { ensureParagraphIds, isParagraphId, normaliseDates, normalisePackage, storyParts, wordDate } from '../../src/office/docx/normalize';

const sample = (): Uint8Array => new Uint8Array(readFileSync(join(import.meta.dirname, '../fixtures/source/项目.docx')));

const idsOf = (pkg: DocxPackage, part: string): Array<string | null> =>
	elementsIn(pkg.xml(part), NS.w, 'p').map((one) => one.getAttributeNS(NS.w14, 'paraId'));

describe('paragraph ids and dates a Word package is given (chapter 08)', () => {
	it('names the parts that hold paragraphs: the document and what hangs on it', async () => {
		const pkg = await DocxPackage.open(sample());
		expect(storyParts(pkg).sort()).toEqual(['word/comments.xml', 'word/document.xml', 'word/endnotes.xml', 'word/footer1.xml', 'word/footnotes.xml', 'word/header1.xml']);
	});

	it('gives every paragraph of every story an id, keeps the ones that are Word ids, and declares the vocabulary', async () => {
		const pkg = await DocxPackage.open(sample());
		// One paragraph already has an id, one has text that is no Word id, and two share one.
		const doc = pkg.xml('word/document.xml')!;
		const paragraphs = elementsIn(doc, NS.w, 'p');
		paragraphs[0]!.setAttributeNS(NS.w14, 'w14:paraId', '0A1B2C3D');
		paragraphs[1]!.setAttributeNS(NS.w14, 'w14:paraId', 'not-an-id');
		paragraphs[2]!.setAttributeNS(NS.w14, 'w14:paraId', 'FFFFFFFF');
		paragraphs[3]!.setAttributeNS(NS.w14, 'w14:paraId', '0A1B2C3D');
		pkg.setXml('word/document.xml', doc);
		// Seven paragraphs elsewhere: in the header, the footer, the comment and the notes.
		const elsewhere = storyParts(pkg).filter((part) => part !== 'word/document.xml').reduce((sum, part) => sum + idsOf(pkg, part).length, 0);
		expect(elsewhere).toBe(7);
		// All of the document's paragraphs but the first get an id written, as do the seven elsewhere.
		expect(ensureParagraphIds(pkg)).toBe(paragraphs.length - 1 + elsewhere);
		const ids = idsOf(pkg, 'word/document.xml');
		expect(ids[0]).toBe('0A1B2C3D');
		expect(ids).toHaveLength(paragraphs.length);
		expect(new Set(ids).size).toBe(paragraphs.length);
		for (const id of ids) expect(isParagraphId(id)).toBe(true);
		for (const part of ['word/header1.xml', 'word/footer1.xml', 'word/comments.xml', 'word/footnotes.xml']) {
			expect(idsOf(pkg, part).length).toBeGreaterThan(0);
			for (const id of idsOf(pkg, part)) expect(isParagraphId(id)).toBe(true);
		}
		const text = pkg.text('word/document.xml');
		expect(text).toContain('mc:Ignorable="w14 w15 wp14"');
		// A second pass writes nothing and changes nothing.
		const once = pkg.text('word/document.xml');
		expect(ensureParagraphIds(pkg)).toBe(0);
		expect(pkg.text('word/document.xml')).toBe(once);
		// Where a paragraph carries an id, the root names the vocabulary as one a reader may ignore, even when no id was written.
		pkg.setText('word/document.xml', once.replace('mc:Ignorable="w14 w15 wp14"', 'mc:Ignorable="w15 wp14"'));
		expect(ensureParagraphIds(pkg)).toBe(0);
		const undeclared = pkg.text('word/document.xml');
		expect(undeclared).toContain('mc:Ignorable="w15 wp14 w14"');
		expect(undeclared.match(/xmlns:w14=/g)).toHaveLength(1);
	});

	it('tells a Word date from what is not one', () => {
		expect(wordDate('2026-01-02T03:04:05Z')).toBe('2026-01-02T03:04:05Z');
		expect(wordDate('2026-01-02T03:04:05.123Z')).toBe('2026-01-02T03:04:05.123Z');
		// What the engine prints: the same moment, in the machine's zone.
		expect(wordDate('Fri Jan 02 2026 11:04:05 GMT+0800 (China Standard Time)')).toBe('2026-01-02T03:04:05Z');
		expect(wordDate('Wed Dec 31 2025 19:04:05 GMT-0800 (Pacific Standard Time)')).toBe('2026-01-01T03:04:05Z');
		expect(wordDate('2026-01-02T11:04:05+08:00')).toBe('2026-01-02T03:04:05Z');
		expect(wordDate('不是日期')).toBeNull();
		expect(wordDate('')).toBeNull();
	});

	it('rewrites the dates of tracked changes and comments into the form Word names, and reports one it cannot read', async () => {
		const pkg = await DocxPackage.open(sample());
		const doc = pkg.xml('word/document.xml')!;
		elementsIn(doc, NS.w, 'ins')[0]!.setAttributeNS(NS.w, 'w:date', 'Fri Jan 02 2026 11:04:05 GMT+0800 (China Standard Time)');
		elementsIn(doc, NS.w, 'del')[0]!.setAttributeNS(NS.w, 'w:date', '看不懂');
		pkg.setXml('word/document.xml', doc);
		const comments = pkg.xml('word/comments.xml')!;
		elementsIn(comments, NS.w, 'comment')[0]!.setAttributeNS(NS.w, 'w:date', 'Thu Jan 01 2026 16:00:00 GMT-0800 (Pacific Standard Time)');
		pkg.setXml('word/comments.xml', comments);
		const result = normaliseDates(pkg);
		expect(result.dates).toBe(2);
		expect(result.unreadableDates).toEqual([{ part: 'word/document.xml', value: '看不懂' }]);
		const after = pkg.xml('word/document.xml')!;
		expect(elementsIn(after, NS.w, 'ins')[0]!.getAttributeNS(NS.w, 'date')).toBe('2026-01-02T03:04:05Z');
		// What could not be read is left as it was: nothing better is known to put there.
		expect(elementsIn(after, NS.w, 'del')[0]!.getAttributeNS(NS.w, 'date')).toBe('看不懂');
		expect(elementsIn(pkg.xml('word/comments.xml'), NS.w, 'comment')[0]!.getAttributeNS(NS.w, 'date')).toBe('2026-01-02T00:00:00Z');
		// Everything else in the part is as it was.
		expect(elementsIn(after, NS.w, 'delText')[0]!.textContent).toBe('（旧文字）');
		expect(normaliseDates(pkg)).toEqual({ dates: 0, unreadableDates: [{ part: 'word/document.xml', value: '看不懂' }] });
	});

	it('does both at once for a package about to be handed on', async () => {
		const pkg = await DocxPackage.open(sample());
		const result = normalisePackage(pkg);
		// Every paragraph of every story, and the two revision dates the sample was built with.
		const total = storyParts(pkg).reduce((sum, part) => sum + idsOf(pkg, part).length, 0);
		expect(result.paragraphIds).toBe(total);
		expect(result.dates).toBe(2);
		expect(result.unreadableDates).toEqual([]);
	});
});
