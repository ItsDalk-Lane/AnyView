import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { DocxPackage, NS, attr, childIn, childrenIn, elementsIn, serializeXml, type XmlElement } from '../../src/office/docx/package';
import { addComment, commentAnchors, commentProblems, commentsIn, commentsPart, danglingCommentMarkers, initialsOf, markCommentEnd, markCommentStart, nextCommentId, removeComment, setCommentDone, setCommentText, shownTextOf } from '../../src/office/docx/comments';
import { ensureParagraphIds } from '../../src/office/docx/normalize';
import { paragraphById } from '../../src/office/docx/paragraphs';

const sample = (): Uint8Array => new Uint8Array(readFileSync(join(import.meta.dirname, '../fixtures/source/项目.docx')));
const PART = 'word/document.xml';

async function opened(): Promise<DocxPackage> {
	const pkg = await DocxPackage.open(sample());
	ensureParagraphIds(pkg);
	return pkg;
}

const paragraph = (pkg: DocxPackage, id: string): XmlElement => paragraphById(pkg, id)!.element;
/** A part as it stands, with its tree when it was changed. */
const xml = (pkg: DocxPackage, name: string): string => {
	const doc = pkg.xml(name);
	return doc ? serializeXml(doc) : '';
};
const textsOf = (pkg: DocxPackage, id: number): string[] => commentsIn(pkg).find((one) => one.id === id)?.paragraphs ?? [];
/** What a paragraph holds, in order: the text of its runs, a comment range's start as `[id`, its end as `]id` and its reference as `*id`, an insertion in braces. */
const marksOf = (element: XmlElement): string[] => {
	const out: string[] = [];
	const textIn = (one: XmlElement, local: string): string => elementsIn(one, NS.w, local).map((held) => held.textContent ?? '').join('');
	for (const node of Array.from(element.childNodes)) {
		if (node.nodeType !== 1) continue;
		const one = node as XmlElement;
		if (one.localName === 'commentRangeStart') out.push('[' + (attr(one, 'id') ?? ''));
		else if (one.localName === 'commentRangeEnd') out.push(']' + (attr(one, 'id') ?? ''));
		else if (one.localName === 'r' && childIn(one, NS.w, 'commentReference')) out.push('*' + (attr(childIn(one, NS.w, 'commentReference'), 'id') ?? ''));
		else if (one.localName === 'r') out.push(textIn(one, 't'));
		else if (one.localName === 'ins') out.push('{+' + textIn(one, 't') + '+}');
		else if (one.localName === 'del') out.push('{-' + textIn(one, 'delText') + '-}');
	}
	return out;
};

describe('comments: what they say, the text they are anchored to, and how they are changed in the package (W05)', () => {
	it('reads the sample: one comment on text of the fourth paragraph, with the range around an insertion and a deletion', async () => {
		const pkg = await opened();
		expect(commentsPart(pkg)).toBe('word/comments.xml');
		expect(commentsIn(pkg)).toEqual([{ id: 0, author: '本地用户', date: '2026-01-02T03:04:05.000Z', initials: 'AV', paragraphs: ['请核对第二节方向。'], paraId: '40000013', parent: null, done: false }]);
		expect(commentAnchors(pkg, 0)).toEqual([{ part: PART, paraId: '40000005', text: '第一段正文（新增）' }]);
		// What a paragraph shows: the text of its runs with the revisions taken in, and an object character for a picture and for the comment's reference.
		expect(shownTextOf(paragraph(pkg, '40000001')).text).toBe('计划说明：先甲后乙，再核对方向。');
		expect(shownTextOf(paragraph(pkg, '40000005')).text).toBe('第一段正文（新增）\uFFFC');
		expect(shownTextOf(paragraph(pkg, '40000006')).text).toBe('\uFFFC');
		expect(shownTextOf(paragraph(pkg, '40000007')).text).toBe('\uFFFC');
		expect(shownTextOf(paragraph(pkg, '40000005')).marks).toEqual([
			{ kind: 'start', id: '0', at: 0 },
			{ kind: 'end', id: '0', at: 9 },
		]);
		expect(marksOf(paragraph(pkg, '40000005'))).toEqual(['[0', '第一段正文', '{+（新增）+}', '{-（旧文字）-}', ']0', '*0']);
		expect(nextCommentId(pkg)).toBe(1);
		expect(danglingCommentMarkers(pkg)).toEqual([]);
		expect(initialsOf('本地用户')).toBeNull();
		expect(initialsOf('Zhang San')).toBe('ZS');
	});

	it('anchors a comment to a range in the middle of a run by cutting the run, so that the text around it stays as it was', async () => {
		const pkg = await opened();
		const id = addComment(pkg, { part: PART, from: { paragraph: paragraph(pkg, '40000001'), offset: 5 }, to: { paragraph: paragraph(pkg, '40000001'), offset: 8 } }, { author: 'Zhang San', date: '2026-12-15T08:00:00Z', text: '先做甲还是乙？' });
		expect(id).toBe(1);
		const element = paragraph(pkg, '40000001');
		expect(marksOf(element)).toEqual(['计划说明：', '[1', '先甲后', ']1', '*1', '乙，再核对方向。']);
		// The text is as it was, with the comment's reference shown as one object character after the range, as the engine shows it too.
		expect(shownTextOf(element).text).toBe('计划说明：先甲后\uFFFC乙，再核对方向。');
		// The comment under the same id, with what Word's newer parts add to it.
		expect(commentsIn(pkg)[1]).toMatchObject({ id: 1, author: 'Zhang San', date: '2026-12-15T08:00:00Z', initials: 'ZS', paragraphs: ['先做甲还是乙？'], parent: null, done: false });
		expect(commentAnchors(pkg, 1)).toEqual([{ part: PART, paraId: '40000001', text: '先甲后' }]);
		for (const name of ['word/commentsExtended.xml', 'word/commentsIds.xml', 'word/commentsExtensible.xml']) {
			expect(pkg.has(name), name).toBe(true);
			expect(xml(pkg, '[Content_Types].xml'), name).toContain(`/word/${name.split('/').pop()}`);
			expect(pkg.relationshipsOfType(PART, '').length, name).toBeGreaterThanOrEqual(0);
		}
		expect(xml(pkg, 'word/commentsExtended.xml')).toContain(`w15:paraId="${commentsIn(pkg)[1]!.paraId}" w15:done="0"`);
		expect(xml(pkg, 'word/commentsExtensible.xml')).toContain('w16cex:dateUtc="2026-12-15T08:00:00Z"');
		expect(xml(pkg, 'word/commentsIds.xml')).toMatch(/w16cid:paraId="[0-9A-F]+" w16cid:durableId="[0-9A-F]{8}"/);
		expect(xml(pkg, 'word/comments.xml')).toContain('w:initials="ZS"');
	});

	it('anchors a comment across two paragraphs, and to a whole paragraph, to its start and to its end', async () => {
		const pkg = await opened();
		const first = addComment(pkg, { part: PART, from: { paragraph: paragraph(pkg, '40000001'), offset: 13 }, to: { paragraph: paragraph(pkg, '40000002'), offset: 2 } }, { author: 'A B', date: '2026-12-15T08:00:00Z', text: '跨段' });
		// As Word writes a range across paragraphs: it begins in the first and ends, with its reference, in the last; the first paragraph's end has no marker, and the engine selects the whole range when asked for the comment.
		expect(marksOf(paragraph(pkg, '40000001'))).toEqual(['计划说明：先甲后乙，再核对', '[1', '方向。']);
		expect(marksOf(paragraph(pkg, '40000002'))).toEqual(['第一', ']1', '*1', '步']);
		expect(commentAnchors(pkg, first)).toEqual([{ part: PART, paraId: '40000001', text: '方向。\n第一' }]);
		const whole = addComment(pkg, { part: PART, from: { paragraph: paragraph(pkg, '40000003'), offset: 0 }, to: { paragraph: paragraph(pkg, '40000003'), offset: 3 } }, { author: 'A B', date: '2026-12-15T08:00:00Z', text: '整段' });
		expect(marksOf(paragraph(pkg, '40000003'))).toEqual(['[2', '第二步', ']2', '*2']);
		expect(commentAnchors(pkg, whole)).toEqual([{ part: PART, paraId: '40000003', text: '第二步' }]);
		// An empty range is marked before its end and reference, which follow one another.
		const doc = pkg.xml(PART)!;
		const empty = paragraph(pkg, '40000004');
		const start = markCommentStart(doc, empty, 1, 3);
		markCommentEnd(doc, empty, 1, 3, { after: start });
		expect(marksOf(empty)).toEqual(['第', '[3', ']3', '*3', '三步']);
		expect(shownTextOf(empty).text).toBe('第\uFFFC三步');
		expect(commentAnchors(pkg, 3)).toEqual([{ part: PART, paraId: '40000004', text: '' }]);
		// A range over the paragraph with a picture: one object character, which the run holds without text.
		const picture = paragraph(pkg, '40000006');
		markCommentStart(doc, picture, 0, 4);
		markCommentEnd(doc, picture, 1, 4);
		expect(marksOf(picture)).toEqual(['[4', '', ']4', '*4']);
		expect(shownTextOf(picture).text).toBe('\uFFFC\uFFFC');
	});

	it('changes what a comment says, says whether its thread is resolved, and takes it away with everything that tells of it', async () => {
		const pkg = await opened();
		const anchor = (id: string, from: number, to: number) => ({ part: PART, from: { paragraph: paragraph(pkg, id), offset: from }, to: { paragraph: paragraph(pkg, id), offset: to } });
		const head = addComment(pkg, anchor('40000001', 5, 8), { author: 'A', date: '2026-12-15T08:00:00Z', text: '第一行\n第二行' });
		const reply = addComment(pkg, anchor('40000001', 5, 8), { author: 'B', date: '2026-12-15T08:01:00Z', text: '回复', parent: head });
		expect([textsOf(pkg, head), textsOf(pkg, reply)]).toEqual([['第一行', '第二行'], ['回复']]);
		expect(commentsIn(pkg).find((one) => one.id === reply)).toMatchObject({ parent: head, done: false });
		expect(xml(pkg, 'word/commentsExtended.xml')).toContain(`w15:paraIdParent="${commentsIn(pkg).find((one) => one.id === head)!.paraId}"`);
		// The reply's range lies inside the head's: its end and reference come before the head's.
		expect(marksOf(paragraph(pkg, '40000001'))).toEqual(['计划说明：', '[1', '[2', '先甲后', ']2', '*2', ']1', '*1', '乙，再核对方向。']);
		// The text of the head is changed; its first paragraphs keep their reference mark.
		setCommentText(pkg, head, '改过的\n两行');
		expect(textsOf(pkg, head)).toEqual(['改过的', '两行']);
		const headElement = childrenIn(pkg.xml('word/comments.xml')!.documentElement, NS.w, 'comment')[1]!;
		expect(elementsIn(headElement, NS.w, 'annotationRef').length).toBe(1);
		expect(elementsIn(headElement, NS.w, 'p').length).toBe(2);
		// Resolving the reply resolves the thread, which is said of its first comment; resolving the head says the same.
		setCommentDone(pkg, reply, true);
		expect(commentsIn(pkg).find((one) => one.id === head)).toMatchObject({ done: true });
		expect(commentsIn(pkg).find((one) => one.id === reply)?.done).toBe(false);
		setCommentDone(pkg, head, false);
		expect(commentsIn(pkg).map((one) => [one.id, one.done])).toEqual([[0, false], [head, false], [reply, false]]);
		// The comment of the sample had no entry before; it has one now, so that resolving it can be told.
		expect(xml(pkg, 'word/commentsExtended.xml')).toContain(`w15:paraId="40000013" w15:done="0"`);
		// A reply on its own goes alone; the head takes its replies with it.
		expect(removeComment(pkg, reply)).toEqual([reply]);
		expect(commentsIn(pkg).map((one) => one.id)).toEqual([0, head]);
		expect(xml(pkg, 'word/commentsExtended.xml')).not.toContain('回复');
		const again = addComment(pkg, anchor('40000001', 5, 8), { author: 'B', date: '2026-12-15T08:02:00Z', text: '再回复', parent: head });
		expect(removeComment(pkg, head)).toEqual([head, again]);
		expect(commentsIn(pkg).map((one) => one.id)).toEqual([0]);
		expect(marksOf(paragraph(pkg, '40000001'))).toEqual(['计划说明：', '先甲后', '乙，再核对方向。']);
		expect(danglingCommentMarkers(pkg)).toEqual([]);
		expect(xml(pkg, 'word/commentsExtended.xml').match(/w15:commentEx/g)?.length).toBe(1);
		expect(xml(pkg, 'word/commentsIds.xml')).not.toContain('commentId ');
		expect(xml(pkg, 'word/commentsExtensible.xml')).not.toContain('commentExtensible ');
		// The last comment going leaves nothing that tells of any, and no marker behind.
		expect(removeComment(pkg, 0)).toEqual([0]);
		expect(commentsIn(pkg)).toEqual([]);
		expect(commentProblems(pkg)).toEqual([]);
		expect(elementsIn(pkg.xml(PART), NS.w, 'commentReference').length).toBe(0);
		expect(pkg.has('word/comments.xml')).toBe(true);
		// A marker without a comment is reported, and swept when a comment is taken away.
		const stray = pkg.xml(PART)!.createElementNS(NS.w, 'w:commentRangeStart');
		stray.setAttributeNS(NS.w, 'w:id', '9');
		paragraph(pkg, '4000000A').appendChild(stray);
		expect(danglingCommentMarkers(pkg)).toEqual(['9']);
		expect(commentProblems(pkg)).toEqual(['有 1 处批注标记没有对应的批注（编号 9）']);
		const extra = addComment(pkg, anchor('40000001', 0, 2), { author: 'C', date: '2026-12-15T08:03:00Z', text: '清掉悬空的' });
		expect(removeComment(pkg, extra)).toEqual([extra]);
		expect(danglingCommentMarkers(pkg)).toEqual([]);
	});

	it('refuses what cannot be done: a range past the text, a comment that is not there; nothing is written then', async () => {
		const pkg = await opened();
		const doc = pkg.xml(PART)!;
		const one = paragraph(pkg, '40000001');
		expect(() => markCommentStart(doc, one, 17, 1)).toThrow('超出');
		expect(() => markCommentEnd(doc, one, 17, 1)).toThrow('超出');
		expect(() => setCommentText(pkg, 5, 'x')).toThrow('没有这条批注');
		expect(() => setCommentDone(pkg, 5, true)).toThrow('没有这条批注');
		expect(() => addComment(pkg, { part: PART, from: { paragraph: one, offset: 0 }, to: { paragraph: one, offset: 1 } }, { author: 'A', date: '2026-12-15T08:00:00Z', text: 'x', parent: 5 })).toThrow('已经不在了');
		expect(commentsIn(pkg).map((each) => each.id)).toEqual([0]);
		expect(marksOf(one)).toEqual(['计划说明：先甲后乙，再核对方向。']);
	});
});
