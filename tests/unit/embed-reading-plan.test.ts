import { describe, expect, it } from 'vitest';
import { findEmbeds, pairEmbeds, type RenderedLink } from '../../src/embeds/reading-plan';

/** The test note of chapter 12, with the native lines kept to prove they are left alone. */
const NOTE = [
	'[[资料/项目.docx|打开文档]]',
	'![[资料/项目.docx]]',
	'![[资料/销量.xlsx]]',
	'![[资料/演示.pptx|640x360]]',
	'![[资料/客户.csv]]',
	'![[资料/交互.html]]',
	'![[资料/示例.py]]',
	'![[资料/中文.txt]]',
	'![[资料/合同.pdf#page=2&height=400]]',
	'![文本](../资料/中文.txt)',
	'行内引用 ![[资料/客户.csv]] 后面还有文字。',
	'![[资料/不存在.docx]]',
].join('\n');

describe('reading-mode plan (E03)', () => {
	it('finds every embed of the test note in order, and no plain link', () => {
		const found = findEmbeds(NOTE);
		expect(found.map((item) => item.request.link)).toEqual([
			'资料/项目.docx', '资料/销量.xlsx', '资料/演示.pptx', '资料/客户.csv', '资料/交互.html',
			'资料/示例.py', '资料/中文.txt', '资料/合同.pdf', '../资料/中文.txt', '资料/客户.csv', '资料/不存在.docx',
		]);
		expect(found.map((item) => item.line)).toEqual([1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11]);
		// Only the one followed by more words shares its line.
		expect(found.filter((item) => !item.ownLine).map((item) => item.line)).toEqual([10]);
	});

	it('keeps size, title and native parameters as written', () => {
		const found = findEmbeds(NOTE);
		const byLine = (line: number) => found.find((item) => item.line === line)!.request;
		expect(byLine(3).size).toEqual({ width: 640, height: 360 });
		expect(byLine(8).subpath).toBe('#page=2&height=400');
		expect(byLine(9)).toMatchObject({ syntax: 'markdown', title: '文本' });
	});

	it('marks where each embed starts and ends inside its line', () => {
		const [inline] = findEmbeds('前面 ![[资料/客户.csv]] 后面');
		expect(inline).toMatchObject({ start: 3, end: 3 + '![[资料/客户.csv]]'.length, ownLine: false });
	});

	it('takes nothing from code blocks, inline code, escaped text or comments', () => {
		const text = [
			'```md',
			'![[资料/项目.docx]]',
			'```',
			'`![[资料/销量.xlsx]]`',
			'\\![[资料/演示.pptx]]',
			'%% ![[资料/示例.py]] %%',
			'%%',
			'![[资料/交互.html]]',
			'%%',
			'',
			'    ![[资料/示例.py]]',
			'![[资料/中文.txt]]',
			'~~~',
			'![文本](../资料/中文.txt)',
			'~~~',
			'段落',
			// Indentation cannot start code in the middle of a paragraph, so this is still an embed.
			'    ![[资料/客户.csv]]',
			'说明 %% 一段 %% 之后 ![[资料/客户.csv]]',
		].join('\n');
		expect(findEmbeds(text).map((item) => item.line)).toEqual([11, 16, 17]);
	});

	it('pairs two embeds of one file with two nodes in order, and prefers a node drawn as an embed', () => {
		const found = findEmbeds('![[资料/客户.csv]]\n行内 ![[资料/客户.csv]] 文字\n![[资料/项目.docx]]');
		const rendered: RenderedLink[] = [
			{ link: '资料/客户.csv', embed: true },
			{ link: '客户.csv', embed: true },
			{ link: '资料/项目.docx', embed: false },
		];
		expect(pairEmbeds(found, rendered)).toEqual([
			{ source: found[0], node: 0 },
			{ source: found[1], node: 1 },
			// A link alone stands for an embed only when the embed has a line of its own.
			{ source: found[2], node: 2 },
		]);
	});

	it('leaves an inline embed alone when the host only drew a link for it, and an embed with no node', () => {
		const found = findEmbeds('行内 ![[资料/客户.csv]] 文字\n![[资料/项目.docx]]\n![[资料/销量.xlsx]]');
		const rendered: RenderedLink[] = [
			{ link: '资料/客户.csv', embed: false },
			{ link: '资料/项目.docx', embed: true },
		];
		expect(pairEmbeds(found, rendered).map((item) => item.node)).toEqual([null, 1, null]);
	});

	it('does not pair a link with an embed of another file that happens to share a name partly', () => {
		const found = findEmbeds('![[资料/客户.csv]]');
		expect(pairEmbeds(found, [{ link: '资料/客户旧.csv', embed: false }])[0]!.node).toBeNull();
	});

	it('pairs by the file both lead to when the host writes the address differently from the note', () => {
		// The note writes the link from its own folder; the host writes where its lookup took it.
		const found = findEmbeds('![文本](../资料/中文.txt)\n![[资料/客户.csv]]');
		const rendered: RenderedLink[] = [
			{ link: '资料/客户.csv', embed: true, path: '资料/客户.csv' },
			{ link: '资料/中文.txt', embed: true, path: '资料/中文.txt' },
		];
		// By text alone the first embed would find nothing, and the nodes are not in the note's order.
		expect(pairEmbeds(found, rendered).map((item) => item.node)).toEqual([null, 0]);
		expect(pairEmbeds(found, rendered, ['资料/中文.txt', '资料/客户.csv']).map((item) => item.node)).toEqual([1, 0]);
		// A node that leads nowhere is paired by its link text, never by a path.
		expect(pairEmbeds(found, [{ link: 'x', embed: true, path: '资料/中文.txt' }, { link: '资料/客户.csv', embed: true, path: null }], ['资料/中文.txt', null]).map((item) => item.node)).toEqual([0, 1]);
	});

	it('lets the host split the link the way it does, when asked', () => {
		const found = findEmbeds('![[资料/合同.pdf#page=2]]', (text) => ({ path: text.slice(0, 5), subpath: text.slice(5) }));
		expect(found[0]!.request).toMatchObject({ link: '资料/合同', subpath: '.pdf#page=2' });
	});
});
