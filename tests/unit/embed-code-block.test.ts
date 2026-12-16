import { describe, expect, it } from 'vitest';
import { codeBlockOutcome, codeBlockRequest } from '../../src/embeds/code-block';
import { resolveEmbed, type EmbedResolution, type LinkLookup } from '../../src/embeds/links';

/** The vault of the chapter 12 test note: one name is shared by two folders, as its sample folder has it. */
const files = ['笔记/验收.md', '资料/中文.txt', '重复/中文.txt', '资料/客户.csv', '资料/项目.docx', '资料/合同.pdf'];
const name = (path: string) => path.slice(path.lastIndexOf('/') + 1);
const lookup: LinkLookup = {
	byPath: (path) => (files.includes(path) ? { path } : null),
	firstLinkDest: (link) => {
		const exact = files.find((path) => path.toLowerCase() === link.toLowerCase());
		if (exact) return { path: exact };
		const named = files.find((path) => name(path).toLowerCase() === link.toLowerCase());
		return named ? { path: named } : null;
	},
	filesNamed: (wanted) => files.filter((path) => name(path).toLowerCase() === wanted.toLowerCase()),
};
const NOTE = '笔记/验收.md';

/** What a block with this one line comes to. */
function outcome(line: string): ReturnType<typeof codeBlockOutcome> {
	const request = codeBlockRequest(line);
	if (typeof request === 'string') throw new Error(request);
	return codeBlockOutcome(resolveEmbed(request, NOTE, lookup));
}

describe('the anyview code block (E03)', () => {
	it('reads one line with a path, blank lines around it left out', () => {
		expect(codeBlockRequest('\n  资料/客户.csv  \n\n')).toEqual({ syntax: 'wiki', link: '资料/客户.csv', subpath: '' });
		expect(codeBlockRequest('资料/销量.xlsx#汇总!A1')).toEqual({ syntax: 'wiki', link: '资料/销量.xlsx', subpath: '#汇总!A1' });
	});

	it('says so when the block has no line or more than one, and draws nothing', () => {
		expect(codeBlockRequest('')).toBe('AnyView：代码块里只能写一行库内文件的路径。');
		expect(codeBlockRequest(' \n资料/客户.csv\n资料/项目.docx\n')).toBe('AnyView：代码块里只能写一行库内文件的路径。');
	});

	it('shows a file that has an engine through the read-only embedding', () => {
		expect(outcome('资料/客户.csv')).toEqual({ kind: 'show', target: { path: '资料/客户.csv', format: 'csv', title: '客户.csv', size: {} } });
	});

	it('leaves a missing file to the embedding, which waits for it in its place', () => {
		expect(outcome('资料/后来才有.txt')).toEqual({ kind: 'show', target: { path: '资料/后来才有.txt', format: 'text', title: '后来才有.txt', size: {} } });
	});

	it("says why a file is not shown instead of showing something else: the host's own formats, files without an engine, and a name that is not unique", () => {
		expect(outcome('笔记/验收.md')).toEqual({ kind: 'say', message: 'AnyView：这种文件由 Obsidian 自己显示，请用普通的嵌入语法。' });
		// PDF reading and page links are the host's own; the block sends the note back to the embed syntax.
		expect(outcome('资料/合同.pdf#page=2')).toEqual({ kind: 'say', message: 'AnyView：这种文件由 Obsidian 自己显示，请用普通的嵌入语法。' });
		expect(outcome('资料/照片.PNG')).toEqual({ kind: 'say', message: 'AnyView：这种文件由 Obsidian 自己显示，请用普通的嵌入语法。' });
		expect(outcome('资料/归档.zip')).toEqual({ kind: 'say', message: 'AnyView：没有能显示这种文件的本地引擎，或该格式已在设置中关闭。' });
		expect(outcome('中文.txt')).toEqual({ kind: 'say', message: 'AnyView：有多个同名文件，请写明所在文件夹：资料/中文.txt、重复/中文.txt' });
		// Written with its folder, the name is unique and the file is shown.
		expect(outcome('资料/中文.txt')).toMatchObject({ kind: 'show', target: { path: '资料/中文.txt' } });
	});

	it('names every same-named file, in the order the vault lists them', () => {
		const ambiguous: EmbedResolution = { kind: 'ambiguous', candidates: ['甲/报表.xlsx', '乙/报表.xlsx', '丙/报表.xlsx'] };
		expect(codeBlockOutcome(ambiguous)).toEqual({ kind: 'say', message: 'AnyView：有多个同名文件，请写明所在文件夹：甲/报表.xlsx、乙/报表.xlsx、丙/报表.xlsx' });
	});
});
