import { describe, expect, it } from 'vitest';
import {
	classifyPath,
	parseMarkdownEmbed,
	parseSize,
	parseWikiEmbed,
	resolveRelativePath,
	resolveEmbed,
	resolveWikiTarget,
	splitLinktext,
	type LinkLookup,
} from '../../src/embeds/links';

/** A small vault with two files of the same name, as the sample note's vault has. */
const files = [
	'笔记/验收.md', '资料/中文.txt', '重复/中文.txt', '资料/客户.csv', '资料/项目.docx', '资料/演示.pptx', '资料/子/交互.html',
];
const name = (path: string) => path.slice(path.lastIndexOf('/') + 1);
const lookup: LinkLookup = {
	byPath: (path) => (files.includes(path) ? { path } : null),
	// Stands in for the host's resolver: a path as written, then next to the note, then by its name alone.
	firstLinkDest: (link, source) => {
		const exact = files.find((path) => path.toLowerCase() === link.toLowerCase());
		if (exact) return { path: exact };
		const folder = source.slice(0, source.lastIndexOf('/') + 1);
		const near = files.find((path) => path.toLowerCase() === (folder + link).toLowerCase());
		if (near) return { path: near };
		const named = files.find((path) => name(path).toLowerCase() === link.toLowerCase());
		return named ? { path: named } : null;
	},
	filesNamed: (wanted) => files.filter((path) => name(path) === wanted || name(path).replace(/\.[^.]+$/, '') === wanted.replace(/\.[^.]+$/, '')),
};

describe('embed links (E01)', () => {
	it('splits a link into its path and the part from the first #, kept as written', () => {
		expect(splitLinktext('资料/合同.pdf#page=2&height=400')).toEqual({ path: '资料/合同.pdf', subpath: '#page=2&height=400' });
		expect(splitLinktext('资料/销量.xlsx#汇总!A1')).toEqual({ path: '资料/销量.xlsx', subpath: '#汇总!A1' });
		expect(splitLinktext('资料/中文.txt')).toEqual({ path: '资料/中文.txt', subpath: '' });
		expect(splitLinktext('#只有小节')).toEqual({ path: '', subpath: '#只有小节' });
	});

	it('reads a size from an alias only when it is written as one', () => {
		expect(parseSize('640x360')).toEqual({ width: 640, height: 360 });
		expect(parseSize('640')).toEqual({ width: 640 });
		expect(parseSize('x360')).toEqual({ height: 360 });
		expect(parseSize('640x')).toEqual({ width: 640 });
		expect(parseSize(' 512 ')).toEqual({ width: 512 });
		expect(parseSize('交互演示')).toBeNull();
		expect(parseSize('640像素')).toBeNull();
		expect(parseSize('0x10')).toBeNull();
		expect(parseSize('x')).toBeNull();
	});

	it('reads a wiki embed: path, page reference, size or title', () => {
		expect(parseWikiEmbed('资料/演示.pptx|640x360')).toEqual({
			syntax: 'wiki', link: '资料/演示.pptx', subpath: '', size: { width: 640, height: 360 },
		});
		expect(parseWikiEmbed('资料/项目.docx')).toEqual({ syntax: 'wiki', link: '资料/项目.docx', subpath: '' });
		expect(parseWikiEmbed('资料/交互.html|交互演示')).toEqual({ syntax: 'wiki', link: '资料/交互.html', subpath: '', title: '交互演示' });
		expect(parseWikiEmbed('资料/合同.pdf#page=2&height=400')).toEqual({
			syntax: 'wiki', link: '资料/合同.pdf', subpath: '#page=2&height=400',
		});
		expect(parseWikiEmbed(' 资料/客户.csv ')).toEqual({ syntax: 'wiki', link: '资料/客户.csv', subpath: '' });
	});

	it('reads a standard Markdown embed and decodes its target exactly once', () => {
		expect(parseMarkdownEmbed('文本', '../资料/中文.txt')).toEqual({
			syntax: 'markdown', link: '../资料/中文.txt', subpath: '', title: '文本',
		});
		expect(parseMarkdownEmbed('', '资料/%E4%B8%AD%E6%96%87.txt')).toEqual({
			syntax: 'markdown', link: '资料/中文.txt', subpath: '',
		});
		expect(parseMarkdownEmbed('', '资料/a%2520b.txt')).toMatchObject({ link: '资料/a%20b.txt' });
		expect(parseMarkdownEmbed('', '资料/a%zz.txt')).toMatchObject({ link: '资料/a%zz.txt' });
		expect(parseMarkdownEmbed('', '资料/项目.docx#page=2')).toMatchObject({ link: '资料/项目.docx', subpath: '#page=2' });
		expect(parseMarkdownEmbed('640', '资料/项目.docx')).toEqual({
			syntax: 'markdown', link: '资料/项目.docx', subpath: '', size: { width: 640 },
		});
	});

	it('resolves a Markdown link from the note folder, from the vault root, and never outside the vault', () => {
		expect(resolveRelativePath('笔记/验收.md', '../资料/中文.txt')).toBe('资料/中文.txt');
		expect(resolveRelativePath('笔记/验收.md', '/资料/中文.txt')).toBe('资料/中文.txt');
		expect(resolveRelativePath('验收.md', '资料/中文.txt')).toBe('资料/中文.txt');
		expect(resolveRelativePath('笔记/验收.md', './资料/../资料/中文.txt')).toBe('笔记/资料/中文.txt');
		expect(resolveRelativePath('笔记/验收.md', '../../外面.txt')).toBeNull();
		expect(resolveRelativePath('笔记/验收.md', '.obsidian/app.json')).toBeNull();
	});

	it('finds a wiki link by its full path or when its name is unique, and never guesses between same-named files', () => {
		expect(resolveWikiTarget('资料/客户.csv', '笔记/验收.md', lookup)).toEqual({ state: 'ready', path: '资料/客户.csv' });
		// Only one file is called 客户.csv, so the short form is enough.
		expect(resolveWikiTarget('客户.csv', '笔记/验收.md', lookup)).toEqual({ state: 'ready', path: '资料/客户.csv' });
		// The name is not unique and the note did not write the folder: both are named, none is picked.
		expect(resolveWikiTarget('中文.txt', '笔记/验收.md', lookup)).toEqual({
			state: 'ambiguous', candidates: ['资料/中文.txt', '重复/中文.txt'],
		});
		expect(resolveWikiTarget('资料/中文.txt', '笔记/验收.md', lookup)).toEqual({ state: 'ready', path: '资料/中文.txt' });
		expect(resolveWikiTarget('不存在.docx', '笔记/验收.md', lookup)).toEqual({ state: 'missing' });
		// Without a name a link cannot be resolved; the note's own location is not a file to embed.
		expect(resolveWikiTarget('', '笔记/验收.md', lookup)).toEqual({ state: 'missing' });
	});

	it('takes only formats with an engine; Markdown, media and PDF stay with the host', () => {
		expect(classifyPath('资料/中文.txt')).toBe('format');
		expect(classifyPath('资料/示例.py')).toBe('format');
		expect(classifyPath('资料/项目.docx')).toBe('format');
		expect(classifyPath('资料/销量.xlsx')).toBe('format');
		expect(classifyPath('资料/演示.pptx')).toBe('format');
		expect(classifyPath('资料/客户.csv')).toBe('format');
		expect(classifyPath('资料/交互.html')).toBe('format');
		expect(classifyPath('资料/合同.pdf')).toBe('native');
		expect(classifyPath('笔记/验收.md')).toBe('native');
		expect(classifyPath('资料/照片.PNG')).toBe('native');
		expect(classifyPath('资料/录音.mp3')).toBe('native');
		expect(classifyPath('资料/影片.mp4')).toBe('native');
		expect(classifyPath('资料/未知.zzz')).toBe('unsupported');
	});

	it('follows an embed to what it shows, and says why when it shows nothing', () => {
		expect(resolveEmbed(parseWikiEmbed('资料/项目.docx|打开文档'), '笔记/验收.md', lookup)).toEqual({
			kind: 'show',
			target: { path: '资料/项目.docx', format: 'docx', title: '打开文档', size: {} },
		});
		expect(resolveEmbed(parseWikiEmbed('资料/演示.pptx|640x360'), '笔记/验收.md', lookup)).toMatchObject({
			kind: 'show',
			target: { path: '资料/演示.pptx', format: 'pptx', title: '演示.pptx', size: { width: 640, height: 360 } },
		});
		expect(resolveEmbed(parseWikiEmbed('资料/不存在.docx'), '笔记/验收.md', lookup)).toEqual({
			kind: 'missing',
			target: { path: '资料/不存在.docx', format: 'docx', title: '不存在.docx', size: {} },
		});
		expect(resolveEmbed(parseWikiEmbed('中文.txt'), '笔记/验收.md', lookup)).toEqual({
			kind: 'ambiguous', candidates: ['资料/中文.txt', '重复/中文.txt'],
		});
		// Markdown links resolve from the note's folder; one that leaves the vault is missing.
		expect(resolveEmbed(parseMarkdownEmbed('文本', '../资料/中文.txt'), '笔记/验收.md', lookup)).toMatchObject({
			kind: 'show', target: { path: '资料/中文.txt', format: 'text', title: '文本' },
		});
		expect(resolveEmbed(parseMarkdownEmbed('', '../../外面.txt'), '笔记/验收.md', lookup)).toMatchObject({
			kind: 'missing', target: { path: '../../外面.txt' },
		});
		// What the host shows itself, and what nobody can, is never taken over.
		expect(resolveEmbed(parseWikiEmbed('资料/合同.pdf#page=2'), '笔记/验收.md', lookup)).toEqual({ kind: 'native' });
		expect(resolveEmbed(parseWikiEmbed('资料/未知.zzz'), '笔记/验收.md', lookup)).toEqual({ kind: 'unsupported' });
	});
});
