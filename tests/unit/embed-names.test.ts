import { describe, expect, it } from 'vitest';
import { filesNamed, indexNames } from '../../src/embeds/name-index';

/** The vault of the chapter 12 test note: one name is shared by two folders, as its sample folder has it. */
const vault = indexNames([
	{ path: '笔记/验收.md', name: '验收.md' },
	{ path: '资料/中文.txt', name: '中文.txt' },
	{ path: '重复/中文.txt', name: '中文.txt' },
	{ path: '资料/客户.csv', name: '客户.csv' },
	{ path: '资料/项目.docx', name: '项目.docx' },
	{ path: '资料/子/交互.html', name: '交互.html' },
	{ path: '.obsidian/app.json', name: 'app.json' },
]);

describe('files by name (E01)', () => {
	it('lists every file of a name, so a link between same-named files is seen as not unique', () => {
		expect(filesNamed(vault, '中文.txt')).toEqual(['资料/中文.txt', '重复/中文.txt']);
		expect(filesNamed(vault, '客户.csv')).toEqual(['资料/客户.csv']);
	});

	it('finds a name without its extension, and ignores case and blanks', () => {
		expect(filesNamed(vault, '项目')).toEqual(['资料/项目.docx']);
		expect(filesNamed(vault, ' 项目.DOCX ')).toEqual(['资料/项目.docx']);
		expect(filesNamed(vault, '不存在')).toEqual([]);
	});

	it('keeps a name that only looks like an extension whole', () => {
		// A dot-file's whole name would otherwise be cut away as an "extension".
		expect(filesNamed(indexNames([{ path: '.gitignore', name: '.gitignore' }]), '.gitignore')).toEqual(['.gitignore']);
	});
});
