import { describe, expect, it } from 'vitest';
import { sectionText } from '../../src/embeds/reading';
import { findEmbeds } from '../../src/embeds/reading-plan';

/** A note as chapter 12's test note is shaped: embeds of their own, a callout with one, and two consecutive lines. */
const NOTE = ['# 标题', '', '![[资料/中文.txt]]', '', '![[资料/客户.csv]]', '', '> [!note] 折叠块', '> ![[资料/中文.txt]]', '', '## 连续', '![[资料/中文.txt]]', '![[资料/客户.csv]]'].join('\n');

describe('the text of a rendered section (S07)', () => {
	it('is what the host said when that is the section itself', () => {
		expect(sectionText({ text: '![[资料/中文.txt]]\n![[资料/客户.csv]]', lineStart: 9, lineEnd: 10 })).toBe('![[资料/中文.txt]]\n![[资料/客户.csv]]');
		expect(sectionText({ text: '![[资料/客户.csv]]', lineStart: 4, lineEnd: 4 })).toBe('![[资料/客户.csv]]');
	});

	it('is cut out of the whole note when the host hands that with the lines of the section', () => {
		// The reading view of some versions of the host: every section is handed the note's text and its own lines.
		expect(sectionText({ text: NOTE, lineStart: 0, lineEnd: 0 })).toBe('# 标题');
		expect(sectionText({ text: NOTE, lineStart: 4, lineEnd: 4 })).toBe('![[资料/客户.csv]]');
		expect(sectionText({ text: NOTE, lineStart: 6, lineEnd: 7 })).toBe('> [!note] 折叠块\n> ![[资料/中文.txt]]');
		expect(sectionText({ text: NOTE, lineStart: 10, lineEnd: 11 })).toBe('![[资料/中文.txt]]\n![[资料/客户.csv]]');
	});

	it('leaves each embed of a section with the line and column it has in that section, so no two sections claim one place', () => {
		const places = (lineStart: number, lineEnd: number): string[] =>
			findEmbeds(sectionText({ text: NOTE, lineStart, lineEnd })).map((embed) => `${lineStart + embed.line + 1}:${embed.start}:${embed.ownLine ? 'own' : 'inline'}`);
		// Read from the whole note, as the adapter did before, the callout's embed is the first text embed of the note.
		expect(findEmbeds(NOTE).map((embed) => `${6 + embed.line + 1}:${embed.start}`)).toContain('9:0');
		// Read from its section, it is where the note has it: on the callout's second line, after the quote mark.
		expect(places(6, 7)).toEqual(['8:2:inline']);
		expect(places(2, 2)).toEqual(['3:0:own']);
		expect(places(4, 4)).toEqual(['5:0:own']);
		expect(places(10, 11)).toEqual(['11:0:own', '12:0:own']);
	});

	it('is nothing when the lines of the section are outside the whole note, and the text itself when it is shorter than the section', () => {
		expect(sectionText({ text: NOTE, lineStart: 30, lineEnd: 31 })).toBe('');
		expect(sectionText({ text: '', lineStart: 0, lineEnd: 2 })).toBe('');
		// Text with fewer lines than the section claims is not a whole note: it is taken for the section's own.
		expect(sectionText({ text: '![[资料/客户.csv]]', lineStart: 40, lineEnd: 41 })).toBe('![[资料/客户.csv]]');
	});
});
