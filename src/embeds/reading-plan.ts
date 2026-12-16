/**
 * Which embeds a piece of note text contains, and which rendered node stands
 * for each. Pure text work: the reading-mode adapter feeds it the section
 * text and the links it found in the rendered note.
 */
import { parseMarkdownEmbed, parseWikiEmbed, type EmbedRequest } from './links';

export type SourceEmbed = {
	request: EmbedRequest;
	/** The line the embed is on, counted from the first line of the text. */
	line: number;
	/** Where the embed starts and ends within that line. */
	start: number;
	end: number;
	/** Nothing else is on the line, apart from spaces. */
	ownLine: boolean;
};

/** A wiki link with an optional `!` in front; only the ones with it are embeds. */
const WIKI = /(!?)\[\[([^[\]\n]+?)\]\]/g;
/** A Markdown image whose target is anything but a title in angle brackets. */
const IMAGE = /!\[([^\]\n]*)\]\(([^)\s]+)(?:\s+"[^"\n]*")?\)/g;
const FENCE = /^ {0,3}(`{3,}|~{3,})/;
const INDENTED = /^(?: {4}|\t)/;

function blank(line: string): boolean {
	return line.trim() === '';
}

/** Whether each line is code: inside a fence, or indented as a block of code. */
function codeLines(lines: readonly string[]): boolean[] {
	const code = lines.map(() => false);
	let fence: string | null = null;
	let indented = false;
	for (const [index, line] of lines.entries()) {
		const mark = line.match(FENCE);
		if (fence) {
			code[index] = true;
			// The fence closes with the same character, at least as long, and nothing after it.
			if (mark && mark[1]![0] === fence[0] && mark[1]!.length >= fence.length && line.trim() === mark[1]) fence = null;
			continue;
		}
		if (mark) {
			fence = mark[1]!;
			code[index] = true;
			continue;
		}
		// Indented code cannot interrupt a paragraph: it starts after a blank line or more code.
		indented = INDENTED.test(line) && (index === 0 || blank(lines[index - 1]!) || indented);
		code[index] = indented;
	}
	return code;
}

/** Replaces what is between backticks with spaces, so nothing inside is taken for syntax. */
function maskInlineCode(line: string): string {
	return line.replace(/(`+)[^`]*?\1/g, (span) => span.replace(/[^\n]/g, ' '));
}

const commentMarks = (text: string): number => text.split('%%').length - 1;

/**
 * Whether an embed sits inside a `%%` comment, which the host hides. A
 * comment runs from one marker to the next, over as many lines as it takes.
 */
function insideComment(lines: readonly string[], index: number, start: number): boolean {
	let marks = 0;
	for (let number = 0; number < index; number++) marks += commentMarks(lines[number]!);
	marks += commentMarks(lines[index]!.slice(0, start));
	return marks % 2 === 1;
}

function escaped(line: string, at: number): boolean {
	let backslashes = 0;
	for (let index = at - 1; index >= 0 && line[index] === '\\'; index--) backslashes++;
	return backslashes % 2 === 1;
}

/** Every embed in the text, in reading order: `![[…]]` and `![…](…)`, outside code and not escaped. */
export function findEmbeds(text: string, split?: (text: string) => { path: string; subpath: string }): SourceEmbed[] {
	const lines = text.split('\n');
	const code = codeLines(lines);
	const found: SourceEmbed[] = [];
	for (const [index, raw] of lines.entries()) {
		if (code[index]) continue;
		const line = maskInlineCode(raw);
		const seen: Array<{ request: EmbedRequest; start: number; end: number }> = [];
		for (const match of line.matchAll(WIKI)) {
			const start = match.index ?? 0;
			// A plain link is not an embed; a backslash before the `!` takes the meaning away.
			if (match[1] !== '!' || escaped(line, start) || insideComment(lines, index, start)) continue;
			seen.push({ request: parseWikiEmbed(match[2] ?? '', split), start, end: start + match[0].length });
		}
		for (const match of line.matchAll(IMAGE)) {
			const start = match.index ?? 0;
			if (escaped(line, start) || insideComment(lines, index, start)) continue;
			seen.push({ request: parseMarkdownEmbed(match[1] ?? '', match[2] ?? '', split), start, end: start + match[0].length });
		}
		seen.sort((a, b) => a.start - b.start);
		let rest = line;
		for (const item of seen.reverse()) rest = rest.slice(0, item.start) + rest.slice(item.end);
		for (const item of seen.reverse()) {
			found.push({ ...item, line: index, ownLine: blank(rest) });
		}
	}
	return found;
}

/** What the host drew for a link in the rendered note. */
export type RenderedLink = {
	/** The link as the host wrote it, decoded once. */
	link: string;
	/** The host drew it as an embed; false when it only drew an internal link. */
	embed: boolean;
	/** The vault file the host's lookup takes this link to, or null when it takes it to none. */
	path?: string | null;
	/** The name the host shows the node by, as `alt` or `aria-label`, when it gives one. */
	label?: string;
	/** False when other text or elements share the node's paragraph-like block; an embed with a line of its own is not drawn there. */
	alone?: boolean;
};

/** Where an embed of the text and a node of the note come together. */
export type EmbedPlan = { source: SourceEmbed; node: number | null };

/** Two links name the same target when they are equal, or when the shorter one is the other's file name. */
function sameLink(a: string, b: string): boolean {
	const left = a.trim().toLowerCase();
	const right = b.trim().toLowerCase();
	if (left === right) return true;
	return [left, right].some((short) => !short.includes('/') && [left, right].some((full) => full.endsWith(`/${short}`)));
}

/** What a node drawn for an embed shows that it is the same embed as one of the text: 0 when it cannot be. */
function agreement(source: SourceEmbed, path: string | null, node: RenderedLink): number {
	if (node.alone === false && source.ownLine) return 0;
	const link = source.request.link.trim().toLowerCase();
	const names = [(source.request.title ?? link).trim().toLowerCase(), link, link.slice(link.lastIndexOf('/') + 1)];
	const label = node.label?.trim().toLowerCase();
	// A name the host shows that is not the note's own says this node is another embed's.
	const named = label ? (names.includes(label) ? 1 : -1) : 0;
	if (path !== null && node.path && node.path.toLowerCase() === path.toLowerCase()) return 2 + named;
	if (path === null || !node.path) return (sameLink(node.link, source.request.link) ? 1 : 0) + named;
	return 0;
}

/**
 * Pairs each embed of the text with the node the host rendered for it.
 *
 * Two things agree when the host's lookup takes both to one vault path, or,
 * failing that, when their link texts agree; a name the host shows the node
 * by counts for the pairing when it is the note's own title, and against it
 * when it is not. An embed with a line of its own only takes a node that has
 * its paragraph to itself. The pairs that agree most are made first, so a
 * node is never taken from the embed it was drawn for by another embed of the
 * same file. A plain link is taken only for an embed that has a line of its
 * own, because some versions of the host draw nothing but a link for a file
 * it cannot show. An embed with no node gets null and is left as it is.
 *
 * `paths` holds, for each embed of the text, the vault path its own link was
 * resolved to, or null when it was not.
 */
export function pairEmbeds(
	sources: readonly SourceEmbed[],
	rendered: readonly RenderedLink[],
	paths: readonly (string | null)[] = [],
): EmbedPlan[] {
	const plan: EmbedPlan[] = sources.map((source) => ({ source, node: null }));
	const taken = new Set<number>();
	// Embed nodes first; plain links only for what is left.
	for (const embed of [true, false]) {
		const pairs: Array<{ score: number; source: number; node: number }> = [];
		sources.forEach((source, index) => {
			if (plan[index]!.node !== null || (!embed && !source.ownLine)) return;
			rendered.forEach((node, at) => {
				if (taken.has(at) || node.embed !== embed) return;
				const score = agreement(source, paths[index] ?? null, node);
				if (score > 0) pairs.push({ score, source: index, node: at });
			});
		});
		// The strongest agreement is paired first; equals go in the order of the note.
		pairs.sort((a, b) => b.score - a.score || a.source - b.source || a.node - b.node);
		for (const pair of pairs) {
			if (plan[pair.source]!.node !== null || taken.has(pair.node)) continue;
			plan[pair.source]!.node = pair.node;
			taken.add(pair.node);
		}
	}
	return plan;
}
