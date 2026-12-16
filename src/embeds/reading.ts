/**
 * Reading mode. By the time this runs the host has already drawn the note. It
 * finds the nodes the host drew for embeds of files this plugin shows, checks
 * each against the note's own text, and stands a read-only container in its
 * place. A node is only taken when the match is beyond doubt; anything else
 * stays exactly as the host drew it.
 *
 * The selectors for what the host draws live in this file and nowhere else.
 * They are an interface detail of the host, and the tests cover them with the
 * shapes the host is known to produce.
 */
import { element } from '../core/dom';
import type { EmbedPlace } from './manager';
import { parseWikiEmbed, type EmbedRequest, type EmbedResolution, type EmbedTarget } from './links';
import { findEmbeds, pairEmbeds, type SourceEmbed } from './reading-plan';

/**
 * What the host says about a rendered section: its text, and the line it starts and ends on, counted from 0 as
 * the host counts. Some versions of the host hand the text of the whole note with the lines of the section;
 * `sectionText` gives the lines that are the section's own.
 */
export type SectionInfo = { text: string; lineStart: number; lineEnd: number };

/** The lines a section stands for, out of what the host said about it. */
export function sectionText(given: SectionInfo): string {
	const lines = given.text.split('\n');
	const count = given.lineEnd - given.lineStart + 1;
	if (lines.length <= count) return given.text;
	return lines.slice(Math.max(0, given.lineStart), Math.max(0, given.lineStart) + count).join('\n');
}

/** What the host's own lookup takes a link as written to: a vault path, or null. */
export type PathOf = (link: string) => string | null;

export type SectionEnv = {
	sourcePath: string;
	/** Follows an embed's link from the note it is in. */
	resolve(request: EmbedRequest): EmbedResolution;
	/** The lines of the note a rendered element stands for; null when the host does not say. */
	section(el: HTMLElement): SectionInfo | null;
	/** The vault file a link as the host wrote it leads to. */
	pathOf: PathOf;
	/** Splits a link into its path and the part from the first `#` on, the way the host does. */
	split?: (text: string) => { path: string; subpath: string };
	/** Makes the embedding and starts watching it; the signal's abort ends it. */
	create(options: { target: EmbedTarget; place: EmbedPlace | null; signal: AbortSignal; doc: Document }): HTMLElement;
	/** What shows this rendering of the note; it keeps two renderings from sharing an embedding. */
	surface: object | string;
	/** An embed could not be matched to what the host drew; the note stays as drawn. */
	problem(reason: string, line: number): void;
};

export type SectionHandle = {
	/** How many embeds of this section this plugin could take, shown now or waiting for their file. */
	readonly embeds: number;
	/** How many embeddings this section shows now. */
	readonly shown: number;
	/** Follows the links of the embeds that show nothing yet, as after a file appeared or was renamed. */
	refresh(): void;
	/** The first embedding this section stands in the host's nodes, for as long as it stands there. */
	readonly container: HTMLElement | null;
	/** Takes the embeddings out and gives the host its nodes back. */
	dispose(): void;
};

/**
 * What the host draws an embed as; the address is in `src` or in the link inside. The editor extension
 * knows it too, to tell the host's name card for a line of the editor from any other widget.
 */
export const EMBED_NODE = '.internal-embed';
/** What the host draws a link to a vault file as. */
const LINK_NODE = 'a.internal-link, a[data-href]';
/** An embed node holding one of these shows a format of its own, or another plugin's work. */
const ALREADY_DRAWN = 'img, video, audio, iframe, canvas, svg, object, embed, picture, table, hr';
/** Text the host keeps as code. */
const CODE = 'pre, code';
/** The editor's content in live preview, around its lines and the widgets it draws for them. */
const EDITOR_CONTENT = '.cm-content';
/** An inline embedding hangs below the paragraph-like block its link is written in. */
const LINE_BLOCK = new Set(['P', 'LI', 'TD', 'TH', 'H1', 'H2', 'H3', 'H4', 'H5', 'H6', 'DD', 'DT', 'FIGCAPTION', 'BLOCKQUOTE', 'DIV']);
/** The top-level blocks a section is made of. */
const TOP_BLOCK = new Set([...LINE_BLOCK, 'UL', 'OL', 'TABLE', 'PRE', 'SECTION', 'FIGURE', 'ARTICLE', 'ASIDE', 'DETAILS']);
/** A text node, as `nodeType` numbers it in every window. */
const TEXT = 3;
/** An element, as `nodeType` numbers it in every window. */
const ELEMENT = 1;

/** Marks a host node this plugin has put an embedding in place of; the value says which section owns it. */
export const OWNED = 'data-anyview-embed-owned';
/** Marks an embedding the reading path stood in place of a host node, so the editor extension leaves that range to it. */
export const TAKEN = 'data-anyview-embed-taken';
/** Hides a host node while an embedding stands in its place. */
const ORIGINAL = 'anyview-embed-original';
/** Takes the look of a host widget an embedding stands inside, so the embedding alone is seen. */
const BARE = 'anyview-embed-in-card';

/**
 * What happens inside an embedding that stands in one of the editor's widgets is its own: a pointer or a key
 * that reached the editor would be taken as meant for the note.
 */
const OWN_EVENTS = 'pointerdown mousedown mouseup dblclick contextmenu keydown keyup'.split(' ');

/**
 * Keeps the events of an embedding from leaving it while it stands in the editor. A pointer or a key that
 * reached the editor would be taken as meant for the note; a click would be taken as one on the widget's
 * line, which sends the cursor there and unfolds the widget; and inside the host's card for an embed it
 * would mean to the host that the file is to be opened, and the note's tab would give way to it. A widget
 * of the editor is made before it stands in the editor, so for the others it is looked at as each event
 * comes.
 */
function keepOwn(container: HTMLElement, inside: boolean): void {
	for (const type of [...OWN_EVENTS, 'click']) {
		container.addEventListener(type, (event) => {
			if (inside || container.closest(EDITOR_CONTENT) !== null) event.stopPropagation();
		});
	}
}

type Candidate = { node: HTMLElement; link: string; path: string | null; embed: boolean; label: string; alone: boolean | undefined };
type Taken = {
	container: HTMLElement;
	/** Host nodes hidden while the embedding stands in their place. */
	hidden: HTMLElement[];
	/** Host widgets an embedding stands inside, whose own padding and background go while it does. */
	bare: HTMLElement[];
	/** Host nodes left in view but marked as this embedding's, so no later pass takes them again. */
	marked: HTMLElement[];
	end: AbortController;
};
type Item = {
	source: SourceEmbed;
	/** The syntax as the note wrote it, when the note's text is known. */
	raw: string;
	/** The node the host drew for the embed, or null when none was recognised. */
	node: HTMLElement | null;
	/** A block of the section holding nothing but this embed's own text or nothing at all. */
	bare: HTMLElement | null;
	/** Nothing but spaces is around the node on its own line. */
	alone: boolean;
	/** The node's line is all the block holds: the embedding may take the block's place. */
	whole: boolean;
	resolution: EmbedResolution;
	taken: Taken | null;
	note: HTMLElement | null;
};

let sections = 0;

function decoded(text: string): string {
	try {
		return decodeURIComponent(text);
	} catch {
		// Not percent-encoding: the address is taken as written.
		return text;
	}
}

/** The address a host node carries: an embed's `src`, or the link inside it, or a link's own target. */
function addressOf(node: HTMLElement, embed: boolean): string {
	const inner = node.querySelector<HTMLElement>('a[data-href], a[href]');
	const first = (...values: Array<string | null>): string => values.find((value) => value && value.trim()) ?? '';
	const written = embed
		? first(node.getAttribute('src'), inner?.getAttribute('data-href') ?? null, inner?.getAttribute('href') ?? null, node.getAttribute('alt'), node.getAttribute('aria-label'))
		: first(node.getAttribute('data-href'), node.getAttribute('href'));
	return decoded(written).trim();
}

/** Whether a node is, or is inside, something the host keeps as code within the rendered part. */
function insideCode(node: HTMLElement, root: HTMLElement): boolean {
	const code = node.closest(CODE);
	return code !== null && (code === root || root.contains(code));
}

/** Every embed node and internal link of a rendered part, in the order the note has them. */
function collect(root: HTMLElement, env: SectionEnv): Candidate[] {
	if (root.matches(CODE)) return [];
	const wanted = `${EMBED_NODE}, ${LINK_NODE}`;
	const nodes: HTMLElement[] = [];
	if (root.matches(wanted)) nodes.push(root);
	nodes.push(...Array.from(root.querySelectorAll<HTMLElement>(wanted)));
	const found: Candidate[] = [];
	for (const node of nodes) {
		if (insideCode(node, root)) continue;
		// A node already replaced belongs to another section, or to this one from an earlier pass; so does
		// anything inside a node that pass took.
		if (node.hasAttribute(OWNED) || node.parentElement?.closest(`[${OWNED}]`)) continue;
		const embed = node.matches(EMBED_NODE);
		if (embed) {
			// A format the host draws itself, or a node another plugin filled, is not this plugin's to take. The
			// little icon of the name card the host draws for a file it cannot show is no drawing of the file.
			const drawn = Array.from(node.querySelectorAll(ALREADY_DRAWN)).some((one) => one.closest('.file-embed-icon') === null);
			if (drawn) continue;
		} else {
			// A link inside an embed node is that embed's address, not a link of its own.
			const holder = node.closest(EMBED_NODE);
			if (holder && (holder === root || root.contains(holder))) continue;
			if (node.classList.contains('external-link')) continue;
		}
		const link = addressOf(node, embed);
		if (!link) continue;
		// An embed node the host shows a name for, and whether a line of the note is its own.
		const held = embed ? around(node, lineBlockOf(node)) : null;
		found.push({
			node,
			link,
			path: env.pathOf(link),
			embed,
			label: embed ? node.getAttribute('alt') || node.getAttribute('aria-label') || '' : '',
			alone: held ? aloneIn(held.line) : undefined,
		});
	}
	return found;
}

/** The paragraph-like block an inline node is written in. */
function lineBlockOf(node: HTMLElement): HTMLElement {
	for (let at: HTMLElement | null = node; at && at.tagName !== 'BODY'; at = at.parentElement) {
		if (LINE_BLOCK.has(at.tagName)) return at;
	}
	return node;
}

/** What is somewhere around a node: text, and how many other elements. */
type Around = { text: string; others: number };

const isBreak = (node: Node): boolean => node.nodeType === ELEMENT && (node as Element).tagName === 'BR';

/**
 * What a block holds around a node, on the node's own line and on the block's other lines. The host draws
 * consecutive lines of a note as one paragraph and breaks them with `<br>`: a line of the note ends at a
 * `<br>`, and two embeds written on consecutive lines are each alone on a line of their own, though they
 * share the paragraph. Line breaks themselves are not content.
 */
function around(node: HTMLElement, block: HTMLElement): { line: Around; rest: Around } {
	const line: Around = { text: '', others: 0 };
	const rest: Around = { text: '', others: 0 };
	const visit = (at: Node, found: Around): void => {
		if (at.nodeType === TEXT) {
			found.text += at.textContent ?? '';
			return;
		}
		if (at.nodeType !== ELEMENT || isBreak(at)) return;
		if ((at as Element).hasAttribute(OWNED)) return;
		found.others++;
		for (const child of Array.from(at.childNodes)) visit(child, found);
	};
	const sides = (from: Node | null, step: 'previousSibling' | 'nextSibling'): void => {
		// Up to the break that ends the node's line is the line; past it is another line of the block.
		let at = from;
		for (; at && !isBreak(at); at = at[step]) visit(at, line);
		for (; at; at = at[step]) visit(at, rest);
	};
	let inner: Node = node;
	// A node that is its own block — the host's widget for a line — has a line to itself.
	for (let parent: Node | null = node === block ? null : node.parentNode; parent; parent = parent.parentNode) {
		sides(inner.previousSibling, 'previousSibling');
		sides(inner.nextSibling, 'nextSibling');
		if (parent === block) break;
		inner = parent;
	}
	return { line, rest };
}

const aloneIn = ({ text, others }: Around): boolean => text.trim() === '' && others === 0;

/** The element nodes of a list that may also hold text. */
const elements = (nodes: ArrayLike<Node>): HTMLElement[] =>
	Array.from(nodes).filter((node) => node.nodeType === ELEMENT) as HTMLElement[];

/**
 * Takes over the embeds of one rendered part of a note. It may be called more
 * than once for the same nodes, or for a part inside another part: nodes
 * already taken are left alone, so a place never gets two embeddings.
 */
export function takeSection(root: HTMLElement, env: SectionEnv): SectionHandle {
	const token = `anyview-${++sections}`;
	const doc = root.ownerDocument;
	const given = env.section(root);
	const info = given && given.text.trim() !== '' ? { ...given, text: sectionText(given) } : null;
	const candidates = collect(root, env);
	const lineOf = (source: SourceEmbed): number => (info ? info.lineStart + source.line + 1 : 0);

	// With the note's text, the embeds come from it and are paired with the nodes. Without it, only a
	// node that says itself it is an embed is trusted, and a plain link is never taken.
	const sources: SourceEmbed[] = info
		? findEmbeds(info.text, env.split)
		: candidates
				.filter((candidate) => candidate.embed)
				.map((candidate) => {
					const held = around(candidate.node, lineBlockOf(candidate.node));
					return {
						request: parseWikiEmbed(candidate.link, env.split),
						line: 0,
						start: 0,
						end: 0,
						ownLine: aloneIn(held.line),
					};
				});
	const links = info ? candidates : candidates.filter((candidate) => candidate.embed);
	const resolutions = sources.map((source) => env.resolve(source.request));
	const plans = pairEmbeds(
		sources,
		links.map((link) => ({ link: link.link, embed: link.embed, path: link.path, label: link.label, alone: link.alone })),
		resolutions.map((resolution) => (resolution.kind === 'show' ? resolution.target.path : null)),
	);
	const items: Item[] = plans.map((item, index) => {
		const candidate = item.node === null ? null : (links[item.node] ?? null);
		const held = candidate ? around(candidate.node, lineBlockOf(candidate.node)) : null;
		return {
			source: item.source,
			raw: info ? (info.text.split('\n')[item.source.line] ?? '').slice(item.source.start, item.source.end) : '',
			node: candidate?.node ?? null,
			bare: null,
			alone: held !== null && aloneIn(held.line),
			whole: held !== null && aloneIn(held.line) && aloneIn(held.rest),
			resolution: resolutions[index]!,
			taken: null,
			note: null,
		};
	});

	// An embed with a line of its own that the host drew no recognisable node for: a block holding exactly
	// its own text, or nothing at all, is the one the host made for that line. Anything less clear is left.
	const tops = elements(root.children).filter((child) => TOP_BLOCK.has(child.tagName));
	const blocks = tops.length > 0 ? tops : TOP_BLOCK.has(root.tagName) ? [root] : [];
	const used = new Set<HTMLElement>();
	const single = info !== null && info.lineStart === info.lineEnd && items.length === 1;
	for (const item of items) {
		if (item.node || !item.source.ownLine) continue;
		const title = item.source.request.title;
		const text = (block: HTMLElement): string => (block.textContent ?? '').trim();
		const block = blocks.find((at) => {
			if (used.has(at) || candidates.some((candidate) => at === candidate.node || at.contains(candidate.node))) return false;
			const held = text(at);
			if (held === '') return single;
			return (item.raw !== '' && held === item.raw) || held === item.source.request.link || (title !== undefined && held === title);
		});
		if (block) {
			used.add(block);
			item.bare = block;
		} else env.problem('unmatched-own-line', lineOf(item.source));
	}

	// Whether the host drew this part inside an editor's own widget, where the editor owns the level above.
	const surface = env.surface as HTMLElement | string;
	const inEditor = typeof surface === 'object' && surface !== null && typeof surface.contains === 'function' && surface.contains(root);

	/** Where the embedding goes, which nodes it hides, which it only marks as its own, and which node the host's renderer keeps track of. */
	const placement = (item: Item): { insert: (el: HTMLElement) => void; hidden: HTMLElement[]; marked: HTMLElement[]; bare?: HTMLElement[]; /** It goes inside a node the host made clickable for the file. */ inside?: boolean; anchor: HTMLElement } | null => {
		if (item.bare) {
			const bare = item.bare;
			const holdsText = (bare.textContent ?? '').trim() !== '';
			return {
				insert: (el) => bare.before(el),
				hidden: holdsText ? [bare] : [],
				marked: [bare],
				anchor: bare,
			};
		}
		const node = item.node;
		if (!node) {
			if (!item.source.ownLine) env.problem('unmatched-inline', lineOf(item.source));
			return null;
		}
		const block = lineBlockOf(node);
		if (item.source.ownLine) {
			// The host's own widget for the line, standing at the editor's level: the embedding goes inside it, in
			// place of what it shows, so that the editor keeps the one block it measures.
			if (inEditor && node.parentElement === surface) {
				const shown = elements(node.childNodes);
				return { insert: (el) => node.appendChild(el), hidden: shown, marked: [node], bare: [node], inside: true, anchor: node };
			}
			// Alone in its paragraph, the embedding takes the paragraph's place; on a line the paragraph shares
			// with other lines, or inside an editor's own widget, it takes the node's place. A line break after
			// the node goes with it: what follows the embedding starts on a line of its own anyway.
			const after: HTMLElement[] = [];
			if (item.alone) {
				let next = node.nextSibling;
				while (next && next.nodeType === TEXT && (next.textContent ?? '').trim() === '') next = next.nextSibling;
				if (next && isBreak(next)) after.push(next as HTMLElement);
			}
			if (!inEditor && item.alone && item.whole && block !== node) {
				return { insert: (el) => block.before(el), hidden: [block], marked: [], anchor: block };
			}
			return { insert: (el) => node.before(el), hidden: [node, ...after], marked: [], anchor: node };
		}
		// An inline embed leaves the host's link where it is and hangs the display below the line,
		// after any display hung there for an earlier embed of the same line.
		const after = hanging.get(block) ?? block;
		return {
			insert: (el) => {
				if (after.tagName === 'TD' || after.tagName === 'TH') after.appendChild(el);
				else after.after(el);
				hanging.set(block, el);
			},
			hidden: [],
			marked: [node],
			anchor: node,
		};
	};
	const hanging = new Map<HTMLElement, HTMLElement>();

	/** Gives the host its nodes back; only the ones this section owns are touched. */
	const restore = (item: Item): void => {
		const taken = item.taken;
		if (!taken) return;
		item.taken = null;
		for (const node of taken.hidden) {
			if (node.getAttribute(OWNED) !== token) continue;
			node.removeAttribute(OWNED);
			node.classList.remove(ORIGINAL);
		}
		for (const node of taken.marked) {
			if (node.getAttribute(OWNED) === token) node.removeAttribute(OWNED);
		}
		for (const node of taken.bare) node.classList.remove(BARE);
		taken.end.abort();
		taken.container.remove();
	};

	const take = (item: Item): boolean => {
		const resolution = item.resolution;
		if (resolution.kind !== 'show' && resolution.kind !== 'missing') return false;
		const where = placement(item);
		if (!where) return false;
		const end = new AbortController();
		const place = info
			? { surface: env.surface, source: env.sourcePath, fromLine: lineOf(item.source), toLine: lineOf(item.source), column: item.source.start }
			: null;
		const container = env.create({ target: resolution.target, place, signal: end.signal, doc });
		container.setAttribute(TAKEN, '');
		// The embedding is announced by the name the host gave the node it stands in for.
		container.setAttribute('aria-label', accessibleName(item.node ?? where.anchor, resolution.target.title));
	// In one of the editor's widgets, what happens in the embedding is not the editor's, nor the host node's.
	keepOwn(container, where.inside === true);
	where.insert(container);
		for (const node of where.hidden) {
			node.classList.add(ORIGINAL);
			node.setAttribute(OWNED, token);
		}
		// A node left in view is marked all the same, so a later pass over the same nodes takes nothing again.
		for (const node of where.marked) node.setAttribute(OWNED, token);
		for (const node of where.bare ?? []) node.classList.add(BARE);
		item.taken = { container, hidden: where.hidden, bare: where.bare ?? [], marked: where.marked, end };
		return true;
	};

	/** Says why an embed shows nothing, beside the node the host drew for it. */
	const explain = (item: Item): void => {
		if (item.note || !item.node || item.resolution.kind !== 'ambiguous') return;
		const note = element(doc, 'div', { cls: 'anyview-embed-note' });
		note.textContent = `AnyView：有多个同名文件，未嵌入。请在链接里写明所在文件夹：${item.resolution.candidates.join('、')}`;
		item.node.after(note);
		item.note = note;
	};

	/** Follows the links again: what became showable is taken, what stopped being so is given back. */
	const follow = (): void => {
		for (const item of items) {
			item.resolution = env.resolve(item.source.request);
			if (item.resolution.kind === 'show' || item.resolution.kind === 'missing') {
				if (item.note) {
					item.note.remove();
					item.note = null;
				}
				if (!item.taken) take(item);
			} else if (item.taken) {
				restore(item);
			} else {
				explain(item);
			}
		}
	};
	follow();

	return {
		get embeds() {
			return items.length;
		},
		get shown() {
			return items.filter((item) => item.taken).length;
		},
		refresh: follow,
		get container(): HTMLElement | null {
			return items.find((item) => item.taken)?.taken?.container ?? null;
		},
		dispose() {
			for (const item of items) {
				restore(item);
				item.note?.remove();
				item.note = null;
			}
		},
	};
}

/** What assistive technology called the host's node, falling back to the file's title. */
function accessibleName(node: HTMLElement, fallback: string): string {
	const name = node.getAttribute('aria-label') || node.getAttribute('alt') || node.getAttribute('title') || (node.textContent ?? '').trim();
	return name || fallback;
}
