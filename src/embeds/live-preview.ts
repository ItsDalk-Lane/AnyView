/**
 * Embeddings inside the editor's live preview. The editor keeps the note's
 * text as it is and draws widgets over ranges of it, so this is a CodeMirror
 * extension: a field that remembers where the embeds are, a field that turns
 * them into decorations, and a small plugin that asks for lines to be looked
 * at as they come into view.
 *
 * Nothing here dispatches inside an update or a measure cycle. A scan is asked
 * for from a measure call, and what it finds goes out right after that call,
 * as effects only: the note's text is never touched.
 */
import { Facet, RangeSetBuilder, StateEffect, StateField, type EditorState, type Extension, type Text } from '@codemirror/state';
import { EditorView, Decoration, WidgetType, ViewPlugin, type DecorationSet, type ViewUpdate } from '@codemirror/view';
import { ensureSyntaxTree, syntaxTree } from '@codemirror/language';
import type { SyntaxNode } from '@lezer/common';
import type { EmbedPlace } from './manager';
import type { EmbedRequest, EmbedResolution, EmbedTarget } from './links';
import { EMBED_NODE, TAKEN } from './reading';
import { findEmbeds } from './reading-plan';

/** What stands an embedding and can take it back. */
export type EmbedMount = {
	/** The embedding's own element, put into the host that was given. */
	el: HTMLElement;
	/** Ends the embedding for good. */
	end(): void;
	/** The embedding went to another line of the same note, as when a line was added above it. */
	move?(place: EmbedPlace): void;
};

/** What the editor side needs from the application to show embeddings in live preview. */
export type EmbedHost = {
	resolve(request: EmbedRequest, sourcePath: string): EmbedResolution;
	/** Puts the embedding for one place into `host`, and returns what ends it. */
	mount(options: { host: HTMLElement; target: EmbedTarget; place: EmbedPlace; sourcePath: string }): EmbedMount;
	/**
	 * The host drew its own card for a line that is one embed, and runs nothing
	 * of its renderer in it: stands the embedding inside the card, as the
	 * reading path stands one in a node of reading mode, and returns what ends
	 * it. Null when the card is not one the embedding can stand in; the card is
	 * left as drawn, and the editor draws nothing beside it.
	 */
	take?(options: {
		target: EmbedTarget;
		place: EmbedPlace;
		sourcePath: string;
		/** The line the card stands for, with its text. */
		line: { number: number; text: string };
		/** The host's card. */
		node: HTMLElement;
		/** An embedding stood for the same embed a moment ago, whose card went away: to be stood again as it was. */
		keep?: EmbedMount;
	}): EmbedMount | null;
	/** The note being edited; empty when the editor does not show a vault file. */
	sourcePath(state: EditorState): string;
	/** Whether live preview is showing; in source mode the note is shown as written. */
	livePreview(state: EditorState): boolean;
};

/** The application's answers. The fields below are one set for every editor, so they read the answers from the state. */
const embedHost = Facet.define<EmbedHost, EmbedHost>({ combine: (hosts) => hosts[0]! });

/** Asks for lines to be looked at, now that they are on screen or their syntax is parsed. */
const scan = StateEffect.define<{ fromLine: number; toLine: number }>();

/** Asks to follow every embed's link again, as after a file was added or renamed. */
export const refreshEmbeds = StateEffect.define<null>();

/** Says whether the host's own widget for a range already holds an embedding. */
const inspected = StateEffect.define<{ from: number; to: number; hostOwned: boolean }>();

/** One embed of the note, at the positions the editor works with. */
type Place = {
	/** Where the embed's syntax starts and ends. */
	from: number;
	to: number;
	line: number;
	lineFrom: number;
	lineTo: number;
	/** Nothing else is on the line, so the whole line is the embedding. */
	ownLine: boolean;
	request: EmbedRequest;
	resolution: EmbedResolution;
	/** Whether the editor's own widget for this line was looked at; nothing is drawn before it is. */
	checked: boolean;
	/**
	 * An embedding stands in what the host drew for this line — put there by
	 * the reading path, or by this extension inside the host's card — so the
	 * line is left to it and the editor draws none of its own.
	 */
	hostOwned: boolean;
};

/** Line numbers are 1-based, as in the editor. */
type Lines = Array<[number, number]>;

type Places = {
	source: string;
	items: Place[];
	/** The lines already looked at, so none is looked at twice for nothing. */
	looked: Lines;
	/** Lines whose embeds wait for the syntax tree to be parsed. */
	again: Lines;
};

const LOOK_AROUND = 2000;

const covers = (lines: Lines, from: number, to: number): boolean =>
	lines.some(([first, last]) => first <= from && last >= to);

/** The lines, with those from `from` to `to` left out. */
function without(lines: Lines, from: number, to: number): Lines {
	return lines.filter(([first, last]) => last < from || first > to);
}

/** The lines with the range from `from` to `to` added, neighbours joined. */
function including(lines: Lines, from: number, to: number): Lines {
	const joined = [...without(lines, from, to), [from, to] as [number, number]].sort((a, b) => a[0] - b[0]);
	const merged: Lines = [];
	for (const range of joined) {
		const last = merged[merged.length - 1];
		// Lines next to each other form one range.
		if (last && range[0] <= last[1] + 1) last[1] = Math.max(last[1], range[1]);
		else merged.push([...range] as [number, number]);
	}
	return merged;
}

/** The lines with every one of `ranges` added, neighbours joined. */
function includingAll(lines: Lines, ranges: Lines): Lines {
	return ranges.reduce((all, [first, last]) => including(all, first, last), lines);
}

/** What the note's own text puts out of reach of embeds: code, comments, escapes, properties. */
const HIDDEN = /code|comment|escape|monospace|frontmatter|yaml|properties|math/i;

/** Whether the syntax tree lets an embed show as written text. */
function syntaxAt(state: EditorState, from: number, to: number): 'text' | 'hidden' | 'later' {
	const tree = syntaxTree(state);
	// The tree only reaches as far as the editor has parsed so far.
	if (tree.length < to) return 'later';
	let node: SyntaxNode | null = tree.resolveInner(from, 1);
	for (; node; node = node.parent) {
		if (node.from <= from && node.to >= to && HIDDEN.test(node.name)) return 'hidden';
	}
	return 'text';
}

/** The line the note's properties end on, or null when it starts without any. */
function propertiesEnd(doc: Text): number | null {
	if (doc.lines < 2 || doc.line(1).text.trim() !== '---') return null;
	for (let number = 2; number <= Math.min(doc.lines, 200); number++) {
		const text = doc.line(number).text.trim();
		if (text === '---' || text === '...') return number;
		// A line that is not a property, a continuation or a list item ends the check.
		if (text !== '' && !/^[A-Za-z_][\w-]*\s*:|^[-\s]"?|^[[{]/.test(text)) return null;
	}
	return null;
}

/** Follows an embed's link from the note it is in. */
type Resolve = (request: EmbedRequest) => EmbedResolution;

/** How far back a `%%` comment is looked for. */
const COMMENT_LOOKBACK = 400;
const commentMarks = (text: string): number => text.split('%%').length - 1;

/** Whether a position is inside a `%%` comment, which runs from one marker to the next over as many lines as it takes. */
function insideComment(doc: Text, lineNumber: number, column: number): boolean {
	let marks = 0;
	for (let number = Math.max(1, lineNumber - COMMENT_LOOKBACK); number < lineNumber; number++) marks += commentMarks(doc.line(number).text);
	marks += commentMarks(doc.line(lineNumber).text.slice(0, column));
	return marks % 2 === 1;
}

/** Looks at lines for embeds and follows their links. */
function look(state: EditorState, fromLine: number, toLine: number, resolve: Resolve): { items: Place[]; again: Lines } {
	const items: Place[] = [];
	const again: Lines = [];
	const properties = propertiesEnd(state.doc);
	const last = Math.min(toLine, state.doc.lines);
	for (let number = Math.max(1, fromLine); number <= last; number++) {
		if (properties !== null && number <= properties) continue;
		const line = state.doc.line(number);
		for (const embed of findEmbeds(line.text)) {
			const from = line.from + embed.start;
			const to = line.from + embed.end;
			if (insideComment(state.doc, number, embed.start)) continue;
			const syntax = syntaxAt(state, from, to);
			if (syntax === 'hidden') continue;
			if (syntax === 'later') {
				again.push([number, number]);
				continue;
			}
			items.push({
				from, to, line: number, lineFrom: line.from, lineTo: line.to, ownLine: embed.ownLine,
				request: embed.request,
				resolution: resolve(embed.request),
				checked: false,
				hostOwned: false,
			});
		}
	}
	return { items, again };
}

/** What a widget needs to know to tell whether it is still the same embedding. */
type Shown = {
	target: EmbedTarget;
	/** Where the embedding stands; the surface is added by the widget that shows it. */
	place: Omit<EmbedPlace, 'surface'>;
	source: string;
	/**
	 * Says which embedding this is, in a way that survives lines being added
	 * or removed elsewhere: the note, the file, its title and size, and which
	 * embedding of that file in the note it is.
	 */
	identity: string;
};

/** One embed of the note with the identity that lets a widget recognise it again. */
type ShownItem = { item: Place; what: Shown };

const taken = (item: Place): boolean => item.checked && !item.hostOwned && (item.resolution.kind === 'show' || item.resolution.kind === 'missing');

function shownOf(item: Place, source: string, seen: Map<string, number>): Shown | null {
	if (item.resolution.kind !== 'show' && item.resolution.kind !== 'missing') return null;
	const { target } = item.resolution;
	const key = `${source}|${target.path}|${target.title}|${target.size.width ?? ''}x${target.size.height ?? ''}`;
	const count = (seen.get(key) ?? 0) + 1;
	seen.set(key, count);
	return {
		target,
		source,
		place: { source, fromLine: item.line, toLine: item.line, column: item.from - item.lineFrom },
		identity: `${key}|#${count}`,
	};
}

/** Every embed of the note in its order, each with an identity that does not move with the lines. */
function shownAll(items: readonly Place[], source: string): ShownItem[] {
	const seen = new Map<string, number>();
	const shown: ShownItem[] = [];
	for (const item of items) {
		const what = shownOf(item, source, seen);
		if (what) shown.push({ item, what });
	}
	return shown;
}

/** A short mark where an inline embed is written; the embedding itself hangs at the end of the line. */
class EmbedMarker extends WidgetType {
	constructor(readonly shown: Shown) {
		super();
	}

	eq(other: EmbedMarker): boolean {
		return other.shown.identity === this.shown.identity;
	}

	toDOM(view: EditorView): HTMLElement {
		const marker = view.dom.ownerDocument.createElement('span');
		marker.className = 'anyview-embed-marker';
		marker.textContent = this.shown.target.title;
		marker.title = this.shown.target.path;
		return marker;
	}

	// Events on the mark are its own; the editor's key handling stays with the note.
	ignoreEvent(): boolean {
		return true;
	}
}

/** An embedding that outlived its widget, so the next widget for the same embedding takes it back as it was. */
type Entry = { mount: EmbedMount; /** It stands in a host widget the editor drew, which goes with the line's being edited. */ inHost?: boolean };
type Held = Map<HTMLElement, Map<string, Entry>>;

/** Every editor's embeddings that outlived their widget, by the editor's content. */
const held: Held = new Map();

/** The embedding itself. It is created empty and filled by the application. */
class EmbedBlock extends WidgetType {
	private observer: ResizeObserver | null = null;

	constructor(readonly shown: Shown) {
		super();
	}

	eq(other: EmbedBlock): boolean {
		return other.shown.identity === this.shown.identity;
	}

	toDOM(view: EditorView): HTMLElement {
		const slot = view.dom.ownerDocument.createElement('div');
		slot.className = 'anyview-embed-slot';
		let entries = held.get(view.contentDOM);
		if (!entries) {
			entries = new Map();
			held.set(view.contentDOM, entries);
		}
			// The widget went away a moment ago, as when the cursor came onto the line: the embedding is taken
			// back with its page and, if it was not away long, with what it was showing. One that stood in the
			// host's card for the line is taken back the same way, now that the line is the widget's again.
			const kept = entries.get(this.shown.identity);
			if (kept) {
				slot.appendChild(kept.mount.el);
				if (kept.inHost) entries.set(this.shown.identity, { mount: kept.mount });
			} else {
			const mount = hostOf(view.state).mount({
				host: slot,
				target: this.shown.target,
				place: { ...this.shown.place, surface: view.contentDOM },
				sourcePath: this.shown.source,
			});
			entries.set(this.shown.identity, { mount });
		}
		// When the embedding changes height the editor must measure again, or the text below overlaps it.
		this.observer = new ResizeObserver(() => view.requestMeasure());
		this.observer.observe(slot);
		return slot;
	}

	destroy(): void {
		this.observer?.disconnect();
		this.observer = null;
	}

	// What happens inside the embedding belongs to it: scrolling, clicking, keys.
	ignoreEvent(): boolean {
		return true;
	}
}

/** The application's answers for the editor a state belongs to. */
const hostOf = (state: EditorState): EmbedHost => state.facet(embedHost);

/** The lines a state draws an embedding in place of, and the lines an inline mark stands in. */
export type EmbeddedLines = { blocks: number[]; markers: number[] };

/** What an editor state draws for its embeds. A pure function of the state, so it may be asked of a state no editor shows. */
function drawsIn(state: EditorState): { set: DecorationSet } & EmbeddedLines {
	const host = hostOf(state);
	const drawn: { set: DecorationSet } & EmbeddedLines = { set: Decoration.none, blocks: [], markers: [] };
	if (!host.livePreview(state)) return drawn;
	const { items, source } = state.field(places);
	const cursorOn = (from: number, to: number): boolean =>
		state.selection.ranges.some((range) => range.from <= to && range.to >= from);
	const draws: Array<{ from: number; to: number; decoration: Decoration }> = [];
	// The inline embeds of one line: their marks stand in the text, and one block hangs at the line's end.
	const inline = new Map<number, ShownItem[]>();
	for (const entry of shownAll(items, source)) {
		const { item, what } = entry;
		if (!taken(item)) continue;
		if (item.ownLine) {
			// With the cursor on the line, the note shows the syntax as written.
			if (cursorOn(item.lineFrom, item.lineTo)) continue;
			drawn.blocks.push(item.line);
			draws.push({ from: item.lineFrom, to: item.lineTo, decoration: Decoration.replace({ block: true, widget: new EmbedBlock(what) }) });
			continue;
		}
		if (cursorOn(item.from, item.to)) continue;
		const marks = inline.get(item.lineTo) ?? [];
		if (marks.length === 0) inline.set(item.lineTo, marks);
		marks.push(entry);
	}
	for (const [lineTo, marks] of inline) {
		for (const { item, what } of marks) {
			drawn.markers.push(item.line);
			draws.push({ from: item.from, to: item.to, decoration: Decoration.replace({ widget: new EmbedMarker(what) }) });
		}
		// The block hangs at the end of the line the inline embeds are on.
		drawn.blocks.push(state.doc.lineAt(lineTo).number);
		draws.push({ from: lineTo, to: lineTo, decoration: Decoration.widget({ block: true, widget: new EmbedBlock(marks[marks.length - 1]!.what) }) });
	}
	drawn.blocks.sort((a, b) => a - b);
	drawn.markers.sort((a, b) => a - b);
	if (draws.length === 0) return drawn;
	// A set must be built from the start of the note on.
	draws.sort((a, b) => a.from - b.from || a.to - b.to);
	const builder = new RangeSetBuilder<Decoration>();
	for (const draw of draws) builder.add(draw.from, draw.to, draw.decoration);
	drawn.set = builder.finish();
	return drawn;
}

/** Where a state would draw embeddings, by line: in place of a line of its own, as a mark in a line, and hung at a line's end. */
export function embeddedLines(state: EditorState): EmbeddedLines {
	const { blocks, markers } = drawsIn(state);
	return { blocks, markers };
}

/** The embeds of the note, where they are, and what following their links came to. */
const places = StateField.define<Places>({
	create: (state) => ({ source: hostOf(state).sourcePath(state), items: [], looked: [], again: [] }),
	update(value, tr) {
		let next = value;
		const host = hostOf(tr.state);
		const source = host.sourcePath(tr.state);
		// Another note, or none: everything known is about the previous one.
		if (source !== next.source) next = { source, items: [], looked: [], again: [] };
		// An editor that shows no note is left entirely alone.
		if (source === '') return next;
		if (tr.docChanged) {
			// Lines touched by the edit are looked at again; the other embeds only move.
			const edited: Lines = [];
			tr.changes.iterChangedRanges((from, to) => {
				const first = tr.state.doc.lineAt(tr.changes.mapPos(from, -1)).number;
				const last = tr.state.doc.lineAt(tr.changes.mapPos(to, 1)).number;
				edited.push([first, last] as [number, number]);
			});
			const items: Place[] = [];
			for (const item of next.items) {
				// An edit at the edge of an embed, as Enter at the start of its line, only moves it: its text tells.
				const from = tr.changes.mapPos(item.from, 1);
				const to = tr.changes.mapPos(item.to, -1);
				if (tr.state.doc.sliceString(from, to) !== tr.startState.doc.sliceString(item.from, item.to)) continue;
				const line = tr.state.doc.lineAt(from);
				const embed = findEmbeds(line.text).find((one) => line.from + one.start === from && line.from + one.end === to);
				if (!embed) continue;
				items.push({
					...item, from, to, line: line.number, lineFrom: line.from, lineTo: line.to, ownLine: embed.ownLine,
					// Whether the host's widget was looked at is about the whole line; one that was written on is looked at again.
					checked: item.checked && line.text === tr.startState.doc.lineAt(item.lineFrom).text,
				});
			}
			// From the first changed line on, the lines remembered no longer mean the same lines.
			const firstChanged = edited.length > 0 ? Math.min(...edited.map(([first]) => first)) : 1;
			let looked = without(next.looked, firstChanged, Infinity);
			let again = without(next.again, firstChanged, Infinity);
			for (const [first, last] of edited) {
				const found = look(tr.state, first, last, (request) => host.resolve(request, source));
				items.push(...found.items);
				looked = including(looked, first, last);
				again = includingAll(again, found.again);
			}
			items.sort((a, b) => a.from - b.from);
			next = { source, items, looked, again };
		}
		for (const effect of tr.effects) {
			if (effect.is(scan)) {
				const { fromLine, toLine } = effect.value;
				const found = look(tr.state, fromLine, toLine, (request) => host.resolve(request, source));
				// A line that waits for the parser keeps what was found out about it until the parser gets there.
				const items = next.items.filter((item) => item.line < fromLine || item.line > toLine || covers(found.again, item.line, item.line));
				for (const fresh of found.items) {
					// An embed looked at again that is the same as one already known keeps what was found out about it.
					const known = next.items.find((item) => item.from === fresh.from && item.to === fresh.to);
					items.push(known ?? fresh);
				}
				items.sort((a, b) => a.from - b.from);
				next = {
					source,
					items,
					looked: including(next.looked, fromLine, toLine),
					again: includingAll(without(next.again, fromLine, toLine), found.again),
				};
			} else if (effect.is(inspected)) {
				const { from, to, hostOwned } = effect.value;
				next = {
					...next,
					items: next.items.map((item) => (item.from === from && item.to === to ? { ...item, checked: true, hostOwned } : item)),
				};
			} else if (effect.is(refreshEmbeds)) {
				next = {
					...next,
					items: next.items.map((item) => ({ ...item, resolution: host.resolve(item.request, source) })),
				};
			}
		}
		return next;
	},
});

/**
 * What the editor has for a line an embed is on: an embedding of this plugin
 * standing in the host's own widget; the host's card with the file's name,
 * in which nothing of the host's renderer is run; another widget of the
 * host's, in which the reading path may run a moment later; the line's own
 * text; or nothing that starts there, as for a line outside what the editor
 * draws.
 */
type Seen = 'taken' | 'card' | 'widget' | 'plain' | 'away';

type Sight = { seen: Seen; /** The host's widget standing for the line, when it is one. */ node: HTMLElement | null };

function seenAt(view: EditorView, pos: number): Sight {
	try {
		const at = view.domAtPos(pos);
		let node: Node | null = at.node === view.contentDOM ? (at.node.childNodes[at.offset] ?? null) : at.node;
		while (node && node.parentNode && node.parentNode !== view.contentDOM) node = node.parentNode;
		if (!node || node.nodeType !== 1) return { seen: 'plain', node: null };
		const top = node as HTMLElement;
		if (view.posAtDOM(top, 0) !== pos) return { seen: 'away', node: null };
		if (top.matches(TAKEN_NODE) || top.querySelector(TAKEN_NODE) !== null) return { seen: 'taken', node: top };
		// A widget in the place of the line is the host's: this extension draws nothing for a line not looked at yet.
		if (top.classList.contains('cm-line')) return { seen: 'plain', node: null };
		return { seen: top.matches(EMBED_NODE) ? 'card' : 'widget', node: top };
	} catch {
		// A position the editor has no node for is a line the host drew nothing for.
		return { seen: 'plain', node: null };
	}
}

/** How long the host's widget for a line is given to receive an embedding before the extension draws its own. */
export const HOST_WIDGET_WAIT_MS = 500;

/** What the editor draws for the embeds: a field, so that blocks which change the height of lines come from the state and never from a late callback. */
const decorations = StateField.define<DecorationSet>({
	create: (state) => drawsIn(state).set,
	update: (_value, tr) => drawsIn(tr.state).set,
});

/** The window an editor lives in, which is not always the main one. */
const windowOf = (view: EditorView): Window | null => view.dom.ownerDocument.defaultView;

const TAKEN_NODE = `[${TAKEN}]`;

type Found = {
	wanted: Lines;
	again: Lines;
	/** The lines looked at, and whether what stands for them is left to the host. */
	unseen: Array<{ from: number; to: number; hostOwned: boolean }>;
	/** The host's cards for lines that are one embed, each with the embedding to stand in it. */
	cards: Array<{ item: Place; what: Shown; node: HTMLElement }>;
	length: number;
};

/**
 * The extension. Give it the application's answers; it never changes the
 * note's text.
 */
export function embedExtension(
	host: EmbedHost,
	hooks: { attach?(view: EditorView): void; detach?(view: EditorView): void } = {},
): Extension {
	/** Asks for a look at what is on screen and was not looked at, and at what waits for parsing. */
	const asking = ViewPlugin.fromClass(
		class {
			private timer: number | null = null;
			/** How far the syntax tree reached when lines waiting for it were last looked at. */
			private parsed = 0;
			/** When each line waiting for the host's widget to be filled was first seen waiting. */
			private waiting = new Map<string, number>();
			/** Embeddings that went to another line since the last measure, and where they are now. */
			private readonly moving = new Map<string, Omit<EmbedPlace, 'surface'>>();
			/** Set when the editor was destroyed, so that nothing is dispatched into it afterwards. */
			private gone = false;

			constructor(private readonly view: EditorView) {
				hooks.attach?.(view);
				this.ask();
			}

			update(update: ViewUpdate): void {
				const before = update.startState.field(places);
				const after = update.state.field(places);
				if (update.docChanged && before.source === after.source) {
					// An embedding whose line was written above takes its registration with it, or the embedding
					// that comes to its old line would end it.
					const was = new Map(shownAll(before.items, before.source).map(({ item, what }) => [what.identity, item]));
					for (const { item, what } of shownAll(after.items, after.source)) {
						const old = was.get(what.identity);
						if (old && (old.line !== item.line || old.from - old.lineFrom !== item.from - item.lineFrom)) this.moving.set(what.identity, what.place);
					}
				}
				if (
					update.docChanged || update.viewportChanged || update.selectionSet || before.source !== after.source ||
					hostOf(update.startState).livePreview(update.startState) !== hostOf(update.state).livePreview(update.state) ||
					after.again.length > 0 || after.items.some((item) => !item.checked)
				) this.ask();
			}

			destroy(): void {
				this.gone = true;
				this.stop();
				hooks.detach?.(this.view);
				for (const entry of held.get(this.view.contentDOM)?.values() ?? []) entry.mount.end();
				held.delete(this.view.contentDOM);
			}

			private stop(): void {
				if (this.timer !== null) {
					windowOf(this.view)?.clearTimeout(this.timer);
					this.timer = null;
				}
			}

			/** Reading and dispatching both happen in a measure call, outside any update. */
			ask(): void {
				this.stop();
				this.view.requestMeasure({
					key: 'anyview-embeds',
					read: (view) => this.read(view),
					write: (found, view) => this.write(found, view),
				});
			}

			private read(view: EditorView): Found {
				const state = view.state;
				const { items, looked, again, source } = state.field(places);
				const first = state.doc.lineAt(Math.max(0, view.viewport.from - LOOK_AROUND)).number;
				const last = state.doc.lineAt(Math.min(state.doc.length, view.viewport.to + LOOK_AROUND)).number;
				const wanted: Lines = [];
				for (let line = first; line <= last; line++) {
					if (covers(looked, line, line)) continue;
					const range = wanted[wanted.length - 1];
					if (range && range[1] === line - 1) range[1] = line;
					else wanted.push([line, line]);
				}
				const unseen: Found['unseen'] = [];
				const cards: Found['cards'] = [];
				const waiting = new Map<string, number>();
				const now = windowOf(view)?.performance.now() ?? 0;
				const shown = new Map(shownAll(items, source).map(({ item, what }) => [item, what]));
				const cursorOn = (item: Place): boolean => state.selection.ranges.some((range) => range.from <= item.lineTo && range.to >= item.lineFrom);
				for (const item of items) {
					const sight = seenAt(view, item.lineFrom);
					const what = shown.get(item);
					if (item.checked) {
						// A line of its own with the cursor elsewhere is looked at again: the host may have drawn its
						// card for it since, as when the cursor left it. The host's card and a widget of this extension
						// stand for the same line, and the host's is the one seen: the embedding goes inside it.
						if (!item.ownLine || !what || cursorOn(item) || sight.seen !== 'card' && sight.seen !== 'plain') continue;
						if (sight.node) cards.push({ item, what, node: sight.node });
						// The host draws no card for the line and shows its text: the embedding is drawn in place of the line again.
						else if (item.hostOwned) unseen.push({ from: item.from, to: item.to, hostOwned: false });
						continue;
					}
					if (sight.seen === 'widget') {
						const key = `${item.from}:${item.to}`;
						const start = this.waiting.get(key) ?? now;
						waiting.set(key, start);
						// The host's widget is given a moment to be filled; a line left empty is drawn by this extension.
						if (now - start < HOST_WIDGET_WAIT_MS) continue;
					}
					// The host's card for the line takes the embedding at once: nothing of the host is run in it later.
					if (sight.seen === 'card' && what && sight.node) cards.push({ item, what, node: sight.node });
					unseen.push({ from: item.from, to: item.to, hostOwned: sight.seen === 'card' || sight.seen === 'taken' });
				}
				this.waiting = waiting;
				// Parsing goes further when asked outside an update.
				if (again.length > 0) {
					const lastWaiting = again[again.length - 1]![1];
					const upto = Math.min(state.doc.length, state.doc.line(Math.min(state.doc.lines, lastWaiting + 20)).to);
					ensureSyntaxTree(state, upto, 50);
				}
				return { wanted, again, unseen, cards, length: syntaxTree(state).length };
			}

			private write(found: Found, view: EditorView): void {
				// An embedding that moved takes its registration with it, outside any update.
				const entries = held.get(view.contentDOM);
				for (const [identity, place] of this.moving) entries?.get(identity)?.mount.move?.({ ...place, surface: view.contentDOM });
				this.moving.clear();
				this.stand(found, view);
				// Lines waiting for the parser are looked at again only once it has gone further.
				const grew = found.length > this.parsed;
				this.parsed = found.length;
				const effects = [
					...found.wanted.map((range) => scan.of({ fromLine: range[0], toLine: range[1] })),
					...(grew ? found.again.map((range) => scan.of({ fromLine: range[0], toLine: range[1] })) : []),
					...found.unseen.map((item) => inspected.of({ from: item.from, to: item.to, hostOwned: item.hostOwned })),
				];
				if (effects.length > 0) {
					// The editor counts its measure cycle as an update too, so the effects go out only once it is over.
					const target = view;
					queueMicrotask(() => {
						if (!this.gone && target.dom.isConnected) target.dispatch({ effects });
					});
				}
				this.prune(view);
				if (found.again.length > 0 || this.waiting.size > 0) {
					this.timer = windowOf(this.view)?.setTimeout(() => {
						this.timer = null;
						this.ask();
					}, 80) ?? null;
				}
			}

			/** Stands an embedding inside each card the host drew for a line that is one embed. */
			private stand(found: Found, view: EditorView): void {
				if (found.cards.length === 0) return;
				const host = hostOf(view.state);
				if (!host.take) return;
				let entries = held.get(view.contentDOM);
				if (!entries) {
					entries = new Map();
					held.set(view.contentDOM, entries);
				}
				for (const card of found.cards) {
					// What stood for this embed before is stood again as it was: the embedding of a widget of this
					// extension that the host's card replaced, or the one of the card that went away with the cursor.
					const keep = entries.get(card.what.identity)?.mount;
					if (keep && card.node.contains(keep.el)) continue;
					const mount = host.take({
						target: card.what.target,
						place: { ...card.what.place, surface: view.contentDOM },
						sourcePath: card.what.source,
						line: { number: card.item.line, text: view.state.doc.line(card.item.line).text },
						node: card.node,
						keep,
					});
					if (!mount) continue;
					if (keep && keep.el !== mount.el) keep.end();
					// When the embedding changes height the editor must measure again, or the text below overlaps it.
					const observer = new ResizeObserver(() => view.requestMeasure());
					observer.observe(mount.el);
					entries.set(card.what.identity, {
						mount: {
							el: mount.el,
							end: () => {
								observer.disconnect();
								mount.end();
							},
							...(mount.move ? { move: (place: EmbedPlace) => mount.move!(place) } : {}),
						},
						inHost: true,
					});
				}
			}

			/** Ends the embeddings no embed of the note asks for any more. */
			private prune(view: EditorView): void {
				const entries = held.get(view.contentDOM);
				if (!entries) return;
				const { items, source } = view.state.field(places);
				// An embed whose line is written on, or that the cursor sits on, is not drawn for a moment; it is still in the note.
				const wanted = new Set(shownAll(items, source).map(({ what }) => what.identity));
				for (const [identity, entry] of entries) {
					if (wanted.has(identity)) continue;
					entry.mount.end();
					entries.delete(identity);
				}
			}
		},
	);

	return [embedHost.of(host), places, decorations, EditorView.decorations.from(decorations), asking];
}
