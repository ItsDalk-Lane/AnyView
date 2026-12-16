/**
 * The embedding side of the browser tests. It stands in for the host adapter
 * with a fake vault, then runs the real pieces: the manager and containers,
 * the reading-mode adapter against nodes shaped like the ones the host is
 * known to draw, and the live-preview extension in a real CodeMirror editor
 * with the Markdown parser. The host module itself is never imported.
 */
import { EditorSelection, EditorState, StateEffect, StateField, type Extension } from '@codemirror/state';
import { Decoration, EditorView, WidgetType, keymap, type DecorationSet } from '@codemirror/view';
import { markdown } from '@codemirror/lang-markdown';
import { defaultKeymap, history, historyKeymap, redo, undo } from '@codemirror/commands';
import { sha256Hex } from '../../src/core/bytes';
import type { Display, Format, Handler } from '../../src/core/contracts';
import { detectFormat } from '../../src/core/formats';
import { TextHandler } from '../../src/formats/text/handler';
import { CsvHandler } from '../../src/formats/csv/handler';
import { HtmlHandler } from '../../src/formats/html/handler';
import { OfficeHandler } from '../../src/office/legacy-handler';
import { PdfHandler } from '../../src/formats/pdf/handler';
import { EMBED_PARALLEL, type EmbedServices } from '../../src/embeds/container';
import { EmbedManager } from '../../src/embeds/manager';
import { resolveEmbed, splitLinktext, type EmbedRequest, type EmbedResolution, type LinkLookup } from '../../src/embeds/links';
import { filesNamed, indexNames, type NameIndex } from '../../src/embeds/name-index';
import { embedExtension, embeddedLines, refreshEmbeds, type EmbedMount } from '../../src/embeds/live-preview';
import { findEmbeds } from '../../src/embeds/reading-plan';
import { takeSection, type SectionEnv, type SectionHandle } from '../../src/embeds/reading';

/**
 * Every worker the page starts is counted, so a test can say that embeddings
 * which went out of view, or were closed, left none running.
 */
const NativeWorker = globalThis.Worker;
const workers = { live: 0, started: 0 };
const CountingWorker = class extends NativeWorker {
	private ended = false;
	constructor(url: string | URL, options?: WorkerOptions) {
		super(url, options);
		workers.started++;
		workers.live++;
	}
	terminate(): void {
		if (!this.ended) {
			this.ended = true;
			workers.live--;
		}
		super.terminate();
	}
};
window.Worker = CountingWorker;

const NOTE = '笔记/验收.md';
const ALL_FORMATS: Format[] = ['text', 'html', 'csv', 'docx', 'xlsx', 'pptx', 'pdf'];

type FakeFile = { bytes: Uint8Array };
type Shown = { format: Format; mode: string; host: HTMLElement; display: Display };
type Options = { mobile?: boolean; parallel?: number; defaultHeight?: number };
type State = {
	count: number;
	active: number;
	queued: number;
	previews: number;
	inFlight: number;
	peak: number;
	workers: number;
	workersStarted: number;
};
type ContainerInfo = {
	path: string;
	format: string;
	state: string;
	title: string;
	page: number;
	pageCount: number;
	height: number;
	width: number;
	status: string;
	attached: boolean;
};
type WidgetInfo = { kind: 'block' | 'marker' | 'host' | 'card'; line: number; text: string; standing?: boolean };

/** The fake vault: a file is its saved bytes. Nothing in this file can write one through an embedding. */
const vault = new Map<string, FakeFile>();
const reads = new Map<string, number>();
let names: NameIndex = new Map();

let manager: EmbedManager | null = null;
let services: EmbedServices;
let extension: Extension;
let enabled = new Set<Format>(ALL_FORMATS);
let mobile = false;
const stats = { previews: 0, inFlight: 0, peak: 0 };
const opens: Array<{ path: string; page?: number }> = [];
const shown: Shown[] = [];
const views = new Set<EditorView>();
const sections = new Map<SectionHandle, HTMLElement>();
const problems: Array<{ reason: string; line: number }> = [];
/** What the editor's side asked for, in order: every embedding stood for the editor and every one ended. */
const log: string[] = [];
/** The clicks that reached the host's cards: the host takes one as a wish to open the embedded file. */
const cardClicks: string[] = [];
let view: EditorView | null = null;
let readings = 0;

const nameOf = (path: string): string => path.slice(path.lastIndexOf('/') + 1);
const root = (): HTMLElement => {
	let host = document.getElementById('embed-root');
	if (!host) {
		host = document.createElement('div');
		host.id = 'embed-root';
		document.body.appendChild(host);
	}
	return host;
};
const allEmbeds = (): HTMLElement[] => Array.from(document.querySelectorAll<HTMLElement>('.anyview-embed'));

/** Lets the editor and the visibility observer run a few rounds. */
const settle = async (rounds = 6): Promise<void> => {
	for (let round = 0; round < rounds; round++) {
		await new Promise<void>((resolve) => requestAnimationFrame(() => resolve()));
	}
};

function reindex(): void {
	names = indexNames([...vault].map(([path]) => ({ path, name: nameOf(path) })));
}

/** The host's link resolution, as the adapter of the application builds it. */
function lookup(): LinkLookup {
	return {
		byPath: (path) => (vault.has(path) ? { path } : null),
		// A path as written comes first; a name that belongs to files leads to the first of them, as the host's own lookup does.
		firstLinkDest: (link) => {
			if (vault.has(link)) return { path: link };
			const found = filesNamed(names, link);
			return found.length > 0 ? { path: found[0]! } : null;
		},
		filesNamed: (name) => filesNamed(names, name),
	};
}

function resolve(request: EmbedRequest, sourcePath: string): EmbedResolution {
	const format = detectFormat(request.link);
	if (format && !enabled.has(format)) return { kind: 'unsupported' };
	return resolveEmbed(request, sourcePath, lookup());
}

/** The engine of a format, counted so a test sees how many are opened at once. */
function counting(format: Format): Handler {
	const inner: Handler = format === 'text' ? new TextHandler()
		: format === 'csv' ? new CsvHandler()
		: format === 'html' ? new HtmlHandler()
		: format === 'docx' ? new OfficeHandler('docx')
		: format === 'xlsx' ? new OfficeHandler('xlsx')
		: format === 'pptx' ? new OfficeHandler('pptx')
		: new PdfHandler();
	return {
		preview: async (file, ctx, mode) => {
			stats.previews++;
			stats.inFlight++;
			stats.peak = Math.max(stats.peak, stats.inFlight);
			try {
				const display = await inner.preview(file, ctx, mode);
				shown.push({ format, mode, host: ctx.host, display });
				return display;
			} finally {
				stats.inFlight--;
			}
		},
		edit: (file, ctx, changed) => inner.edit(file, ctx, changed),
		verify: (base, next) => inner.verify(base, next),
	};
}

function follow(): void {
	for (const editor of views) editor.dispatch({ effects: refreshEmbeds.of(null) });
	for (const handle of sections.keys()) handle.refresh();
}

// ---- live preview ----

const setLive = StateEffect.define<boolean>();
const live = StateField.define<boolean>({
	create: () => true,
	update: (value, tr) => {
		for (const effect of tr.effects) if (effect.is(setLive)) return effect.value;
		return value;
	},
});
const setFile = StateEffect.define<string | null>();
const info = StateField.define<string | null>({
	create: () => NOTE,
	update: (value, tr) => {
		for (const effect of tr.effects) if (effect.is(setFile)) return effect.value;
		return value;
	},
});

/** What the host itself draws for an embed it has a widget for: a block holding an internal embed with a link inside. */
class HostEmbed extends WidgetType {
	constructor(readonly link: string) {
		super();
	}

	eq(other: HostEmbed): boolean {
		return other.link === this.link;
	}

	toDOM(view: EditorView): HTMLElement {
		const doc = view.dom.ownerDocument;
		const block = doc.createElement('div');
		block.className = 'cm-embed-block';
		const span = doc.createElement('span');
		span.className = 'internal-embed file-embed';
		span.setAttribute('src', this.link);
		const link = doc.createElement('a');
		link.className = 'internal-link';
		link.setAttribute('href', this.link);
		link.setAttribute('data-href', this.link);
		link.textContent = this.link;
		span.appendChild(link);
		block.appendChild(span);
		return block;
	}

	ignoreEvent(): boolean {
		return true;
	}
}

/** The host's own widgets for lines it draws itself. */
function hostWidgets(lines: readonly string[]): Extension {
	const build = (state: EditorState): DecorationSet => {
		const builder: Array<{ from: number; to: number; decoration: Decoration }> = [];
		for (let number = 1; number <= state.doc.lines; number++) {
			const line = state.doc.line(number);
			if (lines.includes(line.text)) {
				const link = line.text.match(/!\[\[([^|\]]+)/)?.[1] ?? line.text;
				builder.push({ from: line.from, to: line.to, decoration: Decoration.replace({ block: true, widget: new HostEmbed(link) }) });
			}
		}
		return Decoration.set(builder.map((item) => item.decoration.range(item.from, item.to)));
	};
	const field = StateField.define<DecorationSet>({
		create: build,
		update: (value, tr) => (tr.docChanged ? build(tr.state) : value),
	});
	return [field, EditorView.decorations.from(field)];
}

/**
 * The card the host draws in live preview for a line that is one embed of a file it has no way to show of its
 * own: the file's name with an icon. It stands for the whole line, as the host's own block widget, and nothing
 * of the host's renderer is run in it. The host's widgets come before a plugin's, and where both replace the
 * same line the host's is the one drawn.
 */
class HostCard extends WidgetType {
	constructor(readonly link: string) {
		super();
	}

	eq(other: HostCard): boolean {
		return other.link === this.link;
	}

	toDOM(view: EditorView): HTMLElement {
		const doc = view.dom.ownerDocument;
		const card = doc.createElement('div');
		card.className = 'internal-embed file-embed mod-generic is-loaded';
		card.tabIndex = -1;
		card.setAttribute('src', this.link);
		card.setAttribute('alt', this.link);
		card.setAttribute('contenteditable', 'false');
		const title = doc.createElement('div');
		title.className = 'file-embed-title';
		const icon = doc.createElement('span');
		icon.className = 'file-embed-icon';
		const svg = 'http://www.w3.org/2000/svg';
		const shape = doc.createElementNS(svg, 'svg');
		shape.setAttribute('viewBox', '0 0 24 24');
		shape.setAttribute('class', 'svg-icon lucide-file');
		for (const d of ['M6 22a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h8a2.4 2.4 0 0 1 1.704.706l3.588 3.588A2.4 2.4 0 0 1 20 8v12a2 2 0 0 1-2 2z', 'M14 2v5a1 1 0 0 0 1 1h5']) {
			const path = doc.createElementNS(svg, 'path');
			path.setAttribute('d', d);
			shape.appendChild(path);
		}
		icon.appendChild(shape);
		title.append(icon, doc.createTextNode(` ${this.link.slice(this.link.lastIndexOf('/') + 1)}`));
		card.appendChild(title);
		// The host opens the embedded file when its card is clicked, wherever in the card that is.
		card.addEventListener('click', () => cardClicks.push(this.link));
		return card;
	}

	ignoreEvent(): boolean {
		return true;
	}
}

/** The host's name cards for the lines that are one embed each; in source mode, and on a line the cursor is on, the note shows its syntax instead. */
function hostCards(lines: readonly string[]): Extension {
	const build = (state: EditorState): DecorationSet => {
		const builder: Array<{ from: number; to: number; decoration: Decoration }> = [];
		for (let number = 1; number <= state.doc.lines; number++) {
			const line = state.doc.line(number);
			const link = line.text.match(/^!\[\[([^|\]]+)/)?.[1];
			const cursorOn = state.selection.ranges.some((range) => range.from <= line.to && range.to >= line.from);
			if (link && state.field(live) && !cursorOn && lines.includes(line.text)) {
				builder.push({ from: line.from, to: line.to, decoration: Decoration.replace({ block: true, widget: new HostCard(link) }) });
			}
		}
		return Decoration.set(builder.map((item) => item.decoration.range(item.from, item.to)));
	};
	const field = StateField.define<DecorationSet>({
		create: build,
		update: (value, tr) => (tr.docChanged || tr.selection || tr.startState.field(live) !== tr.state.field(live) ? build(tr.state) : value),
	});
	return [field, EditorView.decorations.from(field)];
}

function closeEditor(): void {
	view?.destroy();
	view = null;
	document.getElementById('editor-host')?.remove();
}

type EditorOptions = { live?: boolean; file?: string | null; hostLines?: string[]; cards?: string[]; cursor?: [number, number] };

async function openEditor(doc: string, options: EditorOptions = {}): Promise<void> {
	closeEditor();
	cardClicks.length = 0;
	const parent = document.createElement('div');
	parent.id = 'editor-host';
	root().appendChild(parent);
	view = new EditorView({
		parent,
		state: EditorState.create({
			doc,
			extensions: [
				history(),
				keymap.of([...defaultKeymap, ...historyKeymap]),
				EditorView.lineWrapping,
				// The host's editor keeps several cursors at once.
				EditorState.allowMultipleSelections.of(true),
				markdown(),
				live,
				info,
				// The host's own widgets for lines come before the plugin's extension, as in the host.
				hostCards(options.cards ?? []),
				extension,
				hostWidgets(options.hostLines ?? []),
			],
		}),
	});
	const editor = view;
	// As in the host: a click that reaches the editor's content is taken as one at that place of the note, and the cursor goes there.
	view.contentDOM.addEventListener('click', (event) => {
		const at = editor.posAtDOM(event.target as Node);
		editor.dispatch({ selection: { anchor: at }, userEvent: 'select.pointer' });
	});
	if (options.live === false) view.dispatch({ effects: setLive.of(false) });
	if (options.file !== undefined) view.dispatch({ effects: setFile.of(options.file) });
	// Where the cursor starts: an embedding the cursor is on shows its syntax, as in the host.
	if (options.cursor) {
		const at = view.state.doc.line(options.cursor[0]).from + options.cursor[1];
		view.dispatch({ selection: { anchor: at } });
	}
	await settle();
	// The host draws an embed of its own with a widget and runs the post processors inside it, as in reading mode.
	if (options.hostLines && options.hostLines.length > 0 && view && manager) {
		const editor = view;
		for (const block of Array.from(editor.contentDOM.querySelectorAll<HTMLElement>('.cm-embed-block'))) {
			const link = block.querySelector('a')?.getAttribute('data-href') ?? '';
			let number = 1;
			for (; number <= editor.state.doc.lines; number++) {
				if (editor.state.doc.line(number).text.includes(link)) break;
			}
			if (number > editor.state.doc.lines) continue;
			const line = editor.state.doc.line(number);
			takeSection(block, {
				sourcePath: NOTE,
				resolve: (request) => resolve(request, NOTE),
				section: () => ({ text: line.text, lineStart: number - 1, lineEnd: number - 1 }),
				pathOf: (text) => lookup().firstLinkDest(text, NOTE)?.path ?? null,
				create: ({ target, place, signal, doc: owner }) => manager!.create({ target, place: place ?? undefined, doc: owner, lifetime: signal }).el,
				surface: editor.contentDOM,
				problem: (reason, at) => problems.push({ reason, line: at }),
			});
		}
		await settle();
	}
}

/** The line an element of the editor's content stands for, or 0 when the editor has no position for it. */
function lineOf(el: HTMLElement): number {
	if (!view) return 0;
	try {
		return view.state.doc.lineAt(view.posAtDOM(el, 0)).number;
	} catch {
		return 0;
	}
}

const widgets = (): WidgetInfo[] => {
	if (!view) return [];
	const found: WidgetInfo[] = [];
	for (const el of Array.from(view.contentDOM.querySelectorAll<HTMLElement>('.anyview-embed-slot'))) {
		found.push({ kind: 'block', line: lineOf(el), text: el.querySelector('.anyview-embed-title')?.textContent ?? '' });
	}
	for (const el of Array.from(view.contentDOM.querySelectorAll<HTMLElement>('.anyview-embed-marker'))) {
		found.push({ kind: 'marker', line: lineOf(el), text: el.textContent ?? '' });
	}
	for (const el of Array.from(view.contentDOM.querySelectorAll<HTMLElement>('.cm-embed-block'))) {
		found.push({ kind: 'host', line: lineOf(el), text: '' });
	}
	// The host's name cards, and whether an embedding stands in each.
	for (const el of Array.from(view.contentDOM.querySelectorAll<HTMLElement>(':scope > .internal-embed'))) {
		found.push({ kind: 'card', line: lineOf(el), text: el.querySelector('.file-embed-title')?.textContent?.trim() ?? '', standing: el.querySelector('.anyview-embed') !== null });
	}
	return found.sort((a, b) => a.line - b.line);
};

export type EmbedApi = {
	setFile(path: string, text: string): void;
	setFileBase64(path: string, base64: string): void;
	removeFile(path: string): void;
	renameFile(from: string, to: string): void;
	files(): string[];
	fileText(path: string): string;
	readCount(path: string): number;
	/** Starts the embedding side afresh: new manager, new extension, nothing left from before. */
	start(options?: Options): Promise<void>;
	stop(): Promise<void>;
	setEnabled(formats: Format[]): void;
	state(): State;
	/** Stands one embedding in the page, as a line of a note would; a gap pushes it below the fold. */
	embed(path: string, options?: { title?: string; width?: number; height?: number; gap?: number }): Promise<void>;
	containers(): ContainerInfo[];
	/** Whether the display an embedding shows refuses to export, undo and redo, as a read-only display must. */
	refuses(index: number): Promise<{ serialize: boolean; undo: boolean; redo: boolean }>;
	/** What "在标签页编辑" asked for so far. */
	opens(): Array<{ path: string; page?: number }>;
	changed(path: string): number;
	renamed(from: string, to: string): number;
	deleted(path: string): number;
	/** As after a file appeared, was renamed or was deleted: every embed's link is followed again. */
	follow(): void;
	settle(): Promise<void>;
	// ---- reading mode ----
	renderReading(options: {
		html: string;
		text?: string;
		lineStart?: number;
		/** The lines of each top-level block, when they are not counted from the text; as the host hands the whole note with each section's lines. */
		lines?: Array<[number, number]>;
		id?: string;
		pass?: 'top' | 'twice' | 'nested';
	}): { embeds: number };
	readingState(id: string): { embeds: number; owned: number; hidden: number; taken: number; notes: string[] };
	/** The host's renderer lets go of a part of the note: the embeddings end and the nodes come back. */
	unloadReading(id: string): void;
	problems(): Array<{ reason: string; line: number }>;
	// ---- live preview ----
	/** The clicks that reached the host's cards since the editor was opened. */
	cardClicks(): string[];
	openEditor(doc: string, options?: { live?: boolean; file?: string | null; hostLines?: string[]; cards?: string[]; cursor?: [number, number] }): Promise<void>;
	closeEditor(): void;
	editorDoc(): string;
	editorText(): string;
	editorLive(on: boolean): void;
	editorCursor(line: number, column?: number): void;
	editorSelect(fromLine: number, fromColumn: number, toLine: number, toColumn: number): void;
	/** Puts a cursor on each of several positions. */
	editorCursors(positions: Array<[line: number, column: number]>): void;
	/** Where the cursors are now, as line and column. */
	cursors(): Array<[number, number]>;
	/** Where embeddings would be drawn with cursors on several positions at once, judged from the state itself. */
	linesWithCursors(positions: Array<[line: number, column: number]>): { blocks: number[]; markers: number[]; ranges: number };
	/** What the editor's side asked for since the editor was opened, in order. */
	embedLog(): string[];
	/** The file the editor is taken to show; null for an editor that shows no note. */
	editorFile(path: string | null): void;
	editorType(text: string): void;
	/** Puts a new line in front of an existing one, as typing Enter at the start of a line does. */
	editorInsertLineBefore(line: number, text: string): void;
	editorUndo(): void;
	editorRedo(): void;
	editorWidgets(): WidgetInfo[];
	/** For each embed of a text, what following its link comes to, as the editor's side sees it. */
	resolutions(text: string): string[];
};

declare global {
	interface Window {
		__anyviewEmbeds: EmbedApi;
	}
}

window.__anyviewEmbeds = {
	setFile(path, text) {
		vault.set(path, { bytes: new TextEncoder().encode(text) });
		reindex();
	},
	setFileBase64(path, base64) {
		const binary = atob(base64);
		const bytes = new Uint8Array(binary.length);
		for (let index = 0; index < binary.length; index++) bytes[index] = binary.charCodeAt(index);
		vault.set(path, { bytes });
		reindex();
	},
	removeFile(path) {
		vault.delete(path);
		reindex();
	},
	renameFile(from, to) {
		const file = vault.get(from);
		if (!file) return;
		vault.delete(from);
		vault.set(to, file);
		reindex();
	},
	files() {
		return [...vault.keys()].sort();
	},
	fileText(path) {
		return new TextDecoder().decode(vault.get(path)?.bytes ?? new Uint8Array());
	},
	readCount(path) {
		return reads.get(path) ?? 0;
	},
	async start(options = {}) {
		await this.stop();
		mobile = options.mobile ?? false;
		stats.previews = 0;
		stats.inFlight = 0;
		stats.peak = 0;
		shown.length = 0;
		opens.length = 0;
		reads.clear();
		problems.length = 0;
		log.length = 0;
		services = {
			read: async (path) => {
				const file = vault.get(path);
				if (!file) return null;
				reads.set(path, (reads.get(path) ?? 0) + 1);
				// A saved file is handed out as a copy; an embedding can never reach the vault's own buffer.
				const bytes = new Uint8Array(file.bytes);
				return { path, bytes, hash: sha256Hex(bytes) };
			},
			handler: counting,
			open: (path, page) => {
				opens.push({ path, page });
			},
			resourceHost: { readLocal: async (path) => vault.get(path)?.bytes ?? null, allowRemote: false, mobile },
			mobile,
			...(options.defaultHeight !== undefined ? { defaultHeight: options.defaultHeight } : {}),
		};
		manager = new EmbedManager({
			services,
			parallel: options.parallel ?? (mobile ? EMBED_PARALLEL.mobile : EMBED_PARALLEL.desktop),
		});
		const owner = manager;
		extension = embedExtension({
			resolve,
			mount: ({ host, target, place }) => {
				const lifetime = new AbortController();
				log.push(`stand ${target.path} line ${place.fromLine}`);
				const container = owner.create({ target, place, doc: host.ownerDocument, lifetime: lifetime.signal });
				host.appendChild(container.el);
				return { el: container.el, end: () => {
					log.push(`end ${target.path} line ${place.fromLine}`);
					lifetime.abort();
				}, move: (to) => {
					log.push(`move ${target.path} line ${place.fromLine} to ${to.fromLine}`);
					owner.move(container, to);
				} };
			},
			// As the adapter of the application takes the host's card: by the reading path, with the editor's content as the surface.
			take: ({ target, place, sourcePath, line, node, keep }) => {
				log.push(`take ${target.path} line ${place.fromLine}`);
				let again: EmbedMount | undefined;
				const handle = takeSection(node, {
					sourcePath,
					resolve: (request) => resolve(request, NOTE),
					section: () => ({ text: line.text, lineStart: line.number - 1, lineEnd: line.number - 1 }),
					pathOf: (text) => lookup().firstLinkDest(text, NOTE)?.path ?? null,
					create: ({ target: wanted, place: at, signal, doc }) => {
						if (keep) {
							again = keep;
							return keep.el;
						}
						log.push(`stand ${wanted.path} line ${place.fromLine}`);
						return owner.create({ target: wanted, place: at ?? undefined, doc, lifetime: signal }).el;
					},
					surface: place.surface,
					problem: (reason, at) => problems.push({ reason, line: at }),
				});
				if (handle.shown === 0) {
					handle.dispose();
					return null;
				}
				return { el: handle.container!, end: () => {
					log.push(`untake ${target.path} line ${place.fromLine}`);
					again?.end();
					handle.dispose();
				} };
			},
			sourcePath: (state) => state.field(info) ?? '',
			livePreview: (state) => state.field(live),
		}, {
			attach: (editor) => views.add(editor),
			detach: (editor) => views.delete(editor),
		});
		await settle(2);
	},
	async stop() {
		closeEditor();
		for (const handle of sections.keys()) handle.dispose();
		sections.clear();
		for (const el of Array.from(document.querySelectorAll('.reading-root'))) el.remove();
		manager?.dispose();
		manager = null;
		await settle(2);
	},
	setEnabled(formats) {
		enabled = new Set(formats);
	},
	state() {
		return {
			count: manager?.count ?? 0,
			active: manager?.load.active ?? 0,
			queued: manager?.load.queued ?? 0,
			previews: stats.previews,
			inFlight: stats.inFlight,
			peak: stats.peak,
			workers: workers.live,
			workersStarted: workers.started,
		};
	},
	async embed(path, options = {}) {
		if (!manager) throw new Error('embeddings were not started');
		const line = document.createElement('div');
		line.className = 'embed-line';
		if (options.gap) line.style.marginTop = `${options.gap}px`;
		root().appendChild(line);
		const lifetime = new AbortController();
		const format = detectFormat(path) ?? 'text';
		const size = options.width === undefined && options.height === undefined ? {} : { width: options.width, height: options.height };
		const container = manager.create({
			target: { path, format, title: options.title ?? nameOf(path), size },
			doc: document,
			lifetime: lifetime.signal,
		});
		line.appendChild(container.el);
		await settle();
	},
	containers() {
		return allEmbeds().map((el) => {
			const rect = el.getBoundingClientRect();
			const pager = el.querySelector<HTMLElement>('.anyview-embed-page')?.textContent ?? '';
			return {
				path: el.dataset.anyviewPath ?? '',
				format: el.dataset.anyviewFormat ?? '',
				state: el.dataset.anyviewState ?? '',
				title: el.querySelector('.anyview-embed-title')?.textContent ?? '',
				page: Number(pager.split('/')[0]?.trim() ?? '0'),
				pageCount: Number(pager.split('/')[1]?.trim() ?? '0'),
				height: Math.round(rect.height),
				width: Math.round(rect.width),
				status: el.querySelector('.anyview-embed-status')?.textContent ?? '',
				attached: el.isConnected,
			};
		});
	},
	async refuses(index) {
		const el = allEmbeds()[index];
		if (!el) throw new Error(`embedding ${index} missing`);
		const body = el.querySelector<HTMLElement>('.anyview-embed-body');
		const found = shown.filter((item) => item.host === body).at(-1);
		const display = found?.display as (Display & { serialize(): Promise<unknown>; undo(): Promise<void>; redo(): Promise<void> }) | undefined;
		if (!display || typeof display.serialize !== 'function') return { serialize: true, undo: true, redo: true };
		const refused = async (action: () => Promise<unknown>): Promise<boolean> => {
			try {
				await action();
				return false;
			} catch {
				return true;
			}
		};
		return {
			serialize: await refused(() => display.serialize()),
			undo: await refused(() => display.undo()),
			redo: await refused(() => display.redo()),
		};
	},
	opens() {
		return [...opens];
	},
	changed(path) {
		return manager?.fileChanged(path) ?? 0;
	},
	renamed(from, to) {
		return manager?.fileRenamed(from, to) ?? 0;
	},
	deleted(path) {
		return manager?.fileDeleted(path) ?? 0;
	},
	follow,
	settle: () => settle(),
	renderReading(options) {
		const host = document.createElement('div');
		host.className = 'reading-root';
		host.id = options.id ?? `reading-${++readings}`;
		// The test hands the nodes the host is known to draw for a note; they come from an inert document.
		host.append(...Array.from(new DOMParser().parseFromString(options.html, 'text/html').body.childNodes));
		document.body.appendChild(host);
		const text = options.text ?? '';
		const lineStart = options.lineStart ?? 0;
		const lineEnd = options.lines ? 0 : lineStart + text.split('\n').length - 1;
		const env = (surface: object | string, lines: [number, number] = [lineStart, lineEnd]): SectionEnv => ({
			sourcePath: NOTE,
			resolve: (request) => resolve(request, NOTE),
			section: () => (options.text === undefined ? null : { text, lineStart: lines[0], lineEnd: lines[1] }),
			pathOf: (link) => lookup().firstLinkDest(link, NOTE)?.path ?? null,
			create: ({ target, place, signal, doc }) => {
				if (!manager) throw new Error('embeddings were not started');
				return manager.create({ target, place: place ?? undefined, doc, lifetime: signal }).el;
			},
			surface,
			problem: (reason, line) => problems.push({ reason, line }),
		});
		const run = (el: Element): void => {
			if (!manager) throw new Error('embeddings were not started');
			// Each top-level block is told its own lines, as the host tells each section.
			const lines = options.lines?.[Array.from(host.children).indexOf(el)];
			const handle = takeSection(el as HTMLElement, env(`reading:${host.id}`, lines ?? [lineStart, lineEnd]));
			if (handle.embeds > 0) sections.set(handle, host);
		};
		// The host hands each block of the section to the post processors; some versions also hand nested parts.
		const blocks = host.children.length > 0 ? Array.from(host.children) : [host];
		for (const block of blocks) run(block);
		if (options.pass === 'twice') for (const block of blocks) run(block);
		if (options.pass === 'nested') {
			for (const block of blocks) for (const child of Array.from(block.children)) run(child);
		}
		return { embeds: host.querySelectorAll('.anyview-embed').length };
	},
	readingState(id) {
		const host = document.getElementById(id);
		return {
			embeds: host?.querySelectorAll('.anyview-embed').length ?? 0,
			owned: host?.querySelectorAll('[data-anyview-embed-owned]').length ?? 0,
			hidden: host?.querySelectorAll('.anyview-embed-original').length ?? 0,
			taken: host?.querySelectorAll('[data-anyview-embed-taken]').length ?? 0,
			notes: Array.from(host?.querySelectorAll('.anyview-embed-note') ?? []).map((el) => el.textContent ?? ''),
		};
	},
	unloadReading(id) {
		for (const [handle, host] of sections) {
			if (host.id !== id) continue;
			handle.dispose();
			sections.delete(handle);
		}
	},
	problems() {
		return [...problems];
	},
	openEditor,
	closeEditor,
	cardClicks() {
		return [...cardClicks];
	},
	editorDoc() {
		return view?.state.doc.toString() ?? '';
	},
	editorText() {
		// The text of the lines the editor draws, line by line as in the note.
		return Array.from(view?.contentDOM.querySelectorAll('.cm-line') ?? []).map((line) => line.textContent ?? '').join('\n');
	},
	editorLive(on) {
		view?.dispatch({ effects: setLive.of(on) });
	},
	editorCursor(line, column = 0) {
		if (!view) return;
		const at = view.state.doc.line(line).from + column;
		view.dispatch({ selection: { anchor: at }, userEvent: 'select' });
	},
	editorSelect(fromLine, fromColumn, toLine, toColumn) {
		if (!view) return;
		view.dispatch({
			selection: { anchor: view.state.doc.line(fromLine).from + fromColumn, head: view.state.doc.line(toLine).from + toColumn },
			userEvent: 'select',
		});
	},
	editorType(text) {
		view?.dispatch(view.state.replaceSelection(text), { userEvent: 'input.type' });
	},
	editorCursors(positions) {
		if (!view) return;
		view.dispatch({
			selection: EditorSelection.create(positions.map(([line, column]) => EditorSelection.cursor(view!.state.doc.line(line).from + column))),
			userEvent: 'select',
		});
	},
	cursors() {
		if (!view) return [];
		return view.state.selection.ranges.map((range) => {
			const line = view!.state.doc.lineAt(range.from);
			return [line.number, range.from - line.from] as [number, number];
		});
	},
	/** Where embeddings would be drawn with cursors on several positions at once, judged from the state itself. */
	linesWithCursors(positions): { blocks: number[]; markers: number[]; ranges: number } {
		if (!view) return { blocks: [], markers: [], ranges: 0 };
		const state = view.state.update({
			selection: EditorSelection.create(positions.map(([line, column]) => EditorSelection.cursor(view!.state.doc.line(line).from + column))),
		}).state;
		return { ...embeddedLines(state), ranges: state.selection.ranges.length };
	},
	embedLog() {
		return [...log];
	},
	editorFile(path) {
		view?.dispatch({ effects: setFile.of(path) });
	},
	editorInsertLineBefore(line, text) {
		if (!view) return;
		const at = view.state.doc.line(line).from;
		view.dispatch({ changes: { from: at, insert: `${text}\n` }, selection: { anchor: at }, userEvent: 'input' });
	},
	editorUndo() {
		if (view) void undo(view);
	},
	editorRedo() {
		if (view) void redo(view);
	},
	editorWidgets: widgets,
	resolutions(text) {
		return findEmbeds(text, splitLinktext).map((embed) => {
			const found = resolve(embed.request, NOTE);
			return `${embed.request.link}=${found.kind}`;
		});
	},
};
