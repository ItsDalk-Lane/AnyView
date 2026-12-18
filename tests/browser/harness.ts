/**
 * Real browser controls used by the Playwright smoke suite. Obsidian modules
 * are never imported here: the page only proves that native controls and the
 * project's byte helpers work in a standalone WebView-like page.
 */
import { compactBytes, sha256Hex } from '../../src/core/bytes';
import { TextEditor } from '../../src/formats/text/editor';
import { TextHandler } from '../../src/formats/text/handler';
import { decodeOrThrow } from '../../src/formats/shared/decode';
import type { DecodedText } from '../../src/core/text';
import { HtmlPreview } from '../../src/formats/html/preview';
import { HtmlEditor } from '../../src/formats/html/editor';
import { HtmlHandler } from '../../src/formats/html/handler';
import { CsvEditor } from '../../src/formats/csv/editor';
import { CsvModel } from '../../src/formats/csv/model';
import { CsvHandler } from '../../src/formats/csv/handler';
import { mountOffice, type OfficeKind, type OfficeMount, type OfficeWire } from '../../src/office/mount';
import { OfficeEditor } from '../../src/office/editor';
import type { WordDocument } from '../../src/office/docx/word';
import { configureOfficeAssetReader } from '../../src/office/assets';
import { configurePdfAssetReader } from '../../src/formats/pdf/assets';
import { PdfEditor } from '../../src/formats/pdf/editor';
import { PdfHandler } from '../../src/formats/pdf/handler';
import type { Candidate, EditSession, Snapshot } from '../../src/core/contracts';
import { DocumentSession, SessionRegistry } from '../../src/core/session';
import { SaveCoordinator } from '../../src/core/save';
import { candidateOf, IndexedDbRecoveryStore, MemoryRecoveryStore, recoveryKey, type RecoveryEntry } from '../../src/core/draft';
import { OfficeHandler } from '../../src/office/legacy-handler';
import { MemoryVault } from '../unit/memory-vault';
import type { DialogValues } from '../../src/formats/pdf/dialog';
import type { PdfViewer } from '../../src/formats/pdf/viewer';
// The embedding side installs itself beside this harness.
import './harness-embeds';

type Point = { x: number; y: number };

/** Message of a failure the editor recorded, whatever its shape. */
function messageOf(failure: unknown): string {
	if (failure instanceof Error) return failure.message;
	if (typeof failure === 'string') return failure;
	return JSON.stringify(failure) ?? '';
}
type PdfState = {
	pages: number;
	current: number;
	tool: string;
	panel: string;
	status: string;
	/** For each page: whether its picture is on screen and has pixels. */
	images: Array<{ index: number; shown: boolean; width: number; height: number }>;
	hits: number;
	mounted: number;
};
type PdfApi = {
	/** Opens a PDF; shown in a frame of the page's own — as in a window apart — when asked of it. */
	open(base64: string, options?: { path?: string; readOnly?: boolean; mobile?: boolean; frame?: boolean }): Promise<{ ready: boolean; error: string; status: string; pages: number }>;
	dispose(): void;
	idle(): Promise<void>;
	state(): PdfState;
	answer(values: DialogValues | null): void;
	confirm(ok: boolean): void;
	pickable(path: string, base64: string): void;
	pick(path: string | null): void;
	created(): Array<{ path: string; size: number }>;
	createdBytes(path: string): Promise<number[]>;
	warnings(): string[];
	dialogsAsked(): number;
	lastDialogTitle(): string;
	secret(value: string | null): void;
	search(text: string): Promise<number>;
	/** Display index of the page holding the current search hit. */
	hitPage(): number;
	/** The character the page's text layout places at a page-space point, or null. */
	charIndex(pageIndex: number, point: Point): Promise<number | null>;
	/** How many selection boxes are drawn on a page. */
	selectionBoxes(pageIndex: number): number;
	/** The current selection's page index and character range, or null. */
	selectionRange(): { page: number; start: number; count: number } | null;
	/** Whether the toolbar button for a tool is disabled. */
	toolDisabled(name: string): boolean;
	stepHit(direction: 1 | -1): Promise<void>;
	hitHighlight(): Promise<void>;
	hitRect(): { x: number; y: number; width: number; height: number } | null;
	tool(name: string): void;
	clickTool(name: string): void;
	clickAction(label: string): void;
	goTo(index: number): void;
	zoom(value: number | string): void;
	rotateView(): void;
	panel(name: string): void;
	drag(points: Array<Point>, options?: { pageIndex?: number; target?: string; steps?: number }): void;
	click(point: Point, options?: { pageIndex?: number; target?: string }): void;
	selectedText(): Promise<string>;
	annotations(): Array<Record<string, unknown>>;
	annotRects(pageIndex: number): Array<{ subtype: string; x: number; y: number; width: number; height: number }>;
	annotAction(label: string): void;
	annotContents(value: string): void;
	selectedAnnotation(): string;
	fields(): Array<Record<string, unknown>>;
	fieldWidgets(name: string): Array<{ x: number; y: number; width: number; height: number }>;
	setField(name: string, value: string): void;
	typeField(name: string, value: string): void;
	/** The pixel of a page's own picture at a page-space point: [r, g, b, a]. */
	sampleImage(pageIndex: number, point: Point): Promise<number[]>;
	fieldControl(name: string): { disabled: boolean; value: string; required: boolean };
	fieldAction(name: string, label: string): void;
	pageList(): Array<{ index: number; rotation: number; width: number; height: number }>;
	pageSelect(indices: number[]): void;
	pageAction(label: string): void;
	pageNotice(): string;
	outline(): string[];
	outlineClick(title: string): void;
	objects(): Array<{ index: number; kind: string; text: string }>;
	contentAction(label: string): void;
	status(): string;
	bytes(): Promise<Omit<Candidate, 'bytes'> & { bytes: number[] }>;
	undo(): Promise<void>;
	redo(): Promise<void>;
	changes(): number;
	verify(base64: string): Promise<{ kind: string; reasons: string[] }>;
	/** Opens a file through the handler's read-only preview and reports how that went. */
	preview(base64: string): Promise<{ ok: boolean; error: string; toolsDisabled: boolean }>;
	/**
	 * Makes this page hand Node to every worker started from a script, as Obsidian's windows do: what a
	 * worker of that host has of it — `process`, with Node's version in it, and no window.
	 */
	leakNodeIntoWorkers(): void;
	/** Starts the display engine's own worker script the way it was started before, and reports what it first said: an error, or nothing once ready. */
	bareEngineWorker(): Promise<{ error: string }>;
	/** Makes every worker started from now on fail to start, or lets them start again. */
	failWorkers(fail: boolean): void;
	/** What the worker a script runs in has of Node: whether `process` is there, and which version it says. */
	workerNode(): Promise<{ process: string | null; node: string | null; type: string | null }>;
};

type Harness = {
	create(): void;
	destroy(): void;
	events(): string[];
	hash(text: string): string;
	value(): string;
	createEditor(text: string, code?: boolean): void;
	editorValue(): string;
	editorRevision(): number;
	editorUndo(): Promise<void>;
	editorRedo(): Promise<void>;
	editorFlush(): Promise<void>;
	editorBytes(): Promise<number[]>;
	/** What the text reports for the tab's status bar. */
	editorStatus(): string;
	editorMenu(label: string): void;
	editorDispose(): void;
	type(text: string): void;
	createHtmlPreview(source: string, resources?: Record<string, string>): Promise<void>;
	updateHtmlPreview(source: string): Promise<void>;
	htmlText(selector: string): string;
	htmlValue(selector: string): string | null;
	htmlClick(selector: string): void;
	htmlAttr(selector: string, name: string): string | null;
	htmlCount(selector: string): number;
	htmlStatus(): string;
	/** The diagnostics the preview reports now: what was blocked or missing, and what scripts were not run. */
	htmlDiagnostics(): string[];
	htmlDispose(): void;
	/** Opens an HTML file for editing, as its own tab does. */
	createHtmlEditor(source: string, options?: { mobile?: boolean }): Promise<void>;
	htmlEditorSource(): string;
	htmlEditorReplace(text: string): void;
	/** Chooses a view mode through the editor's own ⋯ menu entry, as the tab does. */
	htmlEditorClick(label: string): void;
	/** The view mode in use. */
	htmlEditorMode(): string;
	htmlEditorChanges(): number;
	htmlEditorSerialize(): Promise<string>;
	/** Widths of the source pane, the divider and the preview pane in the split view. */
	htmlPaneWidths(): { source: number; divider: number; preview: number };
	htmlEditorDispose(): void;
	createCsvEditor(text: string): void;
	csvCell(record: number, column: number): string;
	csvEdit(record: number, column: number, value: string): void;
	csvClick(record: number, column: number): void;
	/** Runs one of the grid's commands through the editor's own menu entries, as the tab's ⋯ menu does. */
	csvToolbar(label: string): void;
	/** What the grid reports for the tab's status bar. */
	csvStatus(): string;
	csvFilter(column: number, query: string): void;
	csvPaste(record: number, column: number, text: string): void;
	csvSerialize(): Promise<string>;
	csvUndo(): Promise<void>;
	csvRedo(): Promise<void>;
	csvRows(): number;
	csvModelValue(record: number, column: number): string;
	csvDispose(): void;
	/**
	 * Opens a CSV file the way a tab does: the editor's changes are the session's, verified by the handler and
	 * written by the coordinator; the "disk" is an in-memory vault holding the text given, and nothing is saved
	 * on its own. The file's own bytes are given for one that is not UTF-8, with the encoding the tab was told to
	 * read it with, if any.
	 */
	createCsvFlow(text: string, bytes?: number[], encoding?: string): void;
	/** Saves the way the tab's “保存” does; `ended` is false when the save did not come to an end. */
	csvFlowSave(): Promise<{ ended: boolean; dirty: boolean; saving: boolean; revision: number; savedRevision: number; events: string[]; disk: string }>;
	/** What is on the "disk", the session's state and what it has said. */
	csvFlowState(): Promise<{ dirty: boolean; revision: number; savedRevision: number; events: string[]; disk: string }>;
	/** Saves as a copy, as the tab's “另存为” does; `bytes` is the copy as it was read back from the disk. */
	csvFlowSaveAs(path: string): Promise<{ ok: boolean; error: string; bytes: number[] }>;
	/** What the note under a long grid says, and the buttons it offers. */
	csvPageNote(): { text: string; buttons: string[] };
	/** Presses one of the buttons under a long grid: “加载更多”, “前一页” or “回到首行”. */
	csvPageButton(label: string): void;
	/** The record the first body row shows, and how many rows the grid shows. */
	csvPage(): { first: number; shown: number };
	/**
	 * Opens a text file the way a tab does, from the bytes of the file and with the encoding the tab was told to
	 * read it with, if any: the handler decodes and makes the editor, the editor's changes are the session's, and
	 * the coordinator saves. The "disk" is an in-memory vault holding the file at its path.
	 */
	openTextFile(bytes: number[], options?: { encoding?: string; path?: string }): Promise<void>;
	/** Saves the way the tab's “保存” does; `ended` is false when the save did not come to an end. */
	textFlowSave(): Promise<{ ended: boolean; dirty: boolean; saving: boolean; revision: number; savedRevision: number; events: string[] }>;
	/** Saves as a copy, as the tab's “另存为” does. */
	textFlowSaveAs(path: string): Promise<{ ok: boolean; error: string }>;
	/** Whether the editor says its text can only be saved as a copy, the session's state, what it has said, and every file on the "disk". */
	textFlowState(): Promise<{ copyOnly: boolean; dirty: boolean; revision: number; savedRevision: number; events: string[]; files: Record<string, number[]> }>;
	textFlowDispose(): void;
	createOffice(kind: OfficeKind, bytesBase64: string, readOnly?: boolean, inFrame?: boolean): Promise<{ ready: boolean; error: string; status: string }>;
	officeExport(): Promise<number[]>;
	/** The Word document exactly as the engine writes it, before anything the document layer adds. */
	officeRawExport(): Promise<number[]>;
	officeChanged(): number;
	/** Whether a cell of the workbook is open to the user's typing, as the mount says of it. */
	officeTyping(): boolean;
	officeStatus(): string;
	officeUndo(): Promise<void>;
	officeRedo(): Promise<void>;
	officeDispose(): void;
	officeXlsxSetC2(value: string): Promise<{ ok: boolean; message: string; version: string }>;
	/** Calls a method of the engine's editor API; the answer is what JSON can carry. */
	officeCall(name: string, args?: unknown[]): Promise<unknown>;
	/** Calls a method of the presentation's handle, as its asynchronous editor gives it; the answer is what JSON can carry. */
	officeHandle(name: string, args?: unknown[]): Promise<unknown>;
	/** Calls a method of the deck the editor shows; the answer is what JSON can carry. */
	officeDeck(method: string, args?: unknown[]): Promise<unknown>;
	/** The deck the editor shows, itself — for a test to hold on to and ask of what JSON cannot carry, as the bytes of a copy of the deck. */
	officeDeckRef(): unknown;
	/** Runs one of the engine's commands in the Word editor and returns what it came to. */
	officeCommand(id: string, args?: unknown): Promise<unknown>;
	/** The engine's state for a command: whether it is enabled, whether it is active, and what it holds. */
	officeCommandState(id: string, args?: unknown): unknown;
	/** Opens other bytes in the running Word editor, as an operation of the plugin's own does. */
	officeLoad(bytes: number[]): Promise<void>;
	/** Opens a Word document through the editor a tab shows, with its own controls; returns once it is on screen. Shown in a frame of the page's own when asked. */
	officeWordOpen(bytesBase64: string, options?: { readOnly?: boolean; author?: string; frame?: boolean }): Promise<{ ready: boolean; error: string }>;
	/** Calls a method of the Word document the editor shows; the answer is what JSON can carry. */
	officeWord(method: string, args?: unknown[]): Promise<unknown>;
	/** Calls a method of the workbook the editor shows; the answer is what JSON can carry. */
	officeBook(method: string, args?: unknown[]): Promise<unknown>;
	/** What the document told the user through the host. */
	officeWarnings(): string[];
	/** What the next request to pick a vault file returns; null for "nothing picked". */
	officePick(bytes: number[] | null): void;
	/** How many times the document asked the user to pick a file. */
	officePicked(): number;
	/** The pages of the open document as the host reads them. */
	officePaging(): { pageCount: number; page: number } | null;
	/** What the open editor's export says of its changes, as a tab hands it to the save coordinator. */
	officeCandidate(): Promise<{ revision: number; changedParts: string[]; writeMode?: string; bytes: number[] }>;
	/** Verifies the open editor's export against the bytes it was opened from, through the handler a tab saves through. */
	officeVerify(): Promise<{ kind: string; reasons: string[] }>;
	/**
	 * Wires the open Word editor to a session and the save coordinator, as a tab does when it opens a file:
	 * the "disk" is an in-memory vault holding the bytes given, the recovery store an in-memory one.
	 */
	officeFlowStart(bytesBase64: string, options?: { author?: string; autoSave?: boolean }): Promise<{ ready: boolean; error: string }>;
	/** Saves the way the tab's “保存” does; `ended` is false when the save did not come to an end. */
	officeFlowSave(): Promise<FlowSave>;
	/** Saves a copy the way “另存为…” does; a copy is only ever created. */
	officeFlowSaveAs(path: string): Promise<{ ok: boolean; error: string; bytes: number[] }>;
	/** Keeps the draft the way the tab does when the page goes or autosave is off. */
	officeFlowCheckpoint(): Promise<void>;
	/** Puts other bytes on the "disk", as another program writing the file would. */
	officeFlowMoveDisk(bytes: number[]): void;
	/** Restores a recovery draft the way “恢复到编辑器” does: a new editor on the draft, the session's one change since. */
	officeFlowRestore(index: number): Promise<{ ready: boolean; error: string }>;
	/** Saves a recovery draft as a copy the way “另存副本” does: verified once more with the declaration it kept, then only ever created. */
	officeFlowEntrySaveAs(index: number, path: string): Promise<{ ok: boolean; error: string; bytes: number[] }>;
	/** The state of the session, the events it sent, the "disk" and the recovery records. */
	officeFlowState(): Promise<FlowState>;
	/**
	 * The vault's own recovery database, which the browser keeps, driven one step at a time. "open" makes the
	 * database as the first version of the plugin left it — records filed under the number that start of the
	 * plugin had given the file; "block" holds a connection the way that version would, without letting go;
	 * "start" opens it with the store as it is now. The rest asks of it.
	 */
	recoveryIndexed(
		op: 'open' | 'block' | 'unblock' | 'start' | 'list' | 'put' | 'mark' | 'move' | 'version' | 'close',
		args?: { name?: string; path?: string; to?: string; id?: string; status?: string; row?: { id: string; fileId: string; path: string; status: string; base: string; content: string; at?: number } },
	): Promise<{ version?: number; ids?: string[]; rows?: Array<{ id: string; status: string; fileId: string; path: string; text: string }>; id?: string }>;
	pdf: PdfApi;
};

declare global {
	interface Window {
		__anyviewHarness: Harness;
		__anyviewErrors: string[];
	}
}

type FlowSave = { ended: boolean; events: string[]; disk: number[]; dirty: boolean; saving: boolean; revision: number; savedRevision: number };
type FlowState = { dirty: boolean; saving: boolean; revision: number; savedRevision: number; events: string[]; disk: number[]; entries: Array<{ status: string; revision: number; bytes: number; declared: string[] | null }> };

window.__anyviewErrors = [];
configureOfficeAssetReader(async (path) => {
	const response = await fetch(`/assets/${path}`);
	if (!response.ok) throw new Error(`asset ${path} missing`);
	return new Uint8Array(await response.arrayBuffer());
});
// The PDF engines read their runtime from the same isolated assets directory.
configurePdfAssetReader(async (path) => {
	const response = await fetch(`/assets/${path}`);
	if (!response.ok) throw new Error(`asset ${path} missing`);
		return new Uint8Array(await response.arrayBuffer());
});
// The project's own stylesheet and the test page's layout are linked by the page itself.
window.addEventListener('error', (event) => {
	window.__anyviewErrors.push(String(event.message));
});
window.addEventListener('unhandledrejection', (event) => {
	window.__anyviewErrors.push(String(event.reason));
});

const events: string[] = [];
let container: HTMLElement | null = null;
let input: HTMLTextAreaElement | null = null;
let editor: TextEditor | null = null;
let editorHost: HTMLElement | null = null;
let editorAbort: AbortController | null = null;
let htmlPreview: HtmlPreview | null = null;
let htmlHost: HTMLElement | null = null;
let htmlAbort: AbortController | null = null;
let htmlResources: Record<string, Uint8Array> = {};
let htmlEditorSession: EditSession | null = null;
let htmlChangeCount = 0;
let csvEditor: CsvEditor | null = null;
let csvHost: HTMLElement | null = null;
let csvAbort: AbortController | null = null;
const CSV_PATH = '资料/销售明细.csv';
/** The editor wired to a session and the save coordinator, as a tab's is, while a test drives the one flow. */
let csvFlow: { registry: SessionRegistry; coordinator: SaveCoordinator; vault: MemoryVault; session: DocumentSession; events: string[] } | null = null;
/** A text file opened as a tab does, for the flow: the handler made the editor, and the "disk" is an in-memory vault. */
let textFlow: {
	coordinator: SaveCoordinator;
	vault: MemoryVault;
	session: DocumentSession;
	editor: EditSession | null;
	host: HTMLElement | null;
	abort: AbortController | null;
	path: string;
	events: string[];
} | null = null;
let officeMount: OfficeMount | null = null;
let officeHost: HTMLElement | null = null;
/** The frames made to show documents in, each with a window of its own; taken away with what was shown in them. */
const frames: HTMLIFrameElement[] = [];

/**
 * The element a document is shown in, made in this document — or, when asked, in a frame of the page's own. A frame has a window of its
 * own, as a tab popped out to a window apart has: the plugin's code runs in this document, and nothing pressed or typed in the frame
 * reaches this document, nor is anything of the frame an instance of this window's classes.
 */
function hostIn(id: string, apart: boolean): HTMLElement {
	if (!apart) {
		const host = document.createElement('div');
		host.id = id;
		document.body.appendChild(host);
		return host;
	}
	const frame = document.createElement('iframe');
	frame.id = `${id}-frame`;
	frame.style.cssText = 'display:block;width:100%;height:96vh;border:0';
	document.body.appendChild(frame);
	frames.push(frame);
	const doc = frame.contentDocument!;
	for (const sheet of ['/styles.css', '/harness.css']) {
		const link = doc.createElement('link');
		link.rel = 'stylesheet';
		link.href = sheet;
		doc.head.appendChild(link);
	}
	const host = doc.createElement('div');
	host.id = id;
	doc.body.appendChild(host);
	return host;
}

/** Lets the stylesheets of the frames arrive, so that what is shown in them is laid out as it is in the page. */
async function framesReady(): Promise<void> {
	for (const frame of frames) {
		const began = performance.now();
		while ((frame.contentDocument?.styleSheets.length ?? 0) < 2 && performance.now() - began < 10_000) await new Promise((resolve) => window.setTimeout(resolve, 50));
	}
}

function takeFrames(): void {
	for (const frame of frames.splice(0)) frame.remove();
}
let officeExporter: (() => Promise<Uint8Array>) | null = null;
/** A Word document opened the way the application opens one: through the editor a tab shows. */
let officeEditor: OfficeEditor | null = null;
let officeAbort: AbortController | null = null;
let officeWarnings: string[] = [];
let officePick: Uint8Array | null | undefined;
let officePicked = 0;
let officeChangeCount = 0;
let officeError = '';

/** The engine's API of whichever Office editor is open: mounted on its own, or through the editor a tab shows. */
function engineOf(): Record<string, unknown> | null {
	if (officeMount) return officeMount.api() as Record<string, unknown> | null;
	const word: WordDocument | null = officeEditor?.word ?? null;
	return word?.engineReady ? (word.engine as unknown as Record<string, unknown>) : null;
}
let officeStatus = '';
const listeners: Array<{ target: EventTarget; type: string; fn: EventListener }> = [];

// ---- The save flow: the Word editor of a tab, its session, the coordinator and the recovery store ----

/** The path the file of the save flow has in its vault. */
const FLOW_PATH = '资料/项目报告.docx';
const FLOW_FILE = 'file:flow';

type SaveFlow = {
	registry: SessionRegistry;
	coordinator: SaveCoordinator;
	vault: MemoryVault;
	recovery: MemoryRecoveryStore;
	/** The bytes the file had when the flow began: what a test restores the "disk" to. */
	opened: Uint8Array;
	session: DocumentSession | null;
	events: string[];
	/** Which start of the application this is: each numbers the files it sees from one again. */
	starts: number;
	/** Whether the session's changes are saved on their own, as they are with the setting on. */
	autoSave: boolean;
};
let flow: SaveFlow | null = null;
let flowStarts = 0;
/** The recovery records of the page, kept from one opening of the file to the next, as the vault's database is from one tab to the next. */
const flowStore = new MemoryRecoveryStore();
/** The vault's own database, in the browser's IndexedDB, while a test drives it. */
let indexed: IndexedDbRecoveryStore | null = null;
let indexedName = '';
/** A connection of the earlier version of the plugin that a test keeps on the database. */
let blocker: IDBDatabase | null = null;

/** How the session of the flow says what happened to it, as the tab's status area shows it. */
function flowNote(event: { kind: string; error?: Error; reasons?: readonly string[]; reason?: string }): string {
	const said = event.error?.message ?? event.reasons?.join('；') ?? event.reason;
	return said ? `${event.kind}: ${said}` : event.kind;
}

/** Ends the session of the flow, when there is one; the records it kept stay for the test to read. */
function flowEnd(): void {
	if (flow?.session) {
		flow.coordinator.disposeSession(flow.session);
		flow.session.close();
	}
	flow = null;
}

/**
 * Opens a Word document through the editor a tab shows, for the flow: the editor's changes are the session's,
 * and a session is made for it when it has none — on the base given, which for a restored draft is what the
 * draft was made from, not the draft. A restored draft is given as the id of its record.
 */
async function flowOpen(
	bytes: Uint8Array,
	base: Snapshot,
	options: { author?: string } | undefined,
	restored: string | null,
): Promise<{ ready: boolean; error: string }> {
	if (!flow) throw new Error('the save flow has not begun');
	const held = flow;
	held.events.push('mount');
	officeChangeCount = 0;
	officeError = '';
	officeWarnings = [];
	officePick = undefined;
	officePicked = 0;
	officeHost = hostIn('office-host', false);
	const abort = new AbortController();
	officeAbort = abort;
	const host = officeHost;
	const editor = new OfficeEditor({
		kind: 'docx',
		bytes,
		host,
		changed: () => {
			officeChangeCount++;
			// The tab's wire: the session is told of the change, and tells the coordinator.
			held.session?.markChanged();
		},
		readOnly: false,
		ctx: {
			host,
			signal: abort.signal,
			warn: (message: string) => { officeWarnings.push(message); },
			author: options?.author ?? '本地用户',
			pickFile: async () => {
				officePicked++;
				const picked = officePick;
				officePick = undefined;
				return picked ? { path: '资料/选中的图片.png', bytes: new Uint8Array(picked) } : null;
			},
		},
	});
	officeEditor = editor;
	const timeout = new Promise<boolean>((resolve) => window.setTimeout(() => resolve(false), 20000));
	const ready = await Promise.race([editor.whenReady().then(() => true), timeout]);
	if (!ready) return { ready: false, error: editor.problem() ?? 'not ready' };
	if (!held.session) {
		// The identity this start of the application gave the file: not the one the start before gave it.
		const fileId = `file-${held.starts}:${FLOW_PATH}`;
		const token = held.registry.acquire(fileId, FLOW_PATH);
		if (!token) return { ready: false, error: '该文件已在另一个标签中编辑' };
		const session = new DocumentSession({
			id: `${fileId}:${Math.random().toString(36).slice(2)}`,
			fileId,
			path: FLOW_PATH,
			format: 'docx',
			base,
			handler: new OfficeHandler('docx'),
			vault: held.vault,
			registry: held.registry,
			token,
			onChanged: () => {
				// Autosave is on, as it is in the vault the report was made in, unless the test has it off.
				if (held.session) held.coordinator.changed(held.session, { autoSave: held.autoSave });
			},
		});
		session.subscribe((event) => held.events.push(flowNote(event)));
		held.session = session;
	}
	const session = held.session;
	if (restored) {
		session.restoreEditor(editor);
		held.coordinator.restoredFrom(session, restored);
	} else session.setEditor(editor);
	editor.setSaveRequested(() => void harnessOfficeFlowSave());
	held.events.push('mounted');
	return { ready: true, error: '' };
}

/** The tab's “保存”: the coordinator is asked for the revision the session is at, and is given time to end or not. */
async function harnessOfficeFlowSave(): Promise<FlowSave> {
	if (!flow) throw new Error('the save flow has no session');
	const held = flow;
	const session = held.session;
	if (!session) throw new Error('the save flow has no session');
	const saving = held.coordinator.save(session, { immediate: true, waitRevision: session.revision(), reason: 'manual' });
	const ended = await Promise.race([saving.then(() => true, () => true), new Promise<boolean>((resolve) => window.setTimeout(() => resolve(false), 8000))]);
	return {
		ended,
		events: [...held.events],
		disk: [...(held.vault.files.get(FLOW_PATH) ?? new Uint8Array(0))],
		dirty: session.dirty(),
		saving: held.coordinator.isSaving(session),
		revision: session.revision(),
		savedRevision: session.savedRevision(),
	};
}

function on(target: EventTarget, type: string, fn: EventListener) {
	target.addEventListener(type, fn);
	listeners.push({ target, type, fn });
}

// ---- PDF ----

const bytesOf = (base64: string): Uint8Array => {
	const text = atob(base64);
	const bytes = new Uint8Array(text.length);
	for (let i = 0; i < text.length; i++) bytes[i] = text.charCodeAt(i);
	return bytes;
};
const settleDelay = (): Promise<void> => new Promise((resolve) => window.setTimeout(resolve, 40));

let pdfEditor: PdfEditor | null = null;
let pdfHost: HTMLElement | null = null;
let pdfAbort: AbortController | null = null;
let pdfChanges = 0;
let pdfWarning = '';
let dialogsAsked = 0;
let lastDialogTitle = '';
let secretTimer = 0;
const asks: Array<DialogValues | null> = [];
const confirms: boolean[] = [];
const secrets: Array<string | null> = [];
const picks: Array<string | null> = [];
const pickable = new Map<string, Uint8Array>();
const created = new Map<string, Uint8Array>();

const viewer = (): PdfViewer => {
	const current = pdfEditor?.viewerOf();
	if (!current) throw new Error('pdf editor has no viewer');
	return current;
};
const settle = async (): Promise<void> => {
	await pdfEditor?.whenReady();
	await viewer().whenIdle();
	await settleDelay();
	await viewer().whenIdle();
};
const pageView = (index: number) => {
	const entry = viewer().pages[index];
	const view = entry ? viewer().view(entry.ref) : undefined;
	if (!view) throw new Error(`page ${index} is not laid out`);
	return view;
};
/** A point in page space (points from the page's top-left) as client coordinates. */
const clientOf = (index: number, point: Point): Point => {
	const view = pageView(index);
	const rect = view.box.getBoundingClientRect();
	const css = viewer().pointToCss(view.entry.ref, point);
	if (!css) throw new Error('page has no transform');
	return { x: rect.left + (css.x * rect.width) / view.cssWidth, y: rect.top + (css.y * rect.height) / view.cssHeight };
};
const pointer = (target: Element, type: string, at: Point): void => {
	target.dispatchEvent(new PointerEvent(type, {
		bubbles: true,
		cancelable: true,
		clientX: at.x,
		clientY: at.y,
		pointerId: 7,
		pointerType: 'mouse',
		button: 0,
		buttons: type === 'pointerup' ? 0 : 1,
		isPrimary: true,
	}));
};
const buttonWithText = (scope: ParentNode, text: string): HTMLElement | null =>
	Array.from(scope.querySelectorAll<HTMLElement>('button')).find((button) => button.textContent === text) ?? null;
const clickButton = (scope: ParentNode, text: string): void => {
	const button = buttonWithText(scope, text);
	if (!button) throw new Error(`button "${text}" not found`);
	button.click();
};
/** An encrypted file asks for its opening secret in the page; queued answers are typed in as they arrive. */
const pumpSecrets = (host: HTMLElement): void => {
	window.clearInterval(secretTimer);
	secretTimer = window.setInterval(() => {
		const input = host.querySelector<HTMLInputElement>('.anyview-pdf-lock-input');
		if (!input || secrets.length === 0) return;
		const value = secrets.shift() ?? null;
		if (value === null) {
			clickButton(host, '取消');
			return;
		}
		input.value = value;
		input.form?.dispatchEvent(new Event('submit', { bubbles: true, cancelable: true }));
	}, 20);
};

/** What Obsidian lets into the workers its windows start: Node's `process`, with its version in it. */
const HOST_NODE_IN_WORKERS =
	'globalThis.process = { type: "worker", versions: { node: "43.8.9", electron: "43.8.9", chrome: "150.0.0.0" }, platform: "darwin", arch: "arm64", env: {}, release: { name: "node" } };\n';
let workersLeaked = false;
let NativeWorker: typeof Worker | null = null;

const pdfApi: PdfApi = {
	leakNodeIntoWorkers() {
		if (workersLeaked) return;
		workersLeaked = true;
		const NativeBlob = window.Blob;
		// Every script a worker is started from is a blob of a string: each is given Node first.
		window.Blob = class extends NativeBlob {
			constructor(parts?: BlobPart[] | null, options?: BlobPropertyBag) {
				const list = parts ?? [];
				super(typeof list[0] === 'string' ? [HOST_NODE_IN_WORKERS + list[0], ...list.slice(1)] : list, options);
			}
		};
	},
	async bareEngineWorker() {
		const { default: source } = await import('@embedpdf/engine/worker-source');
		const Start = NativeWorker ?? window.Worker;
		return new Promise<{ error: string }>((resolve) => {
			const url = URL.createObjectURL(new Blob([source], { type: 'text/javascript' }));
			const started = new Start(url, { type: 'module' });
			const done = (error: string): void => {
				started.terminate();
				URL.revokeObjectURL(url);
				resolve({ error });
			};
			started.onerror = (event) => done(event.message ?? 'error');
			// The worker builds its PDFium module only once it is told where the binary is, and then says whether it came up.
			started.onmessage = (event) => {
				const message = event.data as { kind?: string; error?: unknown } | null;
				if (message?.kind === 'init-error') {
					const reason: unknown = message.error;
					done(typeof reason === 'string' ? reason : reason instanceof Error ? reason.message : 'init-error');
				} else if (message?.kind === 'ready') done('');
			};
			started.postMessage({ kind: 'init', wasmUrl: '/assets/pdf/embedpdf.wasm' });
			window.setTimeout(() => done('no answer'), 15_000);
		});
	},
	failWorkers(fail) {
		if (!NativeWorker) NativeWorker = window.Worker;
		window.Worker = fail
			? (() => {
					throw new Error('worker failed to initialize: RuntimeError: Aborted(started by a test as failing)');
				}) as unknown as typeof Worker
			: NativeWorker;
	},
	async workerNode() {
		return new Promise((resolve) => {
			const url = URL.createObjectURL(new Blob(['postMessage({ process: typeof process, node: typeof process === "object" ? process.versions?.node ?? null : null, type: typeof process === "object" ? process.type ?? null : null });'], { type: 'text/javascript' }));
			const worker = new Worker(url, { type: 'module' });
			worker.onmessage = (event) => {
				worker.terminate();
				URL.revokeObjectURL(url);
				resolve(event.data as { process: string | null; node: string | null; type: string | null });
			};
		});
	},
	async open(base64, options = {}) {
		this.dispose();
		pdfChanges = 0;
		pdfWarning = '';
		dialogsAsked = 0;
		lastDialogTitle = '';
		asks.length = 0;
		confirms.length = 0;
		// Secrets are not cleared here: a test queues them before calling open().
		picks.length = 0;
		created.clear();
		pdfHost = hostIn('pdf-host', options.frame ?? false);
		await framesReady();
		pdfAbort = new AbortController();
		const host = pdfHost;
		pdfEditor = new PdfEditor({
			bytes: bytesOf(base64),
			path: options.path ?? '资料/合同.pdf',
			host,
			readOnly: options.readOnly ?? false,
			ctx: {
				host,
				signal: pdfAbort.signal,
				warn: (message) => {
					pdfWarning = message;
				},
				resourceHost: { readLocal: async () => null, allowRemote: false, mobile: options.mobile ?? false },
			},
			changed: () => {
				pdfChanges++;
			},
			services: {
				ask: async (request) => {
					dialogsAsked++;
					lastDialogTitle = request.title;
					return asks.length > 0 ? (asks.shift() ?? null) : null;
				},
				confirm: async (request) => {
					dialogsAsked++;
					lastDialogTitle = request.title;
					return confirms.length > 0 ? (confirms.shift() ?? false) : false;
				},
				pickFile: async () => {
					const next = picks.length > 0 ? picks.shift() : null;
					const file = next ? pickable.get(next) : undefined;
					return next && file ? { path: next, bytes: file } : null;
				},
				createFile: async (path, bytes) => {
					if (created.has(path)) throw new Error('目标文件已存在');
					created.set(path, bytes.slice(0));
					return path;
				},
			},
		});
		pumpSecrets(host);
		await pdfEditor.whenReady();
		window.clearInterval(secretTimer);
		const failure = pdfEditor.failureOf();
		if (failure) {
			return { ready: false, error: messageOf(failure), status: '', pages: 0 };
		}
		await settle();
		return { ready: true, error: '', status: viewer().statusEl.textContent ?? '', pages: viewer().pages.length };
	},
	dispose() {
		window.clearInterval(secretTimer);
		pdfEditor?.dispose();
		pdfEditor = null;
		pdfAbort?.abort();
		pdfAbort = null;
		pdfHost?.remove();
		pdfHost = null;
		takeFrames();
	},
	async idle() {
		await settle();
	},
	state() {
		const current = viewer();
		return {
			pages: current.pages.length,
			current: current.currentPage,
			tool: current.tool,
			panel: current.panel,
			status: current.statusEl.textContent ?? '',
			images: current.pageViews().map((view) => ({
				index: view.entry.index,
				shown: view.img.naturalWidth > 0,
				width: view.img.naturalWidth,
				height: view.img.naturalHeight,
			})),
			hits: current.hits.length,
			mounted: current.pageViews().filter((view) => view.img.naturalWidth > 0).length,
		};
	},
	answer(values) {
		asks.push(values);
	},
	confirm(ok) {
		confirms.push(ok);
	},
	pickable(path, base64) {
		pickable.set(path, bytesOf(base64));
	},
	pick(path) {
		picks.push(path);
	},
	created() {
		return [...created].map(([path, bytes]) => ({ path, size: bytes.length }));
	},
	async createdBytes(path) {
		return [...(created.get(path) ?? [])];
	},
	warnings() {
		return pdfWarning ? [pdfWarning] : [];
	},
	dialogsAsked() {
		return dialogsAsked;
	},
	lastDialogTitle() {
		return lastDialogTitle;
	},
	secret(value) {
		secrets.push(value);
	},
	async search(text) {
		await viewer().search(text);
		return viewer().hits.length;
	},
	async stepHit(direction) {
		await viewer().stepHit(direction);
	},
	async charIndex(pageIndex, point) {
		const entry = viewer().pages[pageIndex];
		if (!entry) return null;
		const layout = await viewer().layout(entry.ref);
		return layout.charAt(point);
	},
	selectionRange() {
		const selection = viewer().selection;
		return selection ? { page: viewer().pageIndexOf(selection.ref), start: selection.range.start, count: selection.range.count } : null;
	},
	selectionBoxes(pageIndex) {
		return pageView(pageIndex).box.querySelectorAll('.anyview-pdf-selection-box').length;
	},
	hitPage() {
		const hit = viewer().hits[viewer().currentHit];
		return hit ? viewer().pageIndexOf(hit.page) : -1;
	},
	toolDisabled(name) {
		const button = pdfHost?.querySelector<HTMLButtonElement>(`[data-tool="${name}"]`);
		if (!button) throw new Error(`tool button ${name} missing`);
		return button.disabled;
	},
	async hitHighlight() {
		await viewer().highlightCurrentHit();
		await settle();
	},
	hitRect() {
		const node = pdfHost?.querySelector<HTMLElement>('.anyview-pdf-hit.is-current');
		if (!node) return null;
		const rect = node.getBoundingClientRect();
		return { x: rect.left, y: rect.top, width: rect.width, height: rect.height };
	},
	tool(name) {
		viewer().setTool(name as never);
	},
	clickTool(name) {
		const button = pdfHost?.querySelector<HTMLButtonElement>(`[data-tool="${name}"]`);
		if (!button) throw new Error(`tool button ${name} missing`);
		button.click();
	},
	clickAction(label) {
		const button = pdfHost?.querySelector<HTMLButtonElement>(`[data-action="${label}"]`);
		if (!button) throw new Error(`action button ${label} missing`);
		button.click();
	},
	goTo(index) {
		viewer().goToPage(index);
	},
	zoom(value) {
		viewer().setZoom(value as never);
	},
	rotateView() {
		viewer().rotateView();
	},
	panel(name) {
		viewer().openPanel(name as never);
	},
	drag(points, options = {}) {
		const index = options.pageIndex ?? 0;
		const box = pageView(index).box;
		const target = options.target ? box.querySelector<HTMLElement>(options.target) : box;
		if (!target) throw new Error(`drag target ${options.target ?? 'page'} missing`);
		const at = points.map((point) => clientOf(index, point));
		pointer(target, 'pointerdown', at[0]!);
		const steps = options.steps ?? 6;
		for (let segment = 0; segment < at.length - 1; segment++) {
			const from = at[segment]!;
			const to = at[segment + 1]!;
			for (let step = 1; step <= steps; step++) {
				pointer(box, 'pointermove', { x: from.x + ((to.x - from.x) * step) / steps, y: from.y + ((to.y - from.y) * step) / steps });
			}
		}
		pointer(box, 'pointerup', at[at.length - 1]!);
	},
	click(point, options = {}) {
		this.drag([point], options);
	},
	async selectedText() {
		return viewer().selectedText();
	},
	annotations() {
		const current = viewer();
		return current.annotations
			.filter((annotation) => annotation.subtype !== 'popup' && annotation.subtype !== 'link')
			.map((annotation) => {
				const record = annotation as unknown as { contents: string | null; color: string | null; opacity: number | null; reply?: { to?: unknown } | null };
				return {
					page: current.pageIndexOf(annotation.page),
					subtype: annotation.subtype,
					contents: record.contents,
					rect: annotation.rect,
					color: record.color,
					opacity: record.opacity,
					reply: !!record.reply?.to,
				};
			});
	},
	annotRects(pageIndex) {
		return Array.from(pageView(pageIndex).box.querySelectorAll<HTMLElement>('.anyview-pdf-annot-hit')).map((node) => {
			const rect = node.getBoundingClientRect();
			return { subtype: node.dataset.subtype ?? '', x: rect.left, y: rect.top, width: rect.width, height: rect.height };
		});
	},
	annotAction(label) {
		const bar = pdfHost?.querySelector<HTMLElement>('.anyview-pdf-propbar');
		if (!bar) throw new Error('annotation bar missing');
		clickButton(bar, label);
	},
	annotContents(value) {
		const area = pdfHost?.querySelector<HTMLTextAreaElement>('.anyview-pdf-annot-contents');
		if (!area) throw new Error('annotation contents box missing');
		area.value = value;
		area.dispatchEvent(new Event('change', { bubbles: true }));
	},
	selectedAnnotation() {
		const outline = pdfHost?.querySelector<HTMLElement>('.anyview-pdf-annot-outline');
		return outline ? 'selected' : '';
	},
	fields() {
		return (viewer().forms?.fields ?? []).map((field) => {
			const value = field.kind === 'text' || field.kind === 'combobox' || field.kind === 'radio'
				? field.value
				: field.kind === 'checkbox' ? String(field.checked) : field.kind === 'listbox' ? field.selectedValues.join(',') : '';
			return { name: field.name, kind: field.kind, value, required: field.required, readOnly: field.readOnly, widgets: (field as { widgets: unknown[] }).widgets.length };
		});
	},
	setField(name, value) {
		const controls = Array.from(pdfHost?.querySelectorAll<HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement>(`.anyview-pdf-field-control[data-field="${name}"]`) ?? []);
		const control = controls.find((item) => item instanceof HTMLInputElement && item.type === 'radio' ? item.value === value : true);
		if (!control) throw new Error(`field control ${name} missing`);
		if (control instanceof HTMLInputElement && (control.type === 'checkbox' || control.type === 'radio')) {
			control.click();
			return;
		}
		control.value = value;
		control.dispatchEvent(new Event('input', { bubbles: true }));
		control.dispatchEvent(new Event('change', { bubbles: true }));
	},
	typeField(name, value) {
		const control = pdfHost?.querySelector<HTMLInputElement | HTMLTextAreaElement>(`.anyview-pdf-field-control[data-field="${name}"]`);
		if (!control) throw new Error(`field control ${name} missing`);
		control.focus();
		control.value = value;
		control.dispatchEvent(new Event('input', { bubbles: true }));
	},
	fieldWidgets(name) {
		const current = viewer();
		const field = current.forms?.fields.find((item) => item.name === name);
		if (!field) return [];
		const numbers = new Set(((field as unknown as { widgets: Array<{ objectNumber: number }> }).widgets).map((widget) => widget.objectNumber));
		return (current.forms?.widgets ?? [])
			.filter((widget) => numbers.has((widget as { objectNumber?: number }).objectNumber ?? -1))
			.map((widget) => widget.rect)
			.map((rect) => ({ x: rect.x, y: rect.y, width: rect.width, height: rect.height }));
	},
	async sampleImage(pageIndex, point) {
		const view = pageView(pageIndex);
		await view.img.decode().catch(() => undefined);
		const canvas = document.createElement('canvas');
		canvas.width = view.img.naturalWidth;
		canvas.height = view.img.naturalHeight;
		const context = canvas.getContext('2d');
		if (!context) throw new Error('no 2d context');
		context.drawImage(view.img, 0, 0);
		const pixel = viewer().transformOf(view.entry.ref)?.pageToPixels(point);
		if (!pixel) throw new Error('page has no transform');
		const x = Math.max(0, Math.min(canvas.width - 1, Math.round(pixel.x)));
		const y = Math.max(0, Math.min(canvas.height - 1, Math.round(pixel.y)));
		return [...context.getImageData(x, y, 1, 1).data];
	},
	fieldControl(name) {
		const wrap = pdfHost?.querySelector<HTMLElement>(`.anyview-pdf-field[data-field="${name}"]`);
		const control = wrap?.querySelector<HTMLInputElement | HTMLSelectElement | HTMLTextAreaElement>('.anyview-pdf-field-control');
		if (!wrap || !control) throw new Error(`field control ${name} missing`);
		return { disabled: (control as HTMLInputElement).disabled, value: control.value, required: wrap.hasAttribute('data-required') };
	},
	fieldAction(name, label) {
		viewer().openPanel('forms');
		const row = pdfHost?.querySelector<HTMLElement>(`[data-field-row="${name}"]`);
		if (!row) throw new Error(`field row ${name} missing`);
		clickButton(row, label);
	},
	pageList() {
		return viewer().pages.map((entry) => ({ index: entry.index, rotation: entry.rotation, width: entry.width, height: entry.height }));
	},
	pageSelect(indices) {
		viewer().openPanel('pages');
		for (const row of Array.from(pdfHost?.querySelectorAll<HTMLElement>('.anyview-pdf-thumb') ?? [])) {
			const box = row.querySelector<HTMLInputElement>('.anyview-pdf-thumb-check');
			if (!box) continue;
			box.checked = indices.includes(Number(row.dataset.pageIndex));
			box.dispatchEvent(new Event('change', { bubbles: true }));
		}
	},
	pageAction(label) {
		const button = pdfHost?.querySelector<HTMLButtonElement>(`[data-page-action="${label}"]`);
		if (!button) throw new Error(`page action ${label} missing`);
		button.click();
	},
	pageNotice() {
		return Array.from(pdfHost?.querySelectorAll('[data-panel="pages"] .anyview-pdf-notice') ?? []).map((node) => node.textContent ?? '').join('|');
	},
	outline() {
		viewer().openPanel('outline');
		return Array.from(pdfHost?.querySelectorAll('.anyview-pdf-outline-item') ?? []).map((node) => node.textContent ?? '');
	},
	outlineClick(title) {
		viewer().openPanel('outline');
		const item = Array.from(pdfHost?.querySelectorAll<HTMLElement>('.anyview-pdf-outline-item') ?? []).find((node) => node.textContent === title);
		if (!item) throw new Error(`outline item ${title} missing`);
		item.click();
	},
	objects() {
		return Array.from(pdfHost?.querySelectorAll<HTMLElement>('.anyview-pdf-object-chip') ?? []).map((chip) => ({
			index: Number(chip.dataset.chip),
			kind: chip.dataset.kind ?? '',
			text: chip.textContent ?? '',
		}));
	},
	contentAction(label) {
		const direct = pdfHost?.querySelector<HTMLButtonElement>(`[data-content-action="${label}"]`);
		if (direct) {
			direct.click();
			return;
		}
		const scope = pdfHost?.querySelector('.anyview-pdf-object-details') ?? pdfHost;
		if (!scope) throw new Error('content panel missing');
		clickButton(scope, label);
	},
	status() {
		return viewer().statusEl.textContent ?? '';
	},
	async bytes() {
		if (!pdfEditor) throw new Error('pdf editor missing');
		const candidate = await pdfEditor.serialize();
		return { ...candidate, bytes: [...candidate.bytes] };
	},
	async undo() {
		await pdfEditor?.undo();
		await settle();
	},
	async redo() {
		await pdfEditor?.redo();
		await settle();
	},
	changes() {
		return pdfChanges;
	},
	async verify(base64) {
		if (!pdfEditor) throw new Error('pdf editor missing');
		const base: Snapshot = { id: 'base', path: '资料/合同.pdf', format: 'pdf', bytes: bytesOf(base64), hash: 'base' };
		const candidate = await pdfEditor.serialize();
		const verdict = await new PdfHandler().verify(base, candidate);
		return { kind: verdict.kind, reasons: 'reasons' in verdict ? [...verdict.reasons] : [] };
	},
	async preview(base64) {
		this.dispose();
		const host = document.createElement('div');
		host.id = 'pdf-host';
		host.className = 'is-preview';
		document.body.appendChild(host);
		pdfHost = host;
		pdfAbort = new AbortController();
		pumpSecrets(host);
		try {
			const editor = await new PdfHandler().preview(
				{ id: 'preview', path: '资料/合同.pdf', format: 'pdf', bytes: bytesOf(base64), hash: 'preview' },
				{
					host,
					signal: pdfAbort.signal,
					warn: () => undefined,
					resourceHost: { readLocal: async () => null, allowRemote: false, mobile: false },
				},
				'preview',
			);
			if (!(editor instanceof PdfEditor)) return { ok: false, error: 'handler returned another display type', toolsDisabled: true };
			pdfEditor = editor;
			await editor.whenReady();
			window.clearInterval(secretTimer);
			const failure = editor.failureOf();
			if (failure) return { ok: false, error: messageOf(failure), toolsDisabled: true };
			await settle();
			return { ok: true, error: '', toolsDisabled: this.toolDisabled('highlight') };
		} catch (error) {
			return { ok: false, error: messageOf(error), toolsDisabled: true };
		}
	},
};

window.__anyviewHarness = {
	create() {
		this.editorDispose();
		this.destroy();
		container = document.createElement('div');
		container.id = 'harness-root';
		input = document.createElement('textarea');
		input.id = 'harness-input';
		input.dataset.testid = 'text-input';
		input.spellcheck = false;
		input.autocapitalize = 'off';
		input.setAttribute('autocorrect', 'off');
		container.appendChild(input);
		document.body.appendChild(container);
		on(input, 'focus', () => events.push('focus'));
		on(input, 'keydown', (event) => {
			const keyboard = event as KeyboardEvent;
			if (keyboard.key === 'Enter') events.push('enter');
		});
		on(input, 'compositionstart', () => events.push('compositionstart'));
		on(input, 'compositionend', () => events.push('compositionend'));
		on(input, 'input', () => events.push('input'));
	},
	destroy() {
		for (const { target, type, fn } of listeners.splice(0)) {
			target.removeEventListener(type, fn);
		}
		container?.remove();
		container = null;
		input = null;
	},
	events() {
		return [...events];
	},
	hash(text: string) {
		return sha256Hex(compactBytes(new TextEncoder().encode(text)));
	},
	value() {
		return input?.value ?? '';
	},
	createEditor(text: string, code = false) {
		this.editorDispose();
		editorHost = document.createElement('div');
		editorHost.id = 'editor-host';
		document.body.appendChild(editorHost);
		editorAbort = new AbortController();
		const decoded: DecodedText = {
			text,
			encoding: 'utf-8',
			bom: new Uint8Array(0),
			canEncode: true,
			ambiguous: false,
		};
		editor = new TextEditor({
			host: editorHost,
			decoded,
			code,
			changed: () => events.push('change'),
			wrap: true,
			signal: editorAbort.signal,
		});
	},
	editorValue() {
		const area = editorHost?.querySelector('textarea');
		return area?.value ?? '';
	},
	editorRevision() {
		return editor?.revision() ?? -1;
	},
	async editorUndo() {
		await editor?.undo();
	},
	async editorRedo() {
		await editor?.redo();
	},
	async editorFlush() {
		await editor?.flushInput();
	},
	async editorBytes() {
		const candidate = await editor?.serialize();
		return candidate ? [...candidate.bytes] : [];
	},
	editorStatus() {
		return (editor ?? textFlow?.editor)?.statusParts?.().join(' · ') ?? '';
	},
	/** Runs one of the text editor's ⋯ menu entries, as the tab's own menu does. */
	editorMenu(label: string) {
		const item = (editor ?? textFlow?.editor)?.menuItems?.().find((one) => one.title === label);
		if (!item) throw new Error(`missing menu entry ${label}`);
		item.run();
	},
	editorDispose() {
		editor?.dispose();
		editor = null;
		editorAbort?.abort();
		editorAbort = null;
		editorHost?.remove();
		editorHost = null;
	},
	type(text: string) {
		const area = editorHost?.querySelector('textarea');
		if (!area) throw new Error('editor not mounted');
		area.focus();
		area.setSelectionRange(area.value.length, area.value.length);
		area.value += text;
		area.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertText', data: text }));
	},
	async createHtmlPreview(source: string, resources: Record<string, string> = {}) {
		this.htmlDispose();
		const decodedResources: Record<string, Uint8Array> = {};
		for (const [path, base64] of Object.entries(resources)) {
			const text = atob(base64);
			const bytes = new Uint8Array(text.length);
			for (let i = 0; i < text.length; i++) bytes[i] = text.charCodeAt(i);
			decodedResources[path] = bytes;
		}
		htmlResources = decodedResources;
		htmlHost = document.createElement('div');
		htmlHost.id = 'html-host';
		document.body.appendChild(htmlHost);
		htmlAbort = new AbortController();
		htmlPreview = new HtmlPreview(htmlHost, {
			ctx: {
				host: htmlHost,
				signal: htmlAbort.signal,
				warn: (message) => events.push(`warn:${message}`),
				resourceHost: {
					readLocal: async (path) => htmlResources[path] ?? null,
					allowRemote: false,
					mobile: false,
				},
			},
			basePath: '资料/交互.html',
			mobile: false,
		});
		await htmlPreview.update(source);
	},
	async updateHtmlPreview(source: string) {
		await htmlPreview?.update(source);
	},
	htmlText(selector: string) {
		const iframe = htmlHost?.querySelector('iframe');
		const element = iframe?.contentDocument?.querySelector(selector);
		return element?.textContent ?? '';
	},
	htmlValue(selector: string) {
		const iframe = htmlHost?.querySelector('iframe');
		const element = iframe?.contentDocument?.querySelector(selector) as HTMLInputElement | HTMLSelectElement | null;
		return element?.value ?? null;
	},
	htmlClick(selector: string) {
		const iframe = htmlHost?.querySelector('iframe');
		const element = iframe?.contentDocument?.querySelector(selector);
		(element as HTMLElement | null)?.click();
	},
	htmlAttr(selector: string, name: string) {
		const iframe = htmlHost?.querySelector('iframe');
		const element = iframe?.contentDocument?.querySelector(selector);
		return element?.getAttribute(name) ?? null;
	},
	htmlCount(selector: string) {
		const iframe = htmlHost?.querySelector('iframe');
		return iframe?.contentDocument?.querySelectorAll(selector).length ?? 0;
	},
	htmlStatus() {
		return htmlHost?.querySelector('.anyview-status')?.textContent ?? '';
	},
	htmlDiagnostics() {
		return htmlPreview?.diagnostics() ?? [];
	},
	htmlDispose() {
		htmlPreview?.dispose();
		htmlPreview = null;
		htmlAbort?.abort();
		htmlAbort = null;
		htmlHost?.remove();
		htmlHost = null;
	},
	async createHtmlEditor(source: string, options: { mobile?: boolean } = {}) {
		this.htmlEditorDispose();
		this.htmlDispose();
		htmlHost = document.createElement('div');
		htmlHost.id = 'html-host';
		document.body.appendChild(htmlHost);
		htmlAbort = new AbortController();
		htmlChangeCount = 0;
		const bytes = new TextEncoder().encode(source);
		const file: Snapshot = { id: 'html', path: '资料/交互.html', format: 'html', bytes, hash: sha256Hex(bytes) };
		htmlEditorSession = await new HtmlHandler().edit(
			file,
			{
				host: htmlHost,
				signal: htmlAbort.signal,
				warn: (message) => events.push(`warn:${message}`),
				resourceHost: { readLocal: async () => null, allowRemote: false, mobile: options.mobile ?? false },
			},
			() => { htmlChangeCount += 1; },
		);
	},
	htmlEditorSource() {
		return htmlHost?.querySelector('textarea')?.value ?? '';
	},
	htmlEditorReplace(text: string) {
		const area = htmlHost?.querySelector('textarea');
		if (!area) throw new Error('source editor not mounted');
		area.focus();
		area.value = text;
		area.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertText', data: text }));
	},
	htmlEditorClick(label: string) {
		const editor = htmlEditorSession as HtmlEditor | null;
		const item = editor?.menuItems().find((one) => one.title === label || (label === '源码' && one.title === '源码视图'));
		if (!item) throw new Error(`HTML menu entry "${label}" missing`);
		item.run();
	},
	htmlEditorMode() {
		const mode = (htmlEditorSession as HtmlEditor | null)?.currentMode();
		return mode === 'source' ? '源码' : mode === 'preview' ? '预览' : mode === 'split' ? '并排' : '';
	},
	htmlEditorChanges() {
		return htmlChangeCount;
	},
	async htmlEditorSerialize() {
		const candidate: Candidate | undefined = await htmlEditorSession?.serialize();
		return candidate ? new TextDecoder().decode(candidate.bytes) : '';
	},
	htmlPaneWidths() {
		const width = (selector: string) => htmlHost?.querySelector(selector)?.getBoundingClientRect().width ?? 0;
		return { source: width('.anyview-html-source'), divider: width('.anyview-html-divider'), preview: width('.anyview-html-preview-host') };
	},
	htmlEditorDispose() {
		htmlEditorSession?.dispose();
		htmlEditorSession = null;
		htmlAbort?.abort();
		htmlAbort = null;
		htmlHost?.remove();
		htmlHost = null;
	},
	createCsvEditor(text: string) {
		this.csvDispose();
		csvHost = document.createElement('div');
		csvHost.id = 'csv-host';
		document.body.appendChild(csvHost);
		csvAbort = new AbortController();
		const decoded: DecodedText = {
			text,
			encoding: 'utf-8',
			bom: new Uint8Array(0),
			canEncode: true,
			ambiguous: false,
		};
		csvEditor = new CsvEditor({
			host: csvHost,
			decoded,
			model: CsvModel.fromText(text),
			changed: () => events.push('csv-change'),
			signal: csvAbort.signal,
		});
	},
	csvCell(record: number, column: number) {
		const cell = csvHost?.querySelector(`[data-record="${record}"][data-column="${column}"]`);
		return cell?.textContent ?? '';
	},
	csvEdit(record: number, column: number, value: string) {
		const cell = csvHost?.querySelector(`[data-record="${record}"][data-column="${column}"]`);
		if (!cell) throw new Error('missing cell');
		this.csvClick(record, column);
		cell.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }));
		const area = cell.querySelector('textarea');
		if (!area) throw new Error('cell editor not opened');
		area.value = value;
		area.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }));
	},
	csvClick(record: number, column: number) {
		const cell = csvHost?.querySelector(`[data-record="${record}"][data-column="${column}"]`);
		if (!cell) throw new Error('missing cell');
		cell.dispatchEvent(new MouseEvent('click', { bubbles: true }));
	},
	csvToolbar(label: string) {
		const aliases: Record<string, string> = { 升序: '按此列升序（仅显示）', 降序: '按此列降序（仅显示）' };
		const item = csvEditor?.menuItems().find((one) => one.title === (aliases[label] ?? label));
		if (!item) throw new Error(`missing menu entry ${label}`);
		item.run();
	},
	csvStatus() {
		return csvEditor?.statusParts().join(' · ') ?? '';
	},
	csvFilter(column: number, query: string) {
		const inputs = csvHost?.querySelectorAll('.anyview-csv-filter') ?? [];
		const input = inputs[column];
		if (!(input instanceof HTMLInputElement)) throw new Error('filter row is not visible');
		input.value = query;
		input.dispatchEvent(new InputEvent('input', { bubbles: true }));
	},
	csvPaste(record: number, column: number, text: string) {
		this.csvClick(record, column);
		const cell = csvHost?.querySelector(`[data-record="${record}"][data-column="${column}"]`);
		if (!cell) throw new Error('missing cell');
		const data = new DataTransfer();
		data.setData('text/plain', text);
		cell.dispatchEvent(new ClipboardEvent('paste', { bubbles: true, clipboardData: data }));
		const confirm = Array.from(csvHost?.querySelectorAll('button') ?? [])
			.find((item) => item.textContent === '粘贴');
		if (!confirm) throw new Error('paste confirmation not shown');
		confirm.click();
	},
	async csvSerialize() {
		const candidate = await csvEditor?.serialize();
		return candidate ? new TextDecoder().decode(candidate.bytes) : '';
	},
	async csvUndo() {
		await csvEditor?.undo();
	},
	async csvRedo() {
		await csvEditor?.redo();
	},
	csvRows() {
		return csvHost?.querySelectorAll('tbody tr').length ?? 0;
	},
	csvModelValue(record: number, column: number) {
		const model = (csvEditor as unknown as { model: { value(r: number, c: number): string } }).model;
		return model?.value(record, column) ?? 'missing';
	},
	csvDispose() {
		csvEditor?.dispose();
		csvEditor = null;
		if (csvFlow) {
			csvFlow.coordinator.disposeSession(csvFlow.session);
			csvFlow.session.close();
			csvFlow.coordinator.dispose();
			csvFlow = null;
		}
		csvAbort?.abort();
		csvAbort = null;
		csvHost?.remove();
		csvHost = null;
	},
	createCsvFlow(text: string, fileBytes?: number[], encoding?: string) {
		this.csvDispose();
		csvHost = document.createElement('div');
		csvHost.id = 'csv-host';
		document.body.appendChild(csvHost);
		csvAbort = new AbortController();
		const decoded: DecodedText = fileBytes
			? decodeOrThrow(new Uint8Array(fileBytes), encoding).decoded
			: {
				text,
				encoding: 'utf-8',
				bom: new Uint8Array(0),
				canEncode: true,
				ambiguous: false,
			};
		const bytes = fileBytes ? new Uint8Array(fileBytes) : new TextEncoder().encode(text);
		const shown = decoded.text;
		const base: Snapshot = { id: `csv:${sha256Hex(bytes).slice(0, 12)}`, path: CSV_PATH, format: 'csv', bytes, hash: sha256Hex(bytes) };
		const registry = new SessionRegistry();
		const token = registry.acquire(`file:${CSV_PATH}`, CSV_PATH);
		if (!token) throw new Error('cannot acquire the test token');
		const held: NonNullable<typeof csvFlow> = {
			registry,
			coordinator: null!,
			vault: new MemoryVault({ [CSV_PATH]: bytes }),
			session: null!,
			events: [],
		};
		csvFlow = held;
		held.coordinator = new SaveCoordinator({ recovery: flowStore, debounceMs: 800, checkpointMs: 10_000 });
		const session = new DocumentSession({
			id: `file:${CSV_PATH}:flow`,
			fileId: `file:${CSV_PATH}`,
			path: CSV_PATH,
			format: 'csv',
			base,
			handler: new CsvHandler(),
			vault: held.vault,
			registry,
			token,
			// Nothing is saved on its own: the test asks for each save, as the tab's “保存” does.
			onChanged: () => undefined,
		});
		session.subscribe((event) => held.events.push(flowNote(event)));
		held.session = session;
		csvEditor = new CsvEditor({
			host: csvHost,
			decoded,
			model: CsvModel.fromText(shown),
			// The tab's wire: the session is told of the change, and tells the coordinator.
			changed: () => session.markChanged(),
			signal: csvAbort.signal,
		});
		session.setEditor(csvEditor);
		csvEditor.setSaveRequested(() => void this.csvFlowSave());
	},
	async csvFlowSaveAs(path) {
		if (!csvFlow) throw new Error('the CSV flow has not begun');
		try {
			const made = await csvFlow.coordinator.saveAs(csvFlow.session, path);
			return { ok: true, error: '', bytes: Array.from(made.bytes) };
		} catch (error) {
			return { ok: false, error: error instanceof Error ? error.message : String(error), bytes: [] };
		}
	},
	async csvFlowSave() {
		if (!csvFlow) throw new Error('the CSV flow has not begun');
		const held = csvFlow;
		const session = held.session;
		const saving = held.coordinator.save(session, { immediate: true, waitRevision: session.revision(), reason: 'manual' });
		const ended = await Promise.race([saving.then(() => true, () => true), new Promise<boolean>((resolve) => window.setTimeout(() => resolve(false), 8000))]);
		return {
			ended,
			events: [...held.events],
			disk: held.vault.text(CSV_PATH),
			dirty: session.dirty(),
			saving: held.coordinator.isSaving(session),
			revision: session.revision(),
			savedRevision: session.savedRevision(),
		};
	},
	async csvFlowState() {
		if (!csvFlow) throw new Error('the CSV flow has not begun');
		const session = csvFlow.session;
		return {
			dirty: session.dirty(),
			revision: session.revision(),
			savedRevision: session.savedRevision(),
			events: [...csvFlow.events],
			disk: csvFlow.vault.text(CSV_PATH),
		};
	},
	async openTextFile(bytes, options = {}) {
		this.textFlowDispose();
		const path = options.path ?? '文本/简体中文GB18030.txt';
		const data = new Uint8Array(bytes);
		const registry = new SessionRegistry();
		const token = registry.acquire(`file:${path}`, path);
		if (!token) throw new Error('cannot acquire the test token');
		const held: NonNullable<typeof textFlow> = {
			coordinator: new SaveCoordinator({ recovery: flowStore, debounceMs: 800, checkpointMs: 10_000 }),
			vault: new MemoryVault({ [path]: data }),
			session: null!,
			editor: null,
			host: null,
			abort: null,
			path,
			events: [],
		};
		textFlow = held;
		const base: Snapshot = { id: `text:${sha256Hex(data).slice(0, 12)}`, path, format: 'text', bytes: data, hash: sha256Hex(data) };
		const session = new DocumentSession({
			id: `file:${path}:flow`,
			fileId: `file:${path}`,
			path,
			format: 'text',
			base,
			handler: new TextHandler(),
			vault: held.vault,
			registry,
			token,
			// Nothing is saved on its own: the test asks for each save, as the tab's “保存” does.
			onChanged: () => undefined,
		});
		session.subscribe((event) => held.events.push(flowNote(event)));
		held.session = session;
		const host = document.createElement('div');
		host.id = 'text-flow-host';
		document.body.appendChild(host);
		const abort = new AbortController();
		held.host = host;
		held.abort = abort;
		// As the tab does: the handler is given the file and what the tab knows, and the status is told what it warns.
		const editor = await new TextHandler().edit(
			base,
			{ host, signal: abort.signal, warn: (message: string) => held.events.push(`warning: ${message}`), encoding: options.encoding },
			() => session.markChanged(),
		);
		held.editor = editor;
		session.setEditor(editor);
		// The tab's wires: its “保存”, and its way to a copy where the editor has a control for it.
		(editor as EditSession & { setSaveRequested(fn: () => void): void }).setSaveRequested(() => void this.textFlowSave());
		(editor as EditSession & { setCopyRequested?(fn: () => void): void }).setCopyRequested?.(() => held.events.push('copy asked'));
	},
	async textFlowSave() {
		if (!textFlow) throw new Error('the text flow has not begun');
		const held = textFlow;
		const session = held.session;
		if (session.copyOnly()) {
			// As the tab's “保存”: what can only be saved as a copy is not saved to its file, and nothing is said; the copy is what is offered.
			held.events.push('save: a copy is what can be saved');
			return { ended: true, dirty: session.dirty(), saving: false, revision: session.revision(), savedRevision: session.savedRevision(), events: [...held.events] };
		}
		const saving = held.coordinator.save(session, { immediate: true, waitRevision: session.revision(), reason: 'manual' });
		const ended = await Promise.race([saving.then(() => true, () => true), new Promise<boolean>((resolve) => window.setTimeout(() => resolve(false), 8000))]);
		return {
			ended,
			dirty: session.dirty(),
			saving: held.coordinator.isSaving(session),
			revision: session.revision(),
			savedRevision: session.savedRevision(),
			events: [...held.events],
		};
	},
	async textFlowSaveAs(path) {
		if (!textFlow) throw new Error('the text flow has not begun');
		try {
			await textFlow.coordinator.saveAs(textFlow.session, path);
			return { ok: true, error: '' };
		} catch (error) {
			return { ok: false, error: error instanceof Error ? error.message : String(error) };
		}
	},
	async textFlowState() {
		if (!textFlow) throw new Error('the text flow has not begun');
		const session = textFlow.session;
		return {
			copyOnly: session.copyOnly(),
			dirty: session.dirty(),
			revision: session.revision(),
			savedRevision: session.savedRevision(),
			events: [...textFlow.events],
			files: Object.fromEntries(Array.from(textFlow.vault.files, ([path, bytes]) => [path, Array.from(bytes)])),
		};
	},
	textFlowDispose() {
		if (!textFlow) return;
		const held = textFlow;
		textFlow = null;
		held.coordinator.disposeSession(held.session);
		held.session.close();
		held.coordinator.dispose();
		held.editor?.dispose();
		held.abort?.abort();
		held.host?.remove();
	},
	csvPageNote() {
		const note = csvHost?.querySelector('.anyview-csv-more');
		return {
			text: note?.textContent ?? '',
			buttons: Array.from(note?.querySelectorAll('button') ?? []).map((button) => button.textContent ?? ''),
		};
	},
	csvPageButton(label: string) {
		const button = Array.from(csvHost?.querySelectorAll<HTMLButtonElement>('.anyview-csv-more button') ?? []).find((item) => item.textContent === label);
		if (!button) throw new Error(`missing page button ${label}`);
		button.click();
	},
	csvPage() {
		const rows = Array.from(csvHost?.querySelectorAll('tbody tr') ?? []);
		const first = rows[0]?.querySelector('[data-record]');
		return { first: first ? Number(first.getAttribute('data-record')) : -1, shown: rows.length };
	},
	async createOffice(kind: OfficeKind, bytesBase64: string, readOnly = false, inFrame = false) {
		this.officeDispose();
		const text = atob(bytesBase64);
		const bytes = new Uint8Array(text.length);
		for (let i = 0; i < text.length; i++) bytes[i] = text.charCodeAt(i);
		officeChangeCount = 0;
		officeError = '';
		officeStatus = '';
		officeHost = hostIn('office-host', inFrame);
		await framesReady();
		let resolveReady!: () => void;
		const readyPromise = new Promise<void>((resolve) => {
			resolveReady = resolve;
		});
		const wire: OfficeWire = {
			ready: () => resolveReady(),
			changed: () => { officeChangeCount++; },
			save: async () => undefined,
			setExporter: (fn) => { officeExporter = fn; },
			error: (error) => { officeError = error instanceof Error ? error.message : String(error); },
			expired: () => officeMount === null,
		};
		officeMount = await mountOffice(kind, bytes, officeHost, readOnly, wire, undefined, kind === 'xlsx' ? {} : undefined, kind === 'pptx' ? {
			// What the host's files give when asked for a picture: what a test has put up for it, once.
			pickFile: async () => {
				officePicked++;
				const picked = officePick;
				officePick = undefined;
				return picked ? { path: '资料/选中的图片.png', bytes: new Uint8Array(picked) } : null;
			},
		} : undefined);
		const timeout = new Promise<boolean>((resolve) => window.setTimeout(() => resolve(false), 20000));
		const ready = await Promise.race([readyPromise.then(() => true), timeout]);
		const status = officeHost.querySelector('.anyview-status');
		officeStatus = status?.textContent ?? '';
		return { ready, error: officeError, status: officeStatus };
	},
	async officeExport() {
		if (officeEditor) return [...(await officeEditor.serialize()).bytes];
		if (!officeExporter) throw new Error('exporter not ready');
		return [...await officeExporter()];
	},
	officeChanged() {
		return officeChangeCount;
	},
	officeTyping() {
		return officeMount?.inputPending?.() ?? false;
	},
	async officeRawExport() {
		const api = engineOf() as { save(): Promise<ArrayBuffer | null> } | null;
		if (!api) throw new Error('office editor has no api');
		const buffer = await api.save();
		if (!buffer) throw new Error('the engine exported nothing');
		return [...new Uint8Array(buffer)];
	},
	officeStatus() {
		return officeStatus || (officeHost?.querySelector('.anyview-status')?.textContent ?? '');
	},
	async officeUndo() {
		if (officeEditor) {
			await officeEditor.undo();
			return;
		}
		await officeMount?.undo();
	},
	async officeRedo() {
		if (officeEditor) {
			await officeEditor.redo();
			return;
		}
		await officeMount?.redo();
	},
	officeDispose() {
		officeAbort?.abort();
		officeAbort = null;
		officeEditor?.dispose();
		officeEditor = null;
		officeMount?.dispose();
		officeMount = null;
		officeExporter = null;
		officeHost?.remove();
		officeHost = null;
		flowEnd();
		takeFrames();
	},
	async officeWordOpen(bytesBase64, options = {}) {
		this.officeDispose();
		const text = atob(bytesBase64);
		const bytes = new Uint8Array(text.length);
		for (let i = 0; i < text.length; i++) bytes[i] = text.charCodeAt(i);
		officeChangeCount = 0;
		officeError = '';
		officeWarnings = [];
		officePick = undefined;
		officePicked = 0;
		officeHost = hostIn('office-host', options.frame ?? false);
		await framesReady();
		const abort = new AbortController();
		officeAbort = abort;
		officeEditor = new OfficeEditor({
			kind: 'docx',
			bytes,
			host: officeHost,
			changed: () => { officeChangeCount++; },
			readOnly: options.readOnly ?? false,
			ctx: {
				host: officeHost,
				signal: abort.signal,
				warn: (message: string) => { officeWarnings.push(message); },
				author: options.author ?? '本地用户',
				pickFile: async () => {
					officePicked++;
					const picked = officePick;
					officePick = undefined;
					return picked ? { path: '资料/选中的图片.png', bytes: new Uint8Array(picked) } : null;
				},
			},
		});
		const timeout = new Promise<boolean>((resolve) => window.setTimeout(() => resolve(false), 20000));
		const ready = await Promise.race([officeEditor.whenReady().then(() => true), timeout]);
		return { ready, error: ready ? '' : (officeEditor.problem() ?? 'not ready') };
	},
		async officeWord(method, args = []) {
			const word = officeEditor?.word;
			if (!word) throw new Error('no Word document is open');
			const member = (word as unknown as Record<string, unknown>)[method];
			if (member === undefined) throw new Error('the Word document has no such member');
			// A method is called on the document, as its own, with the arguments; anything else is a property and is read.
			const value = typeof member === 'function' ? await (member as (...rest: unknown[]) => unknown).call(word, ...args) : member;
			return JSON.parse(JSON.stringify(value) ?? 'null') as unknown;
		},
		async officeBook(method, args = []) {
			const book = officeMount?.book;
			if (!book) throw new Error('no workbook is open');
			const member = (book as unknown as Record<string, unknown>)[method];
			if (member === undefined) throw new Error('the workbook has no such member');
			const value = typeof member === 'function' ? await (member as (...rest: unknown[]) => unknown).call(book, ...args) : member;
			return JSON.parse(JSON.stringify(value) ?? 'null') as unknown;
		},
		officeWarnings() {
			return [...officeWarnings];
		},
		async officeDeck(method, args = []) {
			const deck = officeMount?.deck;
			if (!deck) throw new Error('no presentation is open');
			// A member is reached by a path of dots — `view.context.navigation.selectShape` — so that what the plugin was given can be asked.
			const path = method.split('.');
			let owner: unknown = deck;
			for (const step of path.slice(0, -1)) {
				const next = (owner as Record<string, unknown> | null | undefined)?.[step];
				if (next === undefined) throw new Error(`the presentation has no such member: ${method}`);
				owner = next;
			}
			const member = (owner as Record<string, unknown>)[path[path.length - 1] ?? ''];
			if (member === undefined) throw new Error(`the presentation has no such member: ${method}`);
			// A method is called on the document, as its own, with the arguments; anything else is a property and is read.
			const value = typeof member === 'function' ? await (member as (...rest: unknown[]) => unknown).call(owner, ...args) : member;
			return JSON.parse(JSON.stringify(value) ?? 'null') as unknown;
		},
		officeDeckRef() {
			return officeMount?.deck ?? null;
		},
	officePick(bytes) {
		officePick = bytes ? new Uint8Array(bytes) : null;
	},
	officePicked() {
		return officePicked;
	},
	officePaging() {
		const paging = officeEditor?.paging;
		return paging ? { pageCount: paging.pageCount, page: paging.page } : null;
	},
	async officeCandidate() {
		if (!officeEditor) throw new Error('no Word editor is open');
		const candidate = await officeEditor.serialize();
		return { revision: candidate.revision, changedParts: [...candidate.changedParts], writeMode: candidate.writeMode, bytes: [...candidate.bytes] };
	},
	async officeVerify() {
		const base = flow?.session?.base ?? null;
		if (!officeEditor || !base) throw new Error('the save flow has no session');
		const verdict = await new OfficeHandler('docx').verify(base, await officeEditor.serialize());
		return { kind: verdict.kind, reasons: verdict.kind === 'safe' ? [] : verdict.reasons };
	},
	async officeFlowStart(bytesBase64, options = {}) {
		this.officeDispose();
		const bytes = bytesOf(bytesBase64);
		const opened: SaveFlow = {
			registry: new SessionRegistry(),
			coordinator: null!,
			vault: new MemoryVault({ [FLOW_PATH]: bytes }),
			recovery: flowStore,
			opened: bytes,
			session: null,
			events: [],
			starts: ++flowStarts,
			autoSave: options.autoSave ?? true,
		};
		// The coordinator keeps its records in the one store the test reads.
		opened.coordinator = new SaveCoordinator({ recovery: opened.recovery, debounceMs: 800, checkpointMs: 10_000 });
		flow = opened;
		return flowOpen(bytes, { id: `${FLOW_FILE}:${sha256Hex(bytes).slice(0, 12)}`, path: FLOW_PATH, format: 'docx', bytes, hash: sha256Hex(bytes) }, options, null);
	},
	officeFlowSave() {
		return harnessOfficeFlowSave();
	},
	async officeFlowSaveAs(path) {
		if (!flow?.session) throw new Error('the save flow has no session');
		try {
			const copy = await flow.coordinator.saveAs(flow.session, path);
			return { ok: true, error: '', bytes: [...copy.bytes] };
		} catch (error) {
			return { ok: false, error: error instanceof Error ? error.message : String(error), bytes: [] };
		}
	},
	async officeFlowCheckpoint() {
		if (!flow?.session) throw new Error('the save flow has no session');
		await flow.coordinator.checkpoint(flow.session);
	},
	officeFlowMoveDisk(bytes) {
		if (!flow) throw new Error('the save flow has not begun');
		flow.vault.files.set(FLOW_PATH, new Uint8Array(bytes));
	},
	async officeFlowRestore(index) {
		if (!flow) throw new Error('the save flow has not begun');
		const held = flow;
		const entry = (await held.recovery.list(FLOW_PATH))[index];
		if (!entry) return { ready: false, error: 'no such recovery record' };
		const disk = await held.vault.read(FLOW_PATH);
		const diskHash = sha256Hex(disk);
		if (diskHash === entry.candidateHash) return { ready: false, error: '磁盘已经等于这份恢复稿，无需恢复' };
		if (diskHash !== entry.baseHash) return { ready: false, error: '磁盘内容已与恢复稿的基线不同，禁止直接恢复。请改用另存。' };
		// The tab takes the editor it had away, and opens the draft in a new one.
		officeAbort?.abort();
		officeAbort = null;
		officeEditor?.dispose();
		officeEditor = null;
		officeHost?.remove();
		officeHost = null;
		held.events.push('restore');
		const base: Snapshot = {
			id: `${FLOW_FILE}:base`,
			path: FLOW_PATH,
			format: entry.format,
			bytes: entry.baseBytes ?? disk,
			hash: entry.baseHash,
		};
		const restored: Snapshot = { id: `${FLOW_FILE}:recovery`, path: FLOW_PATH, format: entry.format, bytes: entry.bytes, hash: entry.candidateHash };
		return flowOpen(restored.bytes, base, {}, entry.id);
	},
	async officeFlowEntrySaveAs(index, path) {
		if (!flow) throw new Error('the save flow has not begun');
		const entry = (await flow.recovery.list(FLOW_PATH))[index];
		if (!entry) return { ok: false, error: 'no such recovery record', bytes: [] };
		if (flow.vault.files.has(path)) return { ok: false, error: '目标文件已存在，请换一个名称', bytes: [] };
		const base: Snapshot = { id: FLOW_FILE, path: FLOW_PATH, format: entry.format, bytes: entry.baseBytes ?? flow.opened, hash: entry.baseHash };
		const verdict = await new OfficeHandler('docx').verify(base, candidateOf(entry));
		if (verdict.kind === 'invalid') return { ok: false, error: `恢复稿无法复读：${verdict.reasons.join('；')}`, bytes: [] };
		await flow.vault.create(path, entry.bytes);
		return { ok: true, error: '', bytes: [...entry.bytes] };
	},
	async officeFlowState(): Promise<FlowState> {
		if (!flow?.session) throw new Error('the save flow has no session');
		const session = flow.session;
		return {
			dirty: session.dirty(),
			saving: flow.coordinator.isSaving(session),
			revision: session.revision(),
			savedRevision: session.savedRevision(),
			events: [...flow.events],
			disk: [...(flow.vault.files.get(FLOW_PATH) ?? new Uint8Array(0))],
			entries: (await flow.recovery.list(FLOW_PATH)).map((entry) => ({ status: entry.status, revision: entry.revision, bytes: entry.bytes.length, declared: entry.declaration ? [...entry.declaration.changedParts] : null })),
		};
	},
	/** A record as the first version of the store kept it, for the database a test makes by hand. */
	async recoveryIndexed(op, args = {}) {
		if (op === 'open') {
			indexedName = `upgrade-${Date.now().toString(36)}`;
			const database = `${'anyview-recovery-'}${indexedName}`;
			await new Promise<void>((resolve, reject) => {
				const request = indexedDB.deleteDatabase(database);
				request.onsuccess = () => resolve();
				request.onerror = () => reject(request.error ?? new Error('delete failed'));
			});
			// What the first version left: a draft kept by the twelfth file one start had seen, and what was saved before it.
			const old = [
				{ id: 'old-draft', fileId: 'file-12:资料/项目报告.docx', path: FLOW_PATH, status: 'pending', base: 'base', content: 'the draft kept before the restart', at: 2 },
				{ id: 'old-saved', fileId: 'file-12:资料/项目报告.docx', path: FLOW_PATH, status: 'saved', base: 'older', content: 'what was saved before', at: 1 },
				{ id: 'old-other', fileId: 'file-3:资料/另一份.docx', path: '资料/另一份.docx', status: 'pending', base: 'base', content: 'another file', at: 3 },
			];
			await new Promise<void>((resolve, reject) => {
				const request = indexedDB.open(database, 1);
				request.onupgradeneeded = () => {
					const store = request.result.createObjectStore('drafts', { keyPath: 'id' });
					store.createIndex('fileId', 'fileId');
					store.createIndex('createdAt', 'createdAt');
				};
				request.onsuccess = () => {
					const db = request.result;
					const transaction = db.transaction('drafts', 'readwrite');
					for (const row of old) {
						transaction.objectStore('drafts').put({
							id: row.id,
							fileId: row.fileId,
							path: row.path,
							format: 'docx',
							baseHash: row.base,
							candidateHash: row.content,
							bytes: new TextEncoder().encode(row.content),
							revision: 1,
							engineVersion: 'anyview-1',
							createdAt: row.at,
							status: row.status,
						});
					}
					transaction.oncomplete = () => {
						db.close();
						resolve();
					};
					transaction.onerror = () => reject(transaction.error ?? new Error('write failed'));
				};
				request.onerror = () => reject(request.error ?? new Error('open failed'));
			});
			return {};
		}
		if (op === 'block') {
			// A connection of the earlier version: it is held, and says nothing when another version asks for the database.
			await new Promise<void>((resolve, reject) => {
				const request = indexedDB.open(`${'anyview-recovery-'}${indexedName}`);
				request.onsuccess = () => {
					blocker = request.result;
					resolve();
				};
				request.onerror = () => reject(request.error ?? new Error('open failed'));
			});
			return {};
		}
		if (op === 'unblock') {
			blocker?.close();
			blocker = null;
			return {};
		}
		if (op === 'start') {
			indexed = new IndexedDbRecoveryStore(indexedName);
			// Opened as the plugin opens it when it starts.
			if (!(await indexed.available())) throw new Error('the indexed store is not available');
			return {};
		}
		if (!indexed) throw new Error('the indexed store has not been opened');
		if (op === 'version') {
			const database = `${'anyview-recovery-'}${indexedName}`;
			return {
				version: await new Promise<number>((resolve, reject) => {
					const request = indexedDB.open(database);
					request.onsuccess = () => {
						resolve(request.result.version);
						request.result.close();
					};
					request.onerror = () => reject(request.error ?? new Error('open failed'));
				}),
			};
		}
		if (op === 'close') {
			// What was made for the test is taken away with it.
			await new Promise<void>((resolve, reject) => {
				const request = indexedDB.deleteDatabase(`${'anyview-recovery-'}${indexedName}`);
				request.onsuccess = () => resolve();
				request.onerror = () => reject(request.error ?? new Error('delete failed'));
			});
			indexed = null;
			return {};
		}
		if (op === 'list') {
			const rows = await indexed.list(args.path ?? '');
			return { rows: rows.map((entry) => ({ id: entry.id, status: entry.status, fileId: entry.fileId, path: entry.path, text: new TextDecoder().decode(entry.bytes) })) };
		}
		if (op === 'move') {
			await indexed.move(args.path ?? '', args.to ?? '');
			return {};
		}
		if (op === 'mark') {
			await indexed.mark(args.id ?? '', args.status as RecoveryEntry['status']);
			return {};
		}
		const row = args.row!;
		const entry: RecoveryEntry = {
			id: row.id,
			// Filed as the coordinator files a record: under where the file is.
			fileId: recoveryKey(row.path),
			path: row.path,
			format: 'docx',
			baseHash: row.base,
			candidateHash: row.content,
			bytes: new TextEncoder().encode(row.content),
			revision: 1,
			engineVersion: 'anyview-1',
			createdAt: row.at ?? 9,
			status: row.status as RecoveryEntry['status'],
		};
		return { id: await indexed.put(entry) };
	},
	async officeXlsxSetC2(value: string) {
		type ReadResult = { ok: true; version: string; sheets: Array<{ sheetId: string; name: string }> } | { ok: false; failure?: { message: string } };
		type EditResult = { ok: boolean; failure?: { message: string } };
		const api = officeMount?.api() as {
			whenHydrated(): Promise<void>;
			readCells(request: { ranges: unknown[] }): Promise<ReadResult>;
			version(): Promise<string>;
			applyEdits(request: unknown): Promise<EditResult>;
		} | null;
		if (!api) throw new Error('office editor has no api');
		await api.whenHydrated();
		const catalog = await api.readCells({ ranges: [] });
		if (!catalog.ok) return { ok: false, message: catalog.failure?.message ?? 'catalog failed', version: '' };
		const sheet = catalog.sheets.find((item) => item.name === '明细');
		if (!sheet) return { ok: false, message: 'missing sheet', version: catalog.version };
		const version = await api.version();
		const result = await api.applyEdits({
			expectVersion: version,
			source: 'host',
			history: 'separate',
			steps: [{
				op: 'setCellInputs',
				target: { sheetId: sheet.sheetId, range: { kind: 'a1', a1: 'C2' } },
				inputs: [[value]],
			}],
		});
			return { ok: result.ok, message: result.failure?.message ?? '', version: await api.version().catch(() => version) };
		},
		async officeCall(method, args = []) {
			const api = engineOf();
			if (!api) throw new Error('office editor has no api');
			const fn = api[method];
			if (typeof fn !== 'function') throw new Error('the engine api has no such method');
			// Undefined and functions carry nothing a test can read; null stands for them.
			return JSON.parse(JSON.stringify(await (fn as (...rest: unknown[]) => unknown)(...args)) ?? 'null') as unknown;
		},
		async officeCommand(id, args) {
			const commands = (engineOf() as { commands?: { run(name: string, value: unknown): Promise<unknown> } } | null)?.commands;
			if (!commands) throw new Error('office editor has no command store');
			const run = (commands as unknown as { run?: unknown; execute: (name: string, value: unknown) => Promise<unknown> }).execute;
			if (!run) throw new Error('the command store cannot run commands');
			return JSON.parse(JSON.stringify(await run.call(commands, id, args))) as unknown;
		},
		async officeHandle(name, args = []) {
			const api = engineOf() as { handleAsync?: () => Promise<Record<string, unknown>> } | null;
			if (!api?.handleAsync) throw new Error('office editor has no asynchronous handle');
			const handle = await api.handleAsync();
			const fn = handle[name];
			if (typeof fn !== 'function') throw new Error('the presentation handle has no such method');
			return JSON.parse(JSON.stringify(await (fn as (...rest: unknown[]) => unknown).call(handle, ...args)) ?? 'null') as unknown;
		},
		officeCommandState(id, args) {
			const commands = (engineOf() as { commands?: { getState(name: string, value?: unknown): unknown } } | null)?.commands;
			if (!commands) throw new Error('office editor has no command store');
			return JSON.parse(JSON.stringify(commands.getState(id, args))) as unknown;
		},
		async officeLoad(bytes) {
			const api = engineOf() as { loadDocumentBuffer(bytes: Uint8Array): Promise<void> } | null;
			if (!api) throw new Error('office editor has no api');
			await api.loadDocumentBuffer(new Uint8Array(bytes));
		},
	pdf: pdfApi,
};

const ready = document.createElement('p');
ready.id = 'harness-ready';
ready.textContent = 'ready';
document.body.appendChild(ready);
