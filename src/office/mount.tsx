import { useEffect, useRef, useState, useSyncExternalStore } from 'react';
import type { JSX } from 'react';
import { createRoot } from 'react-dom/client';
import type { DocxEditorRef } from '@betteroffice/docx-react';
import { zhCN } from '@betteroffice/docx-i18n';
import { zhCN as xlsxZhCN } from '@betteroffice/xlsx-i18n/zh-CN';
import { zhCN as pptxZhCN } from '@betteroffice/pptx-i18n/zh-CN';
import type { XlsxAsyncEditorApi } from '@betteroffice/xlsx-react';
import type { PptxAsyncEditorApi, PptxBundledFont } from '@betteroffice/pptx-react';
import type { BundledFontFace } from '@betteroffice/fonts';
import type { Format } from '../core/contracts';
import { AppError } from '../core/contracts';
import { DOCX_STYLES, prepareOfficeAssets } from './assets';
import { WordDocument, WordSettings } from './docx/word';
import { WordTools } from './docx/toolbar';
import { DocxPackage } from './docx/package';
import { ensureParagraphIds } from './docx/normalize';
import { protectionOf, type Protection } from './docx/protection';
import { WorkbookDocument } from './xlsx/workbook';
import { WorkbookTools } from './xlsx/toolbar';
import { WORKBOOK_PLUGIN } from './xlsx/plugin';
import { recalculateApart } from './xlsx/recalc-runner';
import { DeckDocument, type DeckPainter } from './pptx/deck';
import { DeckTools, PPTX_STYLES } from './pptx/toolbar';
import { DeckCanvas } from './pptx/canvas';
import type { Pixels } from './pptx/playback';
import { settledCanvas } from './pptx/show';

export type OfficeKind = Extract<Format, 'docx' | 'xlsx' | 'pptx'>;

export type OfficeWire = {
	ready(): void;
	changed(): void;
	save(): Promise<void>;
	setExporter(fn: () => Promise<Uint8Array>): void;
	error(error: unknown): void;
	expired(): boolean;
};

/** What a Word document is told about the host it is shown in. */
export type WordOptions = {
	/** Ends the document when the host lets it go. */
	signal: AbortSignal;
	/** The name revisions and comments are recorded under. */
	author: string;
	/** Adds the controls for the operations the host offers, once the document exists. */
	extend?(context: { word: WordDocument; tools: WordTools }): void;
};

/** What a workbook is told about the host it is shown in. */
export type XlsxOptions = {
	/** Adds the controls for the operations the host offers, once the document exists. */
	extend?(context: { book: WorkbookDocument; tools: WorkbookTools }): void;
};

/** What a presentation is told about the host it is shown in. */
export type PptxOptions = {
	/** Adds the controls for the operations the host offers, once the deck exists. */
	extend?(context: { deck: DeckDocument; tools: DeckTools }): void;
	/** Picks a picture from the host's files to put in place of one on a slide; nothing picked when the host has none. */
	pickFile?: (options: { extensions: string[]; title: string }) => Promise<{ path: string; bytes: Uint8Array } | null>;
};

export type OfficeMount = {
	dispose(): void;
	/** Undoes or redoes one step; true when something was undone or redone. */
	undo(): Promise<boolean>;
	redo(): Promise<boolean>;
	api(): unknown;
	/** The Word document with its operations and history; nothing for the other kinds. */
	readonly word: WordDocument | null;
	/** The workbook with its operations and history; nothing for the other kinds. */
	readonly book: WorkbookDocument | null;
	/** The deck with its operations and history; nothing for the other kinds. */
	readonly deck: DeckDocument | null;
	/** The protection a Word document is under, which has it shown as read-only; null for none, and for the other kinds. */
	readonly protection: Protection | null;
	/** Says whether the user is in the middle of typing into the document, as its own editor shows a cell open to them; null for the other kinds. */
	readonly inputPending: (() => boolean) | null;
};

type CommandStore = { execute(id: string, args: unknown): Promise<unknown> };

/** The plugin's view of the workbook reads and moves the selection only, so it needs no grant. */
const PLUGIN_GRANTS: Readonly<Record<string, object>> = { [WORKBOOK_PLUGIN]: {} };

/**
 * How long the editor may take to show a workbook asked for in place of another. A reopening takes well under a second here; a file
 * the editor fails on, or a grid with no room to paint, never says it is shown. The first workbook of a tab is not hurried.
 */
const SHOWN_WITHIN = 12_000;

/** The scripts, beyond the Latin ones, whose faces a deck is given from those bundled with the plugin: simplified and traditional Chinese. */
const DECK_SCRIPTS = new Set(['cjk-sc', 'cjk-tc']);
/** The name the face that covers simplified Chinese is registered under, for the texts that fall back to it. */
const CHINESE_FALLBACK = 'AnyView Chinese';

/**
 * The faces a deck is given: those bundled with the plugin that are installed and stand in for the Latin fonts a deck names, and the ones that
 * cover Chinese. The editor of this version does not lay Chinese text out with its own coverage faces, so the faces are handed to it as
 * supplied ones: a text that names a Chinese face is laid out with it.
 */
async function deckFacesOf(fonts: typeof import('@betteroffice/fonts')): Promise<PptxBundledFont[]> {
	const installed = await Promise.all(fonts.BUNDLED_FONTS.map(async (face) => ((await fonts.bundledFaceInstalled(face)) ? face : null)));
	const wanted = installed.filter((one): one is BundledFontFace => one !== null && (one.script === undefined || DECK_SCRIPTS.has(one.script)));
	return [...fonts.BASE_LATIN_FONTS, ...wanted].map((face) => ({ face }));
}

/** The bytes of the face that covers simplified Chinese, read from the plugin's own assets once; the editor is given them again at every opening. */
let chineseFace: Promise<Uint8Array> | null = null;
/** The documents whose page has been given that face to draw with; a page keeps what it is given. */
const pageFaceGivenTo = new WeakSet<Document>();

/**
 * The editor of this version reads of a text only its Latin face: Chinese written under a Latin face — as PowerPoint writes most of it, with the
 * Chinese face beside the Latin one — is laid out with no glyph of its own, half as wide as it is drawn, and the glyphs of a word land on one
 * another. So the Chinese face is registered as the one every text falls back to where its own face has no glyph, and given to the page too,
 * which draws with the faces it has.
 *
 * The face is given to the page of `doc` — the document the deck is shown in, which may be that of a window apart from the one the plugin's
 * code runs in — and made with that window's own `FontFace`, as a page takes no face of another window.
 */
async function registerChineseFallback(api: PptxAsyncEditorApi, fonts: typeof import('@betteroffice/fonts'), doc: Document): Promise<void> {
	chineseFace ??= (async () => {
		const face = fonts.BUNDLED_FONTS.find((one) => one.script === 'cjk-sc' && one.weight === 400 && one.style === 'normal');
		if (!face) throw new AppError('engine-unavailable', '缺少简体中文的覆盖字体');
		return new Uint8Array(await fonts.loadBundledFontBytes(face, undefined, { decoder: fonts.decodeFontFaceOutsideEngine }));
	})();
	try {
		const bytes = await chineseFace;
		const access = await api.handleAsync();
		await access.registerFallbackFont({ family: CHINESE_FALLBACK, bytes: new Uint8Array(bytes) });
		// The page draws with the faces it has: it is given this one too, so that a Chinese glyph is drawn where it was laid out.
		const view = doc.defaultView;
		if (view && doc.fonts && !pageFaceGivenTo.has(doc)) {
			const drawn = new view.FontFace(CHINESE_FALLBACK, bytes.slice().buffer);
			await drawn.load();
			(doc.fonts as unknown as Set<FontFace>).add(drawn);
			pageFaceGivenTo.add(doc);
		}
	} catch {
		// The text is laid out as the editor lays it out of its own; nothing of the file is at stake.
	}
}

/** A document as the engine is given it — every paragraph with an id it keeps from then on — and the protection it is under, if any. */
async function withParagraphIds(bytes: Uint8Array): Promise<{ bytes: Uint8Array; protection: Protection | null }> {
	try {
		const pkg = await DocxPackage.open(bytes);
		const protection = protectionOf(pkg);
		if (ensureParagraphIds(pkg) === 0) return { bytes, protection };
		return { bytes: new Uint8Array(await pkg.bytes()), protection };
	} catch {
		// A document whose parts cannot be read as trees is shown as it is; an operation on it says what it lacks.
		return { bytes, protection: null };
	}
}

/** What a spreadsheet's editor is told of the host beyond its own styles. */
const XLSX_STYLES = `
	/* The grid opens a cell for editing on a double click. On a phone that is a double tap, which the browser passes on as a double click only when it does not keep it for zooming. */
	[data-testid="xlsx-scroll"], [data-testid="xlsx-scroll"] * { touch-action: manipulation; }
`;

function ShadowHost(host: HTMLElement, css: string, readOnly = false): { root: HTMLElement; outer: HTMLElement } {
	const doc = host.ownerDocument;
	const outer = doc.createElement('div');
	outer.className = 'anyview-office-shadow-host';
	const shadow = outer.attachShadow({ mode: 'open' });
	const base = doc.createElement('style');
	base.textContent = `
		:host { display: block; height: 100%; color-scheme: light dark; }
		.anyview-office-root { height: 100%; min-height: 0; display: flex; flex-direction: column; }
		.anyview-office-root > div { flex: 1 1 auto; min-height: 0; }
		${readOnly ? '.docx-review-accept, .docx-review-reject { display: none !important; }' : ''}
	`;
	shadow.appendChild(base);
	if (css) {
		const editorStyle = doc.createElement('style');
		editorStyle.textContent = css;
		shadow.appendChild(editorStyle);
	}
	const root = doc.createElement('div');
	root.className = 'anyview-office-root';
	shadow.appendChild(root);
	host.appendChild(outer);
	return { root, outer };
}

function DocxMount(props: {
	bytes: Uint8Array;
	readOnly: boolean;
	wire: OfficeWire;
	settings: WordSettings;
	author: string;
	onApi(api: DocxEditorRef): void;
	Editor: typeof import('@betteroffice/docx-react').DocxEditor;
}): JSX.Element {
	const ref = useRef<DocxEditorRef | null>(null);
	const wired = useRef(false);
	// The host says whether the document is edited, suggested in or only viewed; the engine follows.
	const mode = useSyncExternalStore(props.settings.subscribe, props.settings.snapshot);
	useEffect(() => {
		const timer = window.setInterval(() => {
			const api = ref.current;
			if (!api || wired.current) return;
			wired.current = true;
			window.clearInterval(timer);
			props.onApi(api);
			api.whenLayoutComplete({ timeoutMs: 15000 }).then(() => {
				props.wire.setExporter(async () => {
					await api.flushPendingInput();
					const data = await api.save();
					if (!data) throw new Error('DOCX_EXPORT_FAILED');
					return new Uint8Array(data);
				});
				props.wire.ready();
			}).catch((error: unknown) => {
				props.wire.error(error);
			});
		}, 100);
		return () => window.clearInterval(timer);
		// The document is opened once; what the host changes later is read from the store above.
	}, []);
	return (
		<props.Editor
			ref={ref}
			documentBuffer={props.bytes}
			readOnly={props.readOnly}
			mode={props.readOnly ? 'viewing' : mode}
			showToolbar={!props.readOnly && mode !== 'viewing'}
			showFileOpen={false}
			downloadOnSave={false}
			i18n={zhCN}
			author={props.author}
			onDocumentChange={() => {
				if (!props.readOnly) props.wire.changed();
			}}
			onSaveRequest={async () => {
				if (!props.readOnly) await props.wire.save();
				return false;
			}}
			onError={(error) => props.wire.error(error)}
		/>
	);
}

function XlsxMount(props: {
	bytes: Uint8Array;
	readOnly: boolean;
	wire: OfficeWire;
	onApi(api: unknown): void;
	book: WorkbookDocument;
	Editor: typeof import('@betteroffice/xlsx-react').XlsxEditor;
}): JSX.Element {
	// A change made in the file, as inserting a row, opens the changed file here in place of the old one.
	const [file, setFile] = useState(props.bytes);
	const pending = useRef<{ bytes: Uint8Array; resolve: () => void; reject: (error: Error) => void } | null>(null);
	const first = useRef(true);
	const mounted = useRef(true);
	useEffect(() => {
		mounted.current = true;
		props.book.setLoader(
			(bytes) =>
				new Promise<void>((resolve, reject) => {
					if (pending.current) {
						reject(new Error('上一次装载还没有结束'));
						return;
					}
					// The editor may fail on the file, or have no room to paint it: the one waiting is not left waiting, and another workbook may be asked for. Should the editor show the file after all, nothing waits for it.
					const timer = window.setTimeout(() => {
						if (pending.current === entry) pending.current = null;
						entry.reject(new AppError('engine-unavailable', '编辑器没有及时显示出工作簿'));
					}, SHOWN_WITHIN);
					const entry = {
						bytes: new Uint8Array(bytes),
						resolve: () => {
							window.clearTimeout(timer);
							resolve();
						},
						reject: (error: Error) => {
							window.clearTimeout(timer);
							reject(error);
						},
					};
					pending.current = entry;
					setFile(entry.bytes);
				}),
		);
		return () => {
			mounted.current = false;
			props.book.setLoader(null);
			pending.current?.reject(new Error('编辑器已关闭'));
			pending.current = null;
		};
	}, [props.book]);
	const opened = (api: XlsxAsyncEditorApi): void => {
		// The file of the render this opening answers for: one that comes late, after its own request was given up, settles nothing.
		const shown = file;
		props.onApi(api);
		api.whenHydrated().then(
			() => {
				if (!mounted.current) return;
				props.book.attach(api, shown);
				if (first.current) {
					first.current = false;
					if (!props.readOnly) props.wire.setExporter(() => props.book.export());
					props.wire.ready();
				}
				if (pending.current?.bytes === shown) {
					pending.current.resolve();
					pending.current = null;
				}
			},
			(error: unknown) => {
				if (pending.current?.bytes === shown) {
					pending.current.reject(error instanceof Error ? error : new Error(String(error)));
					pending.current = null;
				}
				props.wire.error(error);
			},
		);
	};
	return (
		<props.Editor
			experimentalWorkerOpen={false}
			file={file}
			readOnly={props.readOnly}
			showToolbar={!props.readOnly}
			showSheetHeaders
			fillHandle
			remoteFonts="off"
			defaultFonts={false}
			i18n={xlsxZhCN}
			plugins={[props.book.view.plugin()]}
			pluginGrants={PLUGIN_GRANTS}
			onPluginError={(error) => props.wire.error(error)}
			onChange={() => {
				if (props.readOnly) return;
				props.book.noteEdit();
				props.wire.changed();
			}}
			onError={(error) => props.wire.error(error)}
			onSaveRequest={async () => {
				if (!props.readOnly) await props.wire.save();
				return false;
			}}
			onReady={opened}
		/>
	);
}

/** What the hidden editor is asked to draw — a copy of the deck, one slide of it, on a canvas at least so big — and the one waiting for its canvas. */
type Drawing = { bytes: Uint8Array; slide: number; size: { width: number; height: number }; resolve: (pixels: Pixels) => void; reject: (error: Error) => void };

/** The canvas the hidden editor is given when nothing bigger is asked for: a wide slide's shape. */
const OFFSCREEN = { width: 1280, height: 720 };
/** The most the hidden editor's canvas is asked to be, across: a slide on a very large screen. */
const OFFSCREEN_MOST = 3840;
/** The viewport of the document a deck is shown in — that of its own window, apart from the plugin's when the deck is shown in a pop-out. */
function viewportOf(doc: Document | null): { width: number; height: number } {
	const root = doc?.documentElement;
	return { width: root?.clientWidth || OFFSCREEN.width, height: root?.clientHeight || OFFSCREEN.height };
}
/** Where the hidden editor stands for a drawing: of the slide's shape, at least as big as asked, and never past the viewport — on a phone in full screen it would lay its canvas out wrong. */
function roomFor(wanted: { width: number; height: number } | undefined, ratio: number, view: { width: number; height: number }): { width: number; height: number } {
	let width = Math.min(OFFSCREEN_MOST, Math.max(OFFSCREEN.width, Math.ceil((wanted?.width ?? 0) / 16) * 16));
	let height = Math.round(width / ratio);
	if (height > view.height) {
		height = Math.floor(view.height / 16) * 16;
		width = Math.max(16, Math.floor((height * ratio) / 16) * 16);
	}
	if (width > view.width) {
		width = Math.max(16, Math.floor(view.width / 16) * 16);
		height = Math.max(16, Math.round(width / ratio));
	}
	return { width, height };
}

function PptxMount(props: {
	bytes: Uint8Array;
	readOnly: boolean;
	wire: OfficeWire;
	onApi(api: unknown): void;
	deck: DeckDocument;
	/** The font faces the deck is drawn and laid out with: bundled with the plugin, and none from the network. */
	faces: ReadonlyArray<PptxBundledFont>;
	/** The plugin's font package, for the face every text falls back to. */
	fonts: typeof import('@betteroffice/fonts');
	Editor: typeof import('@betteroffice/pptx-react').PptxEditor;
}): JSX.Element {
	// A change made in the file, as hiding a slide, opens the changed file here in place of the old one.
	const [file, setFile] = useState(props.bytes);
	// Counts the openings: each one is shown by an editor of its own.
	const [opening, setOpening] = useState(0);
	const pending = useRef<{ bytes: Uint8Array; resolve: () => void; reject: (error: Error) => void } | null>(null);
	const first = useRef(true);
	const mounted = useRef(true);
	// A second editor, kept out of sight, that draws copies of the deck for what is played over the canvas of the first: it is there while a
	// drawing is waited for, and taken away after.
	const [drawing, setDrawing] = useState<{ bytes: Uint8Array; slide: number; size: { width: number; height: number }; opening: number } | null>(null);
	const waiting = useRef<Drawing | null>(null);
	const offscreen = useRef<HTMLDivElement | null>(null);
	const drawn = useRef(0);
	const painter = useRef<DeckPainter | null>(null);
	/** The document the deck is shown in — that of the window apart from the plugin's, when the deck is shown in a pop-out. */
	const docOf = (): Document => offscreen.current?.ownerDocument ?? document;
	if (!painter.current) {
		painter.current = (bytes, slide, size) =>
			new Promise<Pixels>((resolve, reject) => {
				if (waiting.current) {
					reject(new AppError('engine-unavailable', '上一张图还没有画完'));
					return;
				}
				// The slide's shape, so that the canvas laid out for the copy is the slide's and no letterboxing.
				const room = props.deck.room;
				const entry: Drawing = { bytes: new Uint8Array(bytes), slide, size: roomFor(size, room.width > 0 && room.height > 0 ? room.width / room.height : 16 / 9, viewportOf(docOf())), resolve, reject };
				waiting.current = entry;
				// The editor may fail on the copy, or never say it is shown: the one waiting is not left waiting.
				const timer = window.setTimeout(() => {
					if (waiting.current === entry) waiting.current = null;
					setDrawing(null);
					entry.reject(new AppError('engine-unavailable', '编辑器没有及时画出幻灯片'));
				}, SHOWN_WITHIN);
				entry.resolve = (pixels) => {
					window.clearTimeout(timer);
					resolve(pixels);
				};
				entry.reject = (error) => {
					window.clearTimeout(timer);
					reject(error);
				};
				drawn.current += 1;
				setDrawing({ bytes: entry.bytes, slide, size: entry.size, opening: drawn.current });
			});
	}
	useEffect(() => {
		props.deck.setPainter(painter.current);
		return () => props.deck.setPainter(null);
	}, [props.deck]);
	useEffect(() => {
		mounted.current = true;
		props.deck.setLoader(
			(bytes) =>
				new Promise<void>((resolve, reject) => {
					if (pending.current) {
						reject(new Error('上一次装载还没有结束'));
						return;
					}
					// The editor may fail on the file, or never say it is shown: the one waiting is not left waiting, and another deck may be asked for.
					const timer = window.setTimeout(() => {
						if (pending.current === entry) pending.current = null;
						entry.reject(new AppError('engine-unavailable', '编辑器没有及时显示出演示文稿'));
					}, SHOWN_WITHIN);
					const entry = {
						bytes: new Uint8Array(bytes),
						resolve: () => {
							window.clearTimeout(timer);
							resolve();
						},
						reject: (error: Error) => {
							window.clearTimeout(timer);
							reject(error);
						},
					};
					pending.current = entry;
					// The editor is made anew for the file, as it was for the first: the file changed in its package is shown as one opened again,
					// with nothing of the editor's own state carried over from the deck that was closed.
					setFile(entry.bytes);
					setOpening((one) => one + 1);
				}),
			);
		return () => {
			mounted.current = false;
			props.deck.setLoader(null);
			pending.current?.reject(new Error('编辑器已关闭'));
			pending.current = null;
		};
	}, [props.deck]);
	const opened = (api: PptxAsyncEditorApi): void => {
		// The file of the render this opening answers for: one that comes late, after its own request was given up, settles nothing.
		const shown = file;
		props.onApi(api);
		api.whenHydrated().then(
			() => {
				if (!mounted.current) return;
				props.deck.attach(api);
				void registerChineseFallback(api, props.fonts, docOf()).then(() => props.deck.view.announce());
				if (first.current) {
					first.current = false;
					if (!props.readOnly) props.wire.setExporter(() => props.deck.export());
					props.wire.ready();
				}
				if (pending.current?.bytes === shown) {
					pending.current.resolve();
					pending.current = null;
				}
			},
				(error: unknown) => {
					if (pending.current?.bytes === shown) {
						pending.current.reject(error instanceof Error ? error : new Error(String(error)));
						pending.current = null;
					}
					props.wire.error(error);
				},
			);
		};
	/** The hidden editor failed on the copy it was given: the one waiting for its drawing is told. */
	const failed = (error: unknown): void => {
		const one = waiting.current;
		if (!one) return;
		waiting.current = null;
		one.reject(error instanceof Error ? error : new Error(String(error)));
		setDrawing(null);
	};
	/** The hidden editor has drawn the copy: its canvas is read for the one waiting, and the editor is let go. */
	const painted = (api: PptxAsyncEditorApi): void => {
		const one = waiting.current;
		if (!one) return;
		void (async () => {
			try {
				// The face every text falls back to is given to this editor too, so that it draws Chinese as the one on screen does; and the
				// slide is gone to once more, which ends once it is painted.
				await registerChineseFallback(api, props.fonts, docOf());
				await api.goToSlideAsync(one.slide);
				const canvas = offscreen.current?.querySelector<HTMLCanvasElement>('[data-testid="pptx-slide-canvas"]') ?? null;
				if (!canvas) throw new AppError('engine-unavailable', '编辑器没有画出可以读取的画布');
				one.resolve(await settledCanvas(canvas));
				const context = canvas?.getContext('2d') ?? null;
				if (!canvas || !context || canvas.width <= 0 || canvas.height <= 0) throw new AppError('engine-unavailable', '编辑器没有画出可以读取的画布');
				const { width, height } = canvas;
				one.resolve({ width, height, data: new Uint8ClampedArray(context.getImageData(0, 0, width, height).data) });
			} catch (error) {
				failed(error);
			} finally {
				if (waiting.current === one) waiting.current = null;
				setDrawing(null);
			}
		})();
	};
	const wanted = drawing;
	return (
		<>
			<props.Editor
				key={opening}
				experimentalWorkerOpen={false}
				file={file}
				readOnly={props.readOnly}
				showToolbar={!props.readOnly}
				fonts={props.faces}
				downloadOnSave={false}
				i18n={pptxZhCN}
				plugins={[props.deck.view.plugin()]}
				onPluginError={(error) => props.wire.error(error)}
				onDocumentChange={() => {
					if (props.readOnly) return;
					props.deck.engineChanged();
					props.wire.changed();
				}}
				onError={(error) => props.wire.error(error)}
				onSaveRequest={async () => {
					if (!props.readOnly) await props.wire.save();
					return false;
				}}
				onReady={opened}
			/>
			{wanted && (
				// Where the hidden editor stands: in the viewport and of the slide's shape, so that it lays its canvas out, and seen by no one.
				<div
					ref={offscreen}
					data-testid="anyview-pptx-offscreen"
					aria-hidden="true"
					style={{ position: 'fixed', left: 0, top: 0, width: `${wanted.size.width}px`, height: `${wanted.size.height}px`, opacity: 0, pointerEvents: 'none', zIndex: -1 }}
				>
					<props.Editor
						key={wanted.opening}
						experimentalWorkerOpen={false}
						file={wanted.bytes}
						initialSlide={wanted.slide}
						readOnly
						showToolbar={false}
						fonts={props.faces}
						downloadOnSave={false}
						i18n={pptxZhCN}
						onError={failed}
						onReady={painted}
					/>
				</div>
			)}
		</>
	);
}

export async function mountOffice(
	kind: OfficeKind,
	bytes: Uint8Array,
	host: HTMLElement,
	readOnly: boolean,
	wire: OfficeWire,
	wordOptions?: WordOptions,
	xlsxOptions?: XlsxOptions,
	pptxOptions?: PptxOptions,
): Promise<OfficeMount> {
	await prepareOfficeAssets(kind);
	const [fonts, docx, docxReact, xlsxReact, pptxReact] = await Promise.all([
		import('@betteroffice/fonts'),
		import('@betteroffice/docx'),
		import('@betteroffice/docx-react'),
		import('@betteroffice/xlsx-react'),
		import('@betteroffice/pptx-react'),
	]);
	// Keep the remaining engine modules in the graph for their shared workers.
	await import('@betteroffice/xlsx');
	await import('@betteroffice/pptx');
	fonts.configureFontCdn({ baseUrl: false });
	docx.setRemoteFontProvider('off');
	let copy: Uint8Array = new Uint8Array(bytes);
	// A Word document is prepared before anything is shown: every paragraph is given an id, which the engine takes as its own,
	// so an operation can find in the package the paragraph the editor names; and it is read whether Word protects it from editing.
	let protection: Protection | null = null;
	if (kind === 'docx' && wordOptions) {
		const prepared = await withParagraphIds(copy);
		copy = prepared.bytes;
		protection = prepared.protection;
	}
	// A protected document is shown as read-only: the engine would let it be edited all the same, and what it would then save could not keep the protection.
	const shownReadOnly = readOnly || protection !== null;
	// Read-only, the Word engine keeps its cards for tracked changes but is not offered their
	// accept and reject buttons: the engine refuses those in that mode, and a control that can
	// do nothing is not shown.
	const { root, outer } = ShadowHost(host, kind === 'docx' ? DOCX_STYLES : kind === 'xlsx' ? XLSX_STYLES : kind === 'pptx' ? PPTX_STYLES : '', shownReadOnly);
	const reactRoot = createRoot(root);
	let engineApi: unknown = null;
	let word: WordDocument | null = null;
	let tools: WordTools | null = null;
	let book: WorkbookDocument | null = null;
	let bookTools: WorkbookTools | null = null;
	let deck: DeckDocument | null = null;
	let deckTools: DeckTools | null = null;
	let deckCanvas: DeckCanvas | null = null;
	let deckFaces: PptxBundledFont[] = [];
	let wrap: HTMLElement | null = null;
	const doc = host.ownerDocument;
	// The engine has no way to be asked whether the user is typing, and anything else asked of it ends the typing. Its cell editor is on
	// screen exactly while a cell is open; of its formula bar, typing is under way exactly while the bar has the focus and the grid's fill
	// handle, which a draft takes away, is gone.
	const inputPending = (): boolean => {
		const root = outer.shadowRoot;
		if (!root) return false;
		if (root.querySelector('[data-testid="xlsx-cell-editor"]')) return true;
		return root.activeElement?.getAttribute('data-testid') === 'xlsx-formula-input' && !root.querySelector('[data-testid="xlsx-fill-handle"]');
	};
	if (kind === 'docx' && wordOptions) {
		wrap = doc.createElement('div');
		wrap.className = 'anyview-word-editor';
		host.insertBefore(wrap, outer);
		wrap.appendChild(outer);
		word = new WordDocument({
			host,
			readOnly: shownReadOnly,
			signal: wordOptions.signal,
			author: wordOptions.author,
			changed: () => {
				if (!shownReadOnly && !wire.expired()) wire.changed();
			},
			report: (message) => tools?.report(message),
		});
		word.opened(copy);
		tools = new WordTools({ host, editorHost: wrap, word });
		wordOptions.extend?.({ word, tools });
	}
	if (kind === 'xlsx' && xlsxOptions) {
		wrap = doc.createElement('div');
		wrap.className = 'anyview-xlsx-editor';
		host.insertBefore(wrap, outer);
		wrap.appendChild(outer);
		book = new WorkbookDocument(readOnly, () => {
			if (!readOnly && !wire.expired()) wire.changed();
		});
		// Read as a package in the background: what it says of its structure is wanted once the user changes it.
		void book.openedWith(copy);
		book.setTypingProbe(inputPending);
		book.setRecalculator(recalculateApart);
		bookTools = new WorkbookTools({ host, book });
		xlsxOptions.extend?.({ book, tools: bookTools });
	}
	if (kind === 'pptx') {
		deck = new DeckDocument(host, readOnly, () => {
			if (!readOnly && !wire.expired()) wire.changed();
		});
		deck.opened(copy);
		deckTools = new DeckTools({ host, deck, pickFile: pptxOptions?.pickFile });
		// What is drawn over the canvas and taken from the pointer there: several objects chosen, a frame, a drag with guides.
		deckCanvas = new DeckCanvas({ host, deck, say: (message, tone) => deckTools?.say(message, tone) });
		deckFaces = await deckFacesOf(fonts);
		pptxOptions?.extend?.({ deck, tools: deckTools });
	}
	const onApi = (api: unknown) => {
		engineApi = api;
		if (word && tools && api) {
			word.attach(api as DocxEditorRef);
			tools.ready();
		}
	};
	const run = async (command: 'undo' | 'redo'): Promise<boolean> => {
		if (word) return command === 'undo' ? word.undo() : word.redo();
		if (book) return command === 'undo' ? book.undo() : book.redo();
		if (deck) return command === 'undo' ? deck.undo() : deck.redo();
		const commands = (engineApi as { commands?: CommandStore } | null)?.commands;
		if (!commands) throw new Error('编辑器尚未就绪');
		const step = command === 'undo' ? commands.execute.bind(commands, 'undo', null) : commands.execute.bind(commands, 'redo', null);
		await step();
		return true;
	};
	reactRoot.render(
		kind === 'docx'
			? <DocxMount Editor={docxReact.DocxEditor} bytes={copy} readOnly={shownReadOnly} wire={wire} settings={word?.settings ?? new WordSettings()} author={wordOptions?.author ?? '本地用户'} onApi={onApi} />
			: kind === 'xlsx' && book
				? <XlsxMount Editor={xlsxReact.XlsxEditor} bytes={copy} readOnly={readOnly} wire={wire} onApi={onApi} book={book} />
				: deck
					? <PptxMount Editor={pptxReact.PptxEditor} bytes={copy} readOnly={readOnly} wire={wire} onApi={onApi} deck={deck} faces={deckFaces} fonts={fonts} />
					: null,
	);
	return {
		dispose() {
			reactRoot.unmount();
			tools?.dispose();
			bookTools?.dispose();
			deckTools?.dispose();
			deckCanvas?.dispose();
			deck?.dispose();
			word?.dispose();
			outer.remove();
			wrap?.remove();
		},
		undo: () => run('undo'),
		redo: () => run('redo'),
		api: () => engineApi,
		word,
		book,
		deck,
		protection,
		inputPending: book ? inputPending : null,
	};
}
