/**
 * Shared data contracts. This module deliberately does not import Obsidian:
 * format code, saving rules and tests all speak these plain types.
 */

export type Format = 'text' | 'html' | 'csv' | 'docx' | 'xlsx' | 'pptx' | 'pdf';
export type Mode = 'edit' | 'preview' | 'embed';

export type Snapshot = {
	id: string;
	path: string;
	format: Format;
	bytes: Uint8Array;
	hash: string;
};

export type Candidate = {
	revision: number;
	bytes: Uint8Array;
	/**
	 * What an editor says of what it changed, as its verifier holds it to. `document` says the document
	 * was edited through its engine, which owns every part of the file it rewrites; `structure` says
	 * records, sheets or parts were added, removed or moved about; anything else is the format's own —
	 * the fields a grid edited, or the parts of a package the editor wrote itself. A verifier refuses a
	 * change the declaration does not explain.
	 */
	changedParts: readonly string[];
	/** Human-readable intent captured with the revision, used by verification. */
	intent?: readonly string[];
	/** Set when the editor knows the bytes cannot be written back in place. */
	writeMode?: 'in-place' | 'copy-only';
	/** In the editor's own words, why its bytes are only saved as a copy: said to the user as that, in place of the intent's terms. */
	copyNote?: string;
};

/** What an editor said of a candidate's changes, without the bytes: kept with a recovery draft, and put back on the draft when it is verified again. */
export type CandidateDeclaration = Pick<Candidate, 'changedParts' | 'intent' | 'writeMode'>;

export type Verdict =
	| { kind: 'safe' }
	| { kind: 'copy-only' | 'invalid'; reasons: string[] };

/** Pages a reader can step through in what a display shows, numbered from 1. */
export interface Paging {
	readonly pageCount: number;
	readonly page: number;
	goTo(page: number): Promise<void>;
}

export interface Display {
	dispose(): void;
	resize(): void;
	/** Present when what is shown has pages the reader can step through. */
	readonly paging?: Paging | null;
	/**
	 * Resolves once the display knows its pages and its size. A display
	 * without it is as ready as it will be when it is returned.
	 */
	whenReady?(): Promise<void>;
	/** Why nothing can be shown, once that is known; null while all is well or the engine may still come up. */
	problem?(): string | null;
	/** The parts shown in the host's status bar: position, size, encoding — what the format itself reports. */
	statusParts?(): string[];
	/** Called when what `statusParts` reports has changed, so the host can show it without polling. */
	onStatusChange?(fn: () => void): void;
}

export interface EditSession extends Display {
	/**
	 * Settles input under way before anything is exported. `settle` is true of a
	 * save someone asked for, which may end what the user is typing to have it
	 * in the file; false of a save made on its own, which must leave their typing
	 * as it is.
	 */
	flushInput(settle?: boolean): Promise<void>;
	/** True while the user is in the middle of typing into the document. */
	inputPending?(): boolean;
	/**
	 * Tells the editor that what it exported is the file's content now. What the editor says of its changes
	 * is counted from there, so that an undo back past a save is a change of the file as it is.
	 */
	saved?(bytes: Uint8Array): void;
	/** True when nothing of what is shown can be written back to its file, as a text in an encoding the runtime can only read: it can only be saved as a copy. */
	copyOnly?(): boolean;
	/**
	 * The document as a new file of its own, for what `copyOnly` says cannot be written back as it is — a text in an
	 * encoding the runtime can only read is given as UTF-8, its line endings as they were. Said to be a copy, so
	 * that it is never written over the original. An editor without it has a copy made of what `serialize` gives.
	 */
	serializeCopy?(): Promise<Candidate>;
	revision(): number;
	serialize(): Promise<Candidate>;
	undo(): Promise<void>;
	redo(): Promise<void>;
	/**
	 * The entries this editor adds to the tab's ⋯ menu, without importing the host's menu type: each
	 * says its title, its icon, whether it carries a check mark, and what choosing it does.
	 */
	menuItems?(): EditorMenuItem[];
	/** Opens the find panel; with replace, the replace row is shown too. Editors without one do nothing. */
	openFind?(replace?: boolean): void;
	/** The lines shown in the diagnostics panel, when the format keeps one. */
	diagnostics?(): string[];
}

/** One entry an editor contributes to the tab's ⋯ menu. */
export type EditorMenuItem = {
	title: string;
	icon?: string;
	checked?: boolean;
	run(): void;
};

export interface ResourceHost {
	readLocal: (path: string) => Promise<Uint8Array | null>;
	allowRemote: boolean;
	mobile: boolean;
}

export interface Context {
	host: HTMLElement;
	signal: AbortSignal;
	warn(message: string): void;
	/** Whether plain text wraps its lines, as the user's setting says; code files start unwrapped either way. */
	textWrap?: boolean;
	/** Supplied by the host adapter; HTML uses it for declared static assets. */
	resourceHost?: ResourceHost;
	/** Lets the user pick an existing vault file; the host supplies the dialog. */
	pickFile?: (options: { extensions: string[]; title: string }) => Promise<{ path: string; bytes: Uint8Array } | null>;
	/** Creates a new vault file and returns its path; it rejects when the path exists. */
	createFile?: (path: string, bytes: Uint8Array) => Promise<string>;
	/** The name revisions and comments are recorded under, when the document has them. */
	author?: string;
	/** The encoding the user chose for this file, when they chose one: a text is read with it instead of what was made out of its bytes. */
	encoding?: string;
}

export interface Handler {
	preview(file: Snapshot, ctx: Context, mode: 'embed' | 'preview'): Promise<Display>;
	edit(file: Snapshot, ctx: Context, changed: () => void): Promise<EditSession>;
	verify(base: Snapshot, next: Candidate): Promise<Verdict>;
	/**
	 * Whether two exports of one document are one draft. An engine that stamps every export with the time it
	 * was made says of two exports itself: the same draft exported twice is not the same bytes, and is one
	 * version all the same. A handler without this is asked nothing: equal bytes are one draft, others are not.
	 */
	sameDraft?(first: Uint8Array, second: Uint8Array): Promise<boolean>;
}

/** Stable error categories used by tests and the status area. */
export type ErrorCode =
	| 'not-found'
	| 'permission'
	| 'format-mismatch'
	| 'encrypted'
	| 'resource-limit'
	| 'engine-unavailable'
	| 'conflict'
	| 'export-failed'
	| 'verify-failed'
	| 'write-failed'
	| 'readback-mismatch'
	| 'input-pending'
	| 'unsupported'
	| 'cancelled';

export class AppError extends Error {
	constructor(
		readonly code: ErrorCode,
		message: string,
		readonly detail?: unknown,
	) {
		super(message);
		this.name = 'AppError';
	}
}

export function isAppError(error: unknown): error is AppError {
	return error instanceof AppError;
}
