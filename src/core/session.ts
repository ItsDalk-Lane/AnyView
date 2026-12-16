import type { Candidate, Format, Handler, Snapshot, Verdict } from './contracts';
import { AppError } from './contracts';
import { equalBytes } from './bytes';
import type { VaultPort } from './vault';

export type SessionEvent =
	| { kind: 'changed' }
	| { kind: 'saving' }
	| { kind: 'saved'; revision: number; hash: string }
	| { kind: 'conflict'; reason: string }
	| { kind: 'copy-only'; reasons: readonly string[] }
	| { kind: 'error'; error: AppError }
	| { kind: 'recovery'; reasons: readonly string[] };

export type WritableToken = { readonly fileId: string; readonly id: number };

/**
 * Keeps a single writable owner per vault file. Renaming keeps the same lock.
 * A deleted identity is never reused, so a new file at the old path cannot
 * receive operations from the previous session.
 */
export class SessionRegistry {
	private readonly owners = new Map<string, WritableToken>();
	private readonly paths = new Map<string, string>();
	private readonly invalidated = new Set<string>();
	private nextToken = 1;

	acquire(fileId: string, path: string): WritableToken | null {
		if (this.invalidated.has(fileId) || this.owners.has(fileId)) return null;
		const token = { fileId, id: this.nextToken++ };
		this.owners.set(fileId, token);
		this.paths.set(fileId, path);
		return token;
	}

	release(token: WritableToken): void {
		const current = this.owners.get(token.fileId);
		if (current?.id === token.id) {
			this.owners.delete(token.fileId);
			this.paths.delete(token.fileId);
		}
	}

	isOwner(fileId: string, token: WritableToken | null): boolean {
		if (!token) return false;
		return this.owners.get(fileId)?.id === token.id;
	}

	rename(fileId: string, path: string): void {
		if (this.paths.has(fileId)) this.paths.set(fileId, path);
	}

	pathOf(fileId: string): string | null {
		return this.paths.get(fileId) ?? null;
	}

	invalidate(fileId: string): void {
		this.owners.delete(fileId);
		this.paths.delete(fileId);
		this.invalidated.add(fileId);
	}
}

/** What a session needs of the editor it is given. */
export type SessionEditor = {
	flushInput(settle?: boolean): Promise<void>;
	inputPending?(): boolean;
	serialize(): Promise<Candidate>;
	saved?(bytes: Uint8Array): void;
	copyOnly?(): boolean;
	serializeCopy?(): Promise<Candidate>;
};

/** Mutable runtime state for one open editor. */
export class DocumentSession {
	readonly id: string;
	readonly fileId: string;
	path: string;
	readonly format: Format;
	base: Snapshot;
	private readonly handler: Handler;
	private readonly vault: VaultPort;
	private readonly token: WritableToken | null;
	private readonly registry: SessionRegistry;
	private revisionValue = 0;
	private savedRevisionValue = 0;
	private readonly listeners = new Set<(event: SessionEvent) => void>();
	private closed = false;
	private readonly editorChanged: () => void;
	private editor!: SessionEditor;

	constructor(options: {
		id: string;
		fileId: string;
		path: string;
		format: Format;
		base: Snapshot;
		handler: Handler;
		vault: VaultPort;
		token: WritableToken | null;
		registry: SessionRegistry;
		onChanged: () => void;
	}) {
		this.id = options.id;
		this.fileId = options.fileId;
		this.path = options.path;
		this.format = options.format;
		this.base = options.base;
		this.handler = options.handler;
		this.vault = options.vault;
		this.token = options.token;
		this.registry = options.registry;
		this.editorChanged = options.onChanged;
	}

	subscribe(listener: (event: SessionEvent) => void): () => void {
		this.listeners.add(listener);
		return () => this.listeners.delete(listener);
	}

	emit(event: SessionEvent): void {
		for (const listener of this.listeners) listener(event);
	}

	writable(): boolean {
		return this.token !== null && !this.closed && this.registry.isOwner(this.fileId, this.token);
	}

	/** True when nothing of what the editor shows can be written back to the file, which can only be saved as a copy. */
	copyOnly(): boolean {
		return this.editor.copyOnly?.() ?? false;
	}

	revision(): number {
		return this.revisionValue;
	}

	savedRevision(): number {
		return this.savedRevisionValue;
	}

	dirty(): boolean {
		return this.revisionValue !== this.savedRevisionValue;
	}

	markChanged(): void {
		if (this.closed) return;
		this.revisionValue++;
		this.emit({ kind: 'changed' });
		this.editorChanged();
	}

	markSaved(revision: number, hash: string, bytes: Uint8Array): void {
		this.savedRevisionValue = Math.max(this.savedRevisionValue, revision);
		this.base = {
			id: `${this.fileId}:${revision}`,
			path: this.path,
			format: this.format,
			bytes,
			hash,
		};
		// The editor is told what the file holds now, for what it says of its changes from here on.
		this.editor.saved?.(bytes);
		this.emit({ kind: 'saved', revision, hash });
	}

	verify(candidate: Candidate): Promise<Verdict> {
		return this.handler.verify(this.base, candidate);
	}

	/**
	 * Whether two exports of this document are one draft. An engine that stamps each export with the time it
	 * was made says of two exports itself; without that, only equal bytes are.
	 */
	sameDraft(first: Uint8Array, second: Uint8Array): Promise<boolean> {
		return this.handler.sameDraft ? this.handler.sameDraft(first, second) : Promise.resolve(equalBytes(first, second));
	}

	async exportCandidate(): Promise<Candidate> {
		return this.editor.serialize();
	}

	/** What a copy of the document is written from: what the editor gives for a copy when it has that of its own, and else the document itself. */
	async exportCopy(): Promise<Candidate> {
		return this.editor.serializeCopy ? this.editor.serializeCopy() : this.editor.serialize();
	}

	setEditor(editor: SessionEditor): void {
		this.editor = editor;
	}

	/**
	 * Gives the session a new editor opened on a draft in place of the one it had, as a restored recovery
	 * draft is: the draft is the session's one change since what is on the disk. The editor counts its own
	 * changes from where it starts, so the session's count is what says the document is not the file's.
	 */
	restoreEditor(editor: SessionEditor): void {
		this.setEditor(editor);
		this.markChanged();
	}

	async flushInput(settle?: boolean): Promise<void> {
		await this.editor.flushInput(settle);
	}

	/** Whether the editor says the user is typing into the document now. */
	inputPending(): boolean {
		return this.editor.inputPending?.() ?? false;
	}

	rename(path: string): void {
		this.path = path;
		this.registry.rename(this.fileId, path);
		this.base = { ...this.base, path };
	}

	close(): void {
		if (this.closed) return;
		this.closed = true;
		if (this.token) this.registry.release(this.token);
		this.listeners.clear();
	}

	invalidate(): void {
		this.closed = true;
		this.registry.invalidate(this.fileId);
		this.emit({ kind: 'error', error: new AppError('not-found', '文件已删除或失效') });
		this.listeners.clear();
	}

	get isClosed(): boolean {
		return this.closed;
	}

	canWrite(): boolean {
		return this.writable();
	}

	vaultPort(): VaultPort {
		return this.vault;
	}
}
