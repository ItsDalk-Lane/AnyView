import { AppError, type Candidate, type Context, type Display, type EditSession, type Handler, type Snapshot, type Verdict } from '../../src/core/contracts';
import { sha256Hex } from '../../src/core/bytes';
import { DocumentSession, SessionRegistry } from '../../src/core/session';
import { MemoryRecoveryStore } from '../../src/core/draft';
import { SaveCoordinator } from '../../src/core/save';
import type { MemoryVault } from './memory-vault';
import type { SessionEvent } from '../../src/core/session';

export class MockHandler implements Handler {
	constructor(public verdict: Verdict | ((base: Snapshot, next: Candidate) => Verdict) = { kind: 'safe' }) {}

	async preview(): Promise<Display> {
		throw new AppError('unsupported', 'preview not used');
	}

	async edit(_file: Snapshot, _ctx: Context): Promise<EditSession> {
		throw new AppError('unsupported', 'edit not used');
	}

	async verify(base: Snapshot, next: Candidate): Promise<Verdict> {
		return typeof this.verdict === 'function' ? this.verdict(base, next) : this.verdict;
	}
}

export class FakeEditor {
	text: string;
	serializeStarted: (() => void) | null = null;
	serializeGate: Promise<void> | null = null;
	releaseSerialize: (() => void) | null = null;
	compositionGate: Promise<void> | null = null;
	compositionStarted: (() => void) | null = null;
	undoCount = 0;
	redoCount = 0;
	disposed = false;
	/** When set, the editor itself declares the export unsafe to write in place. */
	writeMode: Candidate['writeMode'];
	intent: readonly string[] | null = null;
	/** True while the user is typing into the document. */
	typing = false;
	/** Refuses an export while the user is typing, as an editor that cannot say so any sooner does. */
	refusesWhileTyping = false;
	/** What each flush was asked: true of a save someone asked for. */
	settled: boolean[] = [];
	private readonly sessionRef: () => DocumentSession;
	private readonly onChange: () => void;

	constructor(text: string, sessionRef: () => DocumentSession, onChange: () => void) {
		this.text = text;
		this.sessionRef = sessionRef;
		this.onChange = onChange;
	}

	setText(text: string): void {
		this.text = text;
		this.onChange();
	}

	async flushInput(settle?: boolean): Promise<void> {
		this.settled.push(settle === true);
		// A save someone asked for ends the typing, as settling input does.
		if (settle) this.typing = false;
		if (this.compositionGate) {
			this.compositionStarted?.();
			await this.compositionGate;
			this.compositionGate = null;
		}
	}

	inputPending(): boolean {
		return this.typing;
	}

	async serialize(): Promise<Candidate> {
		if (this.refusesWhileTyping && this.typing) throw new AppError('input-pending', '单元格还在输入中');
		const revision = this.sessionRef().revision();
		const bytes = new TextEncoder().encode(this.text);
		const snapshotText = this.text;
		if (this.serializeGate) {
			this.serializeStarted?.();
			await this.serializeGate;
		}
		return {
			revision,
			bytes,
			changedParts: ['test'],
			intent: this.intent ?? [`snapshot:${sha256Hex(new TextEncoder().encode(snapshotText))}`],
			writeMode: this.writeMode,
		};
	}

	revision(): number {
		return this.sessionRef().revision();
	}

	async undo(): Promise<void> {
		this.undoCount++;
	}

	async redo(): Promise<void> {
		this.redoCount++;
	}

	dispose(): void {
		this.disposed = true;
	}

	resize(): void {}
}

export type Harness = {
	vault: MemoryVaultLike;
	registry: SessionRegistry;
	coordinator: SaveCoordinator;
	recovery: MemoryRecoveryStore;
	session: DocumentSession;
	editor: FakeEditor;
	events: SessionEvent[];
};

type MemoryVaultLike = MemoryVault;

export function createHarness(
	vault: MemoryVaultLike,
	path: string,
	options: {
		format?: Snapshot['format'];
		handler?: Handler;
			recovery?: MemoryRecoveryStore | null;
			watchChanges?: boolean;
			/** The identity the application gave this file. It numbers files anew at every start, which a test can play. */
			identity?: string;
		} = {},
): Harness {
	const fileId = options.identity ?? `file:${path}`;
	const registry = new SessionRegistry();
	const token = registry.acquire(fileId, path);
	if (!token) throw new Error('cannot acquire test token');
	const bytes = vault.files.get(path);
	if (!bytes) throw new Error('missing fixture');
	const snapshot: Snapshot = {
		id: `${fileId}:${sha256Hex(bytes).slice(0, 8)}`,
		path,
		format: options.format ?? 'text',
		bytes,
		hash: sha256Hex(bytes),
	};
	const recovery = options.recovery === undefined ? new MemoryRecoveryStore() : options.recovery;
	const coordinator = new SaveCoordinator({
		recovery: recovery ?? undefined,
		debounceMs: 5,
		checkpointMs: 20,
		now: () => Date.now(),
	});
	const events: SessionEvent[] = [];
	let session!: DocumentSession;
	const editor = new FakeEditor(vault.text(path), () => session, () => {
		session.markChanged();
	});
	session = new DocumentSession({
		id: `session:${path}`,
		fileId,
		path,
		format: snapshot.format,
		base: snapshot,
		handler: options.handler ?? new MockHandler(),
		vault,
		registry,
		token,
		onChanged: () => {},
	});
	session.subscribe((event) => events.push(event));
	session.setEditor(editor);
	return { vault, registry, coordinator, recovery: recovery ?? new MemoryRecoveryStore(), session, editor, events };
}

export function defer(): { promise: Promise<void>; resolve: () => void } {
	let resolve!: () => void;
	const promise = new Promise<void>((done) => {
		resolve = done;
	});
	return { promise, resolve };
}
