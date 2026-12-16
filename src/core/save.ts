import { AppError, isAppError, type Candidate, type ErrorCode, type Verdict } from './contracts';
import { recoveryKey, saysMore, sameVersion, settledBySave, type RecoveryEntry, type RecoveryStore } from './draft';
import type { DocumentSession } from './session';
import { sha256Hex } from './bytes';
import { normalizeVaultPath, type VaultPort } from './vault';

export type SaveOptions = {
	/** Skips the debounce and waits until the requested revision is on disk. */
	immediate?: boolean;
	/** A candidate below this revision is not enough; the loop saves again. */
	waitRevision?: number;
	reason?: 'auto' | 'manual' | 'checkpoint' | 'close';
};

type RunOutcome = 'saved' | 'unchanged' | 'stopped' | 'deferred';

type SessionState = {
	running: Promise<void> | null;
	pending: boolean;
	stopped: boolean;
	debounce: ReturnType<typeof setTimeout> | null;
	checkpoint: ReturnType<typeof setInterval> | null;
	lastChangedAt: number;
	/** Exports in a row, in one run, that found the document changed under them. */
	movedOn: number;
	/** The recovery record whose draft the session's editor was given, until something is saved of it. */
	restoredFrom: string | null;
};

/**
 * The most exports in a row that may find the document changed under them before the run stops and says so.
 * Typing goes on under a slow export now and then; an engine reporting a change of its own on every export
 * would otherwise keep the save going for ever.
 */
export const MOVED_ON_LIMIT = 6;

export type SaveCoordinatorOptions = {
	/** Fallback only; sessions normally carry their own bound vault port. */
	vault?: VaultPort;
	debounceMs?: number;
	checkpointMs?: number;
	recovery?: RecoveryStore;
	engineVersion?: string;
	now?: () => number;
	id?: () => string;
};

export type ConflictInfo = {
	path: string;
	baseHash: string;
	diskHash: string;
};

/**
 * Serializes every write for a vault file. A stale revision can never become
 * the saved baseline, and concurrent requests are folded into one task.
 */
export class SaveCoordinator {
	private readonly states = new Map<string, SessionState>();
	private readonly conflicts = new Map<string, ConflictInfo>();
	private readonly fallbackVault: VaultPort | null;
	private readonly recovery: RecoveryStore | null;
	private readonly debounceMs: number;
	private readonly checkpointMs: number;
	private readonly engineVersion: string;
	private readonly now: () => number;
	private readonly idFactory: () => string;
	private disposed = false;

	constructor(options: SaveCoordinatorOptions = {}) {
		this.fallbackVault = options.vault ?? null;
		this.recovery = options.recovery ?? null;
		this.debounceMs = options.debounceMs ?? 800;
		this.checkpointMs = options.checkpointMs ?? 10_000;
		this.engineVersion = options.engineVersion ?? 'anyview-1';
		this.now = options.now ?? (() => Date.now());
		this.idFactory = options.id ?? (() => `${this.now()}-${Math.random().toString(36).slice(2)}`);
	}

	private vaultOf(session: DocumentSession): VaultPort {
		const bound = session.vaultPort();
		return bound ?? this.fallbackVault ?? (() => {
			throw new AppError('engine-unavailable', '没有可用的库写入通道');
		})();
	}

	private stateOf(session: DocumentSession): SessionState {
		let state = this.states.get(session.id);
		if (!state) {
			state = {
				running: null,
				pending: false,
				stopped: false,
				debounce: null,
				checkpoint: null,
				lastChangedAt: this.now(),
				movedOn: 0,
				restoredFrom: null,
			};
			this.states.set(session.id, state);
		}
		return state;
	}

	/**
	 * The session's editor was given the draft of a recovery record. The draft is the session's one change since
	 * what is on the disk; once anything is saved of the session the record is history — whether what was saved
	 * is the draft as it was or what was typed after it — and is not left to say the file has moved on from it.
	 */
	restoredFrom(session: DocumentSession, recordId: string): void {
		this.stateOf(session).restoredFrom = recordId;
	}

	/** After a save: the draft the editor was restored from has done its work, and is history from now on. */
	private async settleRestored(session: DocumentSession, hash: string): Promise<void> {
		const state = this.states.get(session.id);
		const restored = state?.restoredFrom ?? null;
		if (!this.recovery || !restored) return;
		const entries = await this.recovery.list(session.path).catch(() => [] as RecoveryEntry[]);
		for (const entry of settledBySave(entries, hash, restored)) await this.markRecovery(entry.id, 'saved');
		if (state) state.restoredFrom = null;
	}

	/** Called after a semantic editor change. */
	changed(session: DocumentSession, options: { autoSave?: boolean } = {}): void {
		if (this.disposed || session.isClosed) return;
		const state = this.stateOf(session);
		state.lastChangedAt = this.now();
		if (options.autoSave === false) return;
		if (state.debounce) clearTimeout(state.debounce);
		state.debounce = setTimeout(() => {
			state.debounce = null;
			void this.kick(session);
		}, this.debounceMs);
		if (!state.checkpoint) {
			state.checkpoint = setInterval(() => {
				if (session.isClosed || !session.dirty()) {
					if (state.checkpoint) clearInterval(state.checkpoint);
					state.checkpoint = null;
					return;
				}
				void this.kick(session);
			}, this.checkpointMs);
		}
	}

	/** Cancels the debounce and saves. Resolves once the revision is covered. */
	async save(session: DocumentSession, options: SaveOptions = {}): Promise<void> {
		if (this.disposed || session.isClosed) return;
		const state = this.stateOf(session);
		if (state.debounce) {
			clearTimeout(state.debounce);
			state.debounce = null;
		}
		const target = options.waitRevision ?? session.revision();
		// Someone asked for this save: what they are typing is settled into it first.
		await this.kick(session, true);
		if (session.savedRevision() >= target || session.revision() === session.savedRevision()) {
			state.stopped = false;
			return;
		}
		if (state.stopped) return;
		// A request may have arrived between the loop exit and resolution.
		await this.kick(session, true);
	}

	private async kick(session: DocumentSession, settle = false): Promise<void> {
		const state = this.stateOf(session);
		state.pending = true;
		state.stopped = false;
		if (!state.running) {
			state.movedOn = 0;
			state.running = (async () => {
				while (state.pending && !this.disposed) {
					state.pending = false;
					const outcome = await this.runOnce(session, settle);
					if (outcome === 'stopped') {
						state.stopped = true;
						state.pending = false;
						break;
					}
					// A save made on its own waits for the user's typing; the change that ends it asks again.
					if (outcome === 'deferred') {
						state.pending = false;
						break;
					}
				}
			})();
			try {
				await state.running;
			} finally {
				state.running = null;
				if (state.pending) void this.kick(session, settle);
			}
		} else {
			await state.running;
			if (state.pending && !state.stopped && !this.disposed) await this.kick(session, settle);
		}
	}

	/** `settle` is true of a save someone asked for, which ends the typing under way to have it in the file. */
	private async runOnce(session: DocumentSession, settle: boolean): Promise<RunOutcome> {
		const state = this.stateOf(session);
		if (session.isClosed) return 'stopped';
		if (!session.writable()) {
			session.emit({
				kind: 'error',
				error: new AppError('permission', '本标签不是当前可写入者，未执行保存'),
			});
				return 'stopped';
			}
			// Nothing is saved to the file of what cannot be written back to it, and nothing is said: its one way is the copy,
			// which the tab asks for as that.
			if (session.copyOnly()) return 'stopped';
			// Nothing is said of a save that waits: the user is typing, and cutting them off is worse than being late.
			if (!settle && session.inputPending()) return 'deferred';
		session.emit({ kind: 'saving' });
		try {
			await session.flushInput(settle);
		} catch (error) {
			session.emit({ kind: 'error', error: this.toAppError(error, 'export-failed') });
			return 'stopped';
		}
		const revision = session.revision();
		let candidate: Candidate;
		try {
			candidate = await session.exportCandidate();
		} catch (error) {
			// The editor found typing under way that it could not see before: this too waits, and the status is put back
			// to what it says of changes not saved.
			if (!settle && isAppError(error) && error.code === 'input-pending') {
				session.emit({ kind: 'changed' });
				return 'deferred';
			}
			session.emit({ kind: 'error', error: this.toAppError(error, 'export-failed') });
			return 'stopped';
		}
		if (session.isClosed) return 'stopped';
		// Whether the document moved on while it was exported is read from one source: the session's own count, taken before and
		// after. An editor's count of its changes is another number, that starts with the editor: a draft restored into a new one has
		// the session at 1 and the editor at 0, and they stay that far apart for good.
		if (session.revision() !== revision) {
			state.movedOn++;
			if (state.movedOn >= MOVED_ON_LIMIT) {
				// Nothing typed can come of this: the run ends, the changes stay in the editor, and what was exported is kept as a draft.
				await this.keepDraft(session, candidate, revision);
				session.emit({
					kind: 'error',
					error: new AppError('export-failed', '导出期间文档一直在变化，本次保存已停止并保留了恢复稿；停止输入后再保存'),
				});
				return 'stopped';
			}
			// The UI moved on while exporting; save the newer revision instead.
			state.pending = true;
			return 'unchanged';
		}
		state.movedOn = 0;
		const bytes = candidate.bytes;
		const candidateHash = sha256Hex(bytes);
		const base = session.base;
		if (candidateHash === base.hash) {
			// No bytes changed: do not touch the file or create history.
			session.markSaved(revision, base.hash, base.bytes);
			return 'unchanged';
		}
		if (candidate.writeMode === 'copy-only') {
			session.emit({ kind: 'copy-only', reasons: candidate.copyNote ? [candidate.copyNote] : candidate.intent ?? ['当前格式只能另存副本'] });
			return 'stopped';
		}

		// Recovery must be durable before verification or any write can start.
		let recoveryId: string | null;
		try {
			recoveryId = await this.storeRecovery(session, candidate, revision, candidateHash, 'pending');
		} catch (error) {
			session.emit({ kind: 'error', error: this.toAppError(error, 'resource-limit') });
			return 'stopped';
		}

		let verdict: Verdict;
		try {
			verdict = await session.verify(candidate);
		} catch (error) {
			await this.markRecovery(recoveryId, 'pending');
			session.emit({ kind: 'error', error: this.toAppError(error, 'verify-failed') });
			return 'stopped';
		}
		if (verdict.kind === 'invalid') {
			await this.markRecovery(recoveryId, 'pending');
			session.emit({
				kind: 'error',
				error: new AppError('verify-failed', '候选文件无法复读，已保留恢复稿并停止覆盖'),
			});
			return 'stopped';
		}
		if (verdict.kind === 'copy-only') {
			await this.markRecovery(recoveryId, 'verified');
			session.emit({ kind: 'copy-only', reasons: verdict.reasons });
			return 'stopped';
		}

		let disk: Uint8Array;
		try {
			disk = await this.vaultOf(session).read(session.path);
		} catch (error) {
			session.emit({ kind: 'error', error: this.toAppError(error, 'not-found') });
			return 'stopped';
		}
		const diskHash = sha256Hex(disk);
		if (diskHash !== base.hash) {
			this.conflicts.set(session.id, { path: session.path, baseHash: base.hash, diskHash });
			if (recoveryId) await this.recovery?.mark(recoveryId, 'conflict');
			session.emit({ kind: 'conflict', reason: '原件已在其他位置被修改，未写入本次改动' });
			return 'stopped';
		}

		try {
			const port = this.vaultOf(session);
			if (typeof port.conditionalWrite === 'function') {
				const written = await port.conditionalWrite(session.path, disk, bytes);
				if (!written) {
					this.conflicts.set(session.id, {
						path: session.path,
						baseHash: base.hash,
						diskHash: sha256Hex(await port.read(session.path).catch(() => disk)),
					});
					if (recoveryId) await this.recovery?.mark(recoveryId, 'conflict');
					session.emit({ kind: 'conflict', reason: '原子写入时检测到外部修改，未写入本次改动' });
					return 'stopped';
				}
			} else {
				await port.write(session.path, bytes);
			}
		} catch (error) {
			if (recoveryId) await this.recovery?.mark(recoveryId, 'verified');
			session.emit({ kind: 'error', error: this.toAppError(error, 'write-failed') });
			return 'stopped';
		}
		let readback: Uint8Array;
		try {
			readback = await this.vaultOf(session).read(session.path);
		} catch (error) {
			if (recoveryId) await this.recovery?.mark(recoveryId, 'verified');
			session.emit({ kind: 'error', error: this.toAppError(error, 'readback-mismatch') });
			return 'stopped';
		}
		if (sha256Hex(readback) !== candidateHash) {
			if (recoveryId) await this.recovery?.mark(recoveryId, 'verified');
			session.emit({
				kind: 'error',
				error: new AppError('readback-mismatch', '写入后回读与候选不一致，请重试或另存'),
			});
			return 'stopped';
		}
		if (recoveryId) await this.recovery?.mark(recoveryId, 'saved');
		await this.settleRestored(session, candidateHash);
		this.conflicts.delete(session.id);
		session.markSaved(revision, candidateHash, bytes);
		// New input after revision capture stays dirty and schedules its own save.
		if (session.revision() !== session.savedRevision()) state.pending = true;
		return 'saved';
	}

	private async markRecovery(id: string | null, status: RecoveryEntry['status']): Promise<void> {
		if (!id) return;
		try {
			await this.recovery?.mark(id, status);
		} catch {
			// The record already exists with a previous status; keep it.
		}
	}

	private async storeRecovery(
		session: DocumentSession,
		candidate: Candidate,
		revision: number,
		candidateHash: string,
		status: RecoveryEntry['status'],
	): Promise<string | null> {
		if (!this.recovery) return null;
		try {
			const entry: RecoveryEntry = {
				id: this.idFactory(),
				// Filed under where the file is, not under the number this start of the plugin gave it.
				fileId: recoveryKey(session.path),
				path: session.path,
				format: session.format,
				baseHash: session.base.hash,
				candidateHash,
				bytes: Uint8Array.from(candidate.bytes),
				baseBytes: Uint8Array.from(session.base.bytes),
				revision,
				engineVersion: this.engineVersion,
				createdAt: this.now(),
				status,
				// What the editor said of the change stays with the draft, for when the draft is verified again.
				declaration: {
					changedParts: [...candidate.changedParts],
					intent: candidate.intent ? [...candidate.intent] : undefined,
					writeMode: candidate.writeMode,
				},
			};
				// The record kept, which is this one or one already kept that says the same. An engine that stamps each
				// export with the time it was made gives one draft two hashes; the format says of two exports
				// whether they are one draft, and one draft is kept once.
				const kept = this.recovery
					? await sameVersion(await this.recovery.list(session.path), entry, (a, b) => session.sameDraft(a.bytes, b.bytes))
					: undefined;
				if (kept) {
					if (saysMore(entry.status, kept.status)) await this.recovery?.mark(kept.id, entry.status);
					return kept.id;
				}
				return (await this.recovery?.put(entry)) ?? entry.id;
		} catch (error) {
			throw this.toAppError(error, 'resource-limit');
		}
	}

	/** Keeps what was exported as a draft, for a save that ends without writing. */
	private async keepDraft(session: DocumentSession, candidate: Candidate, revision: number): Promise<void> {
		const hash = sha256Hex(candidate.bytes);
		if (hash === session.base.hash) return;
		try {
			await this.storeRecovery(session, candidate, revision, hash, 'pending');
		} catch {
			// The error said of the save stands; a draft that could not be kept does not add another.
		}
	}

	/**
	 * Stores the current draft without writing the original. Used when
	 * autosave is off, on close, and when the page becomes hidden. What goes
	 * wrong is said on the session: the callers of a checkpoint do not wait
	 * for anything of it.
	 */
	async checkpoint(session: DocumentSession): Promise<void> {
		if (this.disposed || session.isClosed || !session.writable()) return;
		let candidate: Candidate | null = null;
		let revision = session.revision();
		try {
			// The page is going or hidden, or saving on its own is off: what was being typed belongs in the draft.
			await session.flushInput(true);
			// The document may move on under the export, as it did for a draft restored into a new editor; the last
			// of a few exports is kept rather than none, this being the last chance before the page goes.
			for (let attempt = 0; attempt < MOVED_ON_LIMIT; attempt++) {
				revision = session.revision();
				candidate = await session.exportCandidate();
				if (session.isClosed || session.revision() === revision) break;
			}
		} catch (error) {
			session.emit({ kind: 'error', error: this.toAppError(error, 'export-failed') });
			return;
		}
		if (!candidate || session.isClosed || sha256Hex(candidate.bytes) === session.base.hash) return;
		try {
			await this.storeRecovery(session, candidate, revision, sha256Hex(candidate.bytes), 'pending');
			await this.recovery?.available();
		} catch (error) {
			session.emit({ kind: 'error', error: this.toAppError(error, 'resource-limit') });
		}
	}

	isSaving(session: DocumentSession): boolean {
		return this.stateOf(session).running !== null;
	}

	/**
	 * Creates a new vault file; never deletes or overwrites an existing one.
	 * A copy-only candidate holds real edits whose overwrite was refused, so
	 * the new file gets those bytes; the original is left exactly as it was.
	 * What cannot be written back as it is, as a text in an encoding the runtime
	 * can only read, is given for the copy in the form it can be saved in.
	 */
	async saveAs(
		session: DocumentSession,
		targetPath: string,
	): Promise<{ path: string; hash: string; bytes: Uint8Array }> {
		const port = this.vaultOf(session);
		const path = normalizeVaultPath(targetPath);
		if ((await port.exists(path)) || path === session.path) {
			throw new AppError('conflict', '目标文件已存在，请换一个名称');
		}
		await session.flushInput(true);
		const candidate = await session.exportCopy();
		const verdict = await session.verify(candidate);
		if (verdict.kind === 'invalid') {
			throw new AppError('verify-failed', '候选文件无法复读，未创建副本', verdict.reasons);
		}
		const bytes = candidate.bytes;
		await port.create(path, bytes);
		const readback = await port.read(path);
		const hash = sha256Hex(readback);
		if (hash !== sha256Hex(bytes)) {
			throw new AppError('readback-mismatch', '副本写入后回读不一致');
		}
		return { path, hash, bytes };
	}

	conflictFor(session: DocumentSession): ConflictInfo | null {
		return this.conflicts.get(session.id) ?? null;
	}

	clearConflict(session: DocumentSession): void {
		this.conflicts.delete(session.id);
	}

	/** The recovery records of the file at a path: found by where the file is, so that a restart, which numbers files anew, loses none. */
	async recoveryEntries(path: string): Promise<RecoveryEntry[]> {
		return this.recovery ? this.recovery.list(path) : [];
	}

	disposeSession(session: DocumentSession): void {
		const state = this.states.get(session.id);
		if (state) {
			if (state.debounce) clearTimeout(state.debounce);
			if (state.checkpoint) clearInterval(state.checkpoint);
		}
		this.states.delete(session.id);
		this.conflicts.delete(session.id);
	}

	dispose(): void {
		this.disposed = true;
		for (const state of this.states.values()) {
			if (state.debounce) clearTimeout(state.debounce);
			if (state.checkpoint) clearInterval(state.checkpoint);
		}
		this.states.clear();
		this.conflicts.clear();
	}

	private toAppError(error: unknown, fallback: ErrorCode): AppError {
		if (isAppError(error)) return error;
		return new AppError(fallback, error instanceof Error ? error.message : String(error), error);
	}
}
