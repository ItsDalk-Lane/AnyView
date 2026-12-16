import { AppError, type Candidate, type CandidateDeclaration, type Format } from './contracts';

export type RecoveryStatus = 'pending' | 'verified' | 'conflict' | 'saved';

export type RecoveryEntry = {
	id: string;
	/**
	 * What the record is filed under in the database: where its file is in the vault. An earlier version filed it
	 * under the identity the session that kept it had been given, which every start of the plugin hands out anew,
	 * and a draft kept before a restart was not found after it; those records are filed under their file's path.
	 */
	fileId: string;
	/** Where the file is in the vault; a rename of the file or of a folder above it moves the record with it. */
	path: string;
	format: Format;
	baseHash: string;
	candidateHash: string;
	bytes: Uint8Array;
	/** Bytes the write would have replaced, kept for pre-write recovery. */
	baseBytes?: Uint8Array;
	revision: number;
	engineVersion: string;
	createdAt: number;
	status: RecoveryStatus;
	/** What the editor said of its changes when the draft was made; put back on the draft when it is verified again. */
	declaration?: CandidateDeclaration;
};

const PACKAGES: ReadonlySet<Format> = new Set(['docx', 'xlsx', 'pptx']);

/**
 * A recovery draft as its verifier sees it again, when it is saved as a copy: with what its editor said
 * of its changes when it was made. A draft from before that was kept says no more than that the
 * document as a whole was edited, which is what the verifier of an Office package can hold it to; the
 * other formats hold a draft to what was changed where, and refuse one that does not say.
 */
export function candidateOf(entry: RecoveryEntry): Candidate {
	return {
		revision: entry.revision,
		bytes: entry.bytes,
		changedParts: entry.declaration?.changedParts ?? (PACKAGES.has(entry.format) ? ['document'] : []),
		intent: entry.declaration?.intent,
		writeMode: entry.declaration?.writeMode,
	};
}

/** What a recovery record means to the user once its file is opened again. */
export type RecoveryClass = 'unsaved' | 'conflict' | 'history';

/** The statuses of a record whose content did not reach the file, and still may: what became of it is the user's to say. */
const WAITING: ReadonlySet<RecoveryStatus> = new Set(['pending', 'verified']);
/** How much a status says: a record is not brought down to a status that says less. */
const RANK: Record<RecoveryStatus, number> = { pending: 0, verified: 1, conflict: 2, saved: 3 };

/**
 * What a record is, given what is on the disk now. A record whose content is the file's, or that is marked
 * saved, is history. One marked conflict, or whose base is nowhere on the disk, has lost its base and can only
 * be saved beside the file. One still on its base was never written, and can be restored as it is.
 */
export function recoveryClass(entry: RecoveryEntry, diskHash: string): RecoveryClass {
	if (entry.candidateHash === diskHash || entry.status === 'saved') return 'history';
	if (entry.status === 'conflict') return 'conflict';
	return entry.baseHash === diskHash ? 'unsaved' : 'conflict';
}

/** The records of a file, newest first, apart: those the user has something to do about, and those that are only history. */
export function sortRecovery(entries: readonly RecoveryEntry[], diskHash: string): { attention: RecoveryEntry[]; history: RecoveryEntry[] } {
	const unsaved: RecoveryEntry[] = [];
	const conflict: RecoveryEntry[] = [];
	const history: RecoveryEntry[] = [];
	// Each as it comes, which is newest first; what can be restored as it is is put before what has lost its base.
	for (const entry of entries) {
		const class_ = recoveryClass(entry, diskHash);
		if (class_ === 'history') history.push(entry);
		else (class_ === 'unsaved' ? unsaved : conflict).push(entry);
	}
	return { attention: [...unsaved, ...conflict], history };
}

/** What a tab says of the records that wait for the user; nothing when none do. */
export function recoveryNotice(attention: readonly RecoveryEntry[], diskHash: string): string | null {
	if (attention.length === 0) return null;
	const unsaved = attention.filter((entry) => recoveryClass(entry, diskHash) === 'unsaved').length;
	const said: string[] = [];
	if (unsaved > 0) said.push(`${unsaved} 份未保存的恢复稿`);
	if (attention.length - unsaved > 0) said.push(`${attention.length - unsaved} 份与磁盘版本冲突的恢复稿`);
	return `发现 ${said.join('、')}。`;
}

/**
 * What is said as a tab with changes not on the disk closes, once its last save has ended — and the tab's own
 * status line with it. A save that could not write keeps its draft and ends without an error of its own, so the
 * one who closed the tab was told nothing until the file was opened again. Said by what is so: that drafts wait
 * for the file, or — when none could be kept — that the changes went with the tab. Nothing is said when all
 * of them were written.
 */
export function closingNotice(stillDirty: boolean, attention: readonly RecoveryEntry[]): string | null {
	if (!stillDirty) return null;
	if (attention.length > 0) return `AnyView：关闭前未能保存，${attention.length} 份恢复稿已保留；再次打开这个文件时会提示。`;
	return 'AnyView：关闭前未能保存，改动没有写入文件，也没有留下恢复稿。';
}

/**
 * The records of a file that a save has made history, and are to be marked saved: those whose content is what
 * was written, and the draft the editor was restored from, whatever was written of it since. A record marked
 * conflict is left alone: it was kept beside a file that had moved on, and still says so.
 */
export function settledBySave(entries: readonly RecoveryEntry[], hash: string, restoredFromId: string | null): RecoveryEntry[] {
	return entries.filter(
		(entry) =>
			entry.status !== 'conflict' && entry.status !== 'saved' && (entry.candidateHash === hash || entry.id === restoredFromId),
	);
}

/** Whether a status says more than another: a record is brought up to it, and never down. */
export function saysMore(status: RecoveryStatus, than: RecoveryStatus): boolean {
	return RANK[status] > RANK[than];
}

/**
 * Whether two records are of one draft as far as anything but their content can say: of the same file (at the
 * same path), made from the same base, and neither of them history. A save that keeps failing stores the same
 * draft again at every try; one record of it is enough, whatever came of the latest try. History stands apart,
 * and a draft of another base is another version, kept as its own record.
 */
function alike(entry: RecoveryEntry, incoming: RecoveryEntry): boolean {
	return (
		entry.path === incoming.path &&
		entry.baseHash === incoming.baseHash &&
		entry.status !== 'saved' &&
		incoming.status !== 'saved' &&
		(entry.status === incoming.status || WAITING.has(entry.status) || WAITING.has(incoming.status))
	);
}

/** The record already kept that a new one says the same of, as equal bytes. */
export function sameDraft(entries: readonly RecoveryEntry[], incoming: RecoveryEntry): RecoveryEntry | undefined {
	return entries.find((entry) => alike(entry, incoming) && entry.candidateHash === incoming.candidateHash);
}

/**
 * The record already kept that a new one says the same of, with what its format says of two drafts that are
 * not the same bytes. An engine that stamps each export with the time it was made gives one draft two hashes;
 * the format's own word is asked for then, and a draft that is another content is another version, kept as its
 * own record.
 */
export async function sameVersion(
	entries: readonly RecoveryEntry[],
	incoming: RecoveryEntry,
	equivalent: (kept: RecoveryEntry, incoming: RecoveryEntry) => Promise<boolean>,
): Promise<RecoveryEntry | undefined> {
	const exact = sameDraft(entries, incoming);
	if (exact) return exact;
	for (const entry of entries) {
		if (alike(entry, incoming) && (await equivalent(entry, incoming))) return entry;
	}
	return undefined;
}

/**
 * What is left of a file's waiting records once those that are one draft are kept once. Records kept before
 * an engine's stamps were known to be no edit came out as several of one draft: of those the newest stays,
 * saying the most any of them said, and the others are let go — only those the format itself says are one
 * draft, never what is another content. What was saved is history, and is not touched.
 */
export async function compactRecovery(
	entries: readonly RecoveryEntry[],
	equivalent: (kept: RecoveryEntry, other: RecoveryEntry) => Promise<boolean>,
): Promise<{ keep: RecoveryEntry[]; drop: RecoveryEntry[] }> {
	const keep: RecoveryEntry[] = [];
	const drop: RecoveryEntry[] = [];
	const said: Map<string, RecoveryStatus> = new Map();
	const waiting = [...entries].sort((a, b) => b.createdAt - a.createdAt).filter((entry) => entry.status !== 'saved');
	for (const entry of waiting) {
		let same = keep.find((one) => alike(one, entry) && one.candidateHash === entry.candidateHash);
		if (!same) {
			for (const one of keep) {
				if (!alike(one, entry)) continue;
				if (await equivalent(one, entry)) {
					same = one;
					break;
				}
			}
		}
		if (!same) {
			keep.push(entry);
			said.set(entry.id, entry.status);
		} else {
			drop.push(entry);
			if (saysMore(entry.status, said.get(same.id) ?? same.status)) said.set(same.id, entry.status);
		}
	}
	return {
		keep: keep.map((entry) => {
			const status = said.get(entry.id) ?? entry.status;
			return status === entry.status ? entry : { ...entry, status };
		}),
		drop,
	};
}

/**
 * Where recovery records are kept. A record is found by the file's path in the vault, never by the identity a
 * session was given: the application numbers files anew at every start, and a draft kept before a restart has
 * to be found after it. What a record may do to the file it is found for is decided by content alone — it can
 * be written over the file only from the base the file still holds — so a new file made at a path is never
 * taken for the old one in anything that writes.
 */
export interface RecoveryStore {
	available(): Promise<boolean>;
	/** Keeps a record, or finds one kept that says the same; answers with the id of the record kept. */
	put(entry: RecoveryEntry): Promise<string>;
	/** The records of the file at this path, newest first. */
	list(path: string): Promise<RecoveryEntry[]>;
	/** A file, or a folder with all that is in it, was renamed: its records follow to the new path. */
	move(oldPath: string, newPath: string): Promise<void>;
	remove(id: string): Promise<void>;
	mark(id: string, status: RecoveryStatus): Promise<void>;
	clearAll(): Promise<void>;
	/** Lets go of whatever is held, as the plugin is unloaded; the records stay. */
	close(): void;
}

/** The path a record takes when what it is under was renamed; null when it is not under it. */
function movedTo(entry: RecoveryEntry, oldPath: string, newPath: string): string | null {
	if (entry.path === oldPath) return newPath;
	return entry.path.startsWith(`${oldPath}/`) ? `${newPath}${entry.path.slice(oldPath.length)}` : null;
}

export class MemoryRecoveryStore implements RecoveryStore {
	readonly entries: RecoveryEntry[] = [];
	readonly limits: { maxEntries?: number; failOnPut?: boolean };

	constructor(limits: { maxEntries?: number; failOnPut?: boolean } = {}) {
		this.limits = limits;
	}

	async available(): Promise<boolean> {
		return true;
	}

	async put(entry: RecoveryEntry): Promise<string> {
		if (this.limits.failOnPut) throw new AppError('resource-limit', '恢复数据库空间不足');
		const same = sameDraft(this.entries, entry);
		if (same) {
			if (saysMore(entry.status, same.status)) same.status = entry.status;
			return same.id;
		}
		this.entries.push({ ...entry, bytes: Uint8Array.from(entry.bytes) });
		const limit = this.limits.maxEntries;
		if (limit !== undefined) {
			const kept: RecoveryEntry[] = [];
			const sorted = [...this.entries].sort((a, b) => b.createdAt - a.createdAt);
			let keptCount = 0;
			for (const item of sorted) {
				// Only what was saved is history, and only history is let go of.
				if (item.status === 'saved') {
					if (keptCount < limit) {
						kept.push(item);
						keptCount++;
					}
				} else {
					kept.push(item);
				}
			}
			this.entries.length = 0;
			this.entries.push(...kept.sort((a, b) => a.createdAt - b.createdAt));
		}
		return entry.id;
	}

	async list(path: string): Promise<RecoveryEntry[]> {
		return this.entries
			.filter((entry) => entry.path === path)
			.sort((a, b) => b.createdAt - a.createdAt);
	}

	async move(oldPath: string, newPath: string): Promise<void> {
		if (oldPath === newPath) return;
		for (const entry of this.entries) {
			const path = movedTo(entry, oldPath, newPath);
			if (path !== null) entry.path = path;
		}
	}

	async remove(id: string): Promise<void> {
		const index = this.entries.findIndex((entry) => entry.id === id);
		if (index >= 0) this.entries.splice(index, 1);
	}

	async mark(id: string, status: RecoveryStatus): Promise<void> {
		const entry = this.entries.find((item) => item.id === id);
		if (entry) entry.status = status;
	}

	async clearAll(): Promise<void> {
		this.entries.length = 0;
	}

	close(): void {}
}

const DB_NAME_PREFIX = 'anyview-recovery-';
const STORE = 'drafts';
/**
 * The layout of the database is the one the first version made, and stays that. A database is not brought to
 * another layout while a window that still runs an earlier version holds it: the change would wait on that
 * window, and with it every save.
 */
const DB_VERSION = 1;

/** The key the records of the file at a path are kept under, in the database's index of file ids. */
export function recoveryKey(path: string): string {
	return `path:${path}`;
}

function requestToPromise<T>(request: IDBRequest<T>): Promise<T> {
	return new Promise((resolve, reject) => {
		request.onsuccess = () => resolve(request.result);
		request.onerror = () => reject(request.error ?? new Error('IndexedDB request failed'));
	});
}

function transactionDone(transaction: IDBTransaction): Promise<void> {
	return new Promise((resolve, reject) => {
		transaction.oncomplete = () => resolve();
		transaction.onerror = () => reject(transaction.error ?? new Error('IndexedDB transaction failed'));
		transaction.onabort = () => reject(transaction.error ?? new Error('IndexedDB transaction aborted'));
	});
}

/** Goes through every record of a store and hands each cursor to what is given; there are few records, and no index answers a prefix. */
function throughStore(store: IDBObjectStore, visit: (cursor: IDBCursorWithValue) => void): Promise<void> {
	return new Promise((resolve, reject) => {
		const request = store.openCursor();
		request.onsuccess = () => {
			const cursor = request.result;
			if (!cursor) {
				resolve();
				return;
			}
			visit(cursor);
			cursor.continue();
		};
		request.onerror = () => reject(request.error ?? new Error('IndexedDB cursor failed'));
	});
}

export class IndexedDbRecoveryStore implements RecoveryStore {
	private db: IDBDatabase | null = null;
	private opening: Promise<IDBDatabase> | null = null;
	/** Whether the records an earlier version kept have been filed under where their files are, at this start. */
	private adopted = false;

	constructor(private readonly namespace: string) {}

	private open(): Promise<IDBDatabase> {
		if (this.db) return Promise.resolve(this.db);
		if (this.opening) return this.opening;
		if (typeof indexedDB === 'undefined') {
			return Promise.reject(new AppError('engine-unavailable', '当前环境没有可用的本地数据库'));
		}
		this.opening = new Promise((resolve, reject) => {
			const request = indexedDB.open(`${DB_NAME_PREFIX}${this.namespace}`, DB_VERSION);
			request.onupgradeneeded = () => {
				const store = request.result.createObjectStore(STORE, { keyPath: 'id' });
				store.createIndex('fileId', 'fileId');
				store.createIndex('createdAt', 'createdAt');
			};
			request.onsuccess = () => {
				const db = request.result;
				// Another version asks for the database: this connection stands back instead of keeping it from its change.
				db.onversionchange = () => {
					if (this.db === db) this.db = null;
					db.close();
				};
				this.db = db;
				resolve(db);
			};
			request.onerror = () => reject(request.error ?? new Error('IndexedDB open failed'));
			request.onblocked = () => reject(new AppError('resource-limit', '恢复记录数据库正被本插件的另一版本占用'));
		});
		const opening = this.opening;
		// A try that failed is not held on to: the next ask opens the database again.
		void opening.catch(() => {
			if (this.opening === opening) this.opening = null;
		});
		return opening;
	}

	/**
	 * The database, with the records an earlier version kept filed where this one finds them. That version filed
	 * a record under the number its start of the plugin had given the file, and the next start gives the file
	 * another: the records are filed under the file's path instead, once at each start of the plugin.
	 */
	private async opened(): Promise<IDBDatabase> {
		const db = await this.open();
		if (!this.adopted) {
			await this.adoptEarlier(db);
			this.adopted = true;
		}
		return db;
	}

	private async adoptEarlier(db: IDBDatabase): Promise<void> {
		const transaction = db.transaction(STORE, 'readwrite');
		await throughStore(transaction.objectStore(STORE), (cursor) => {
			const entry = cursor.value as RecoveryEntry;
			if (typeof entry.path !== 'string' || entry.fileId === recoveryKey(entry.path)) return;
			cursor.update({ ...entry, fileId: recoveryKey(entry.path) });
		});
		await transactionDone(transaction);
	}

	async available(): Promise<boolean> {
		try {
			const db = await this.opened();
			const transaction = db.transaction(STORE, 'readonly');
			await requestToPromise(transaction.objectStore(STORE).count());
			return true;
		} catch {
			return false;
		}
	}

	async put(entry: RecoveryEntry): Promise<string> {
		const db = await this.opened();
		const same = sameDraft(await this.list(entry.path), entry);
		if (same) {
			if (saysMore(entry.status, same.status)) await this.mark(same.id, entry.status);
			return same.id;
		}
		const transaction = db.transaction(STORE, 'readwrite');
		transaction.objectStore(STORE).put(entry);
		await transactionDone(transaction);
		// A read-back proves the transaction is durable enough for recovery.
		const stored = await requestToPromise(
			db.transaction(STORE, 'readonly').objectStore(STORE).get(entry.id) as IDBRequest<RecoveryEntry | undefined>,
		);
		if (!stored || stored.candidateHash !== entry.candidateHash) {
			throw new AppError('write-failed', '恢复稿写入后无法读回');
		}
		await this.trim(entry.path);
		return entry.id;
	}

	private async trim(path: string): Promise<void> {
		const entries = await this.list(path);
		// Keep the two newest of what was saved. A draft that did not reach the file — waiting, verified or in
		// conflict — is the only copy of content the user has not got elsewhere, and is never trimmed.
		const history = entries.filter((entry) => entry.status === 'saved');
		for (const entry of history.slice(2)) {
			await this.remove(entry.id);
		}
	}

	/** The records of the file at this path; those kept by the first version, under the number of its start, with them. */
	async list(path: string): Promise<RecoveryEntry[]> {
		const db = await this.opened();
		const transaction = db.transaction(STORE, 'readonly');
		const rows = await requestToPromise(transaction.objectStore(STORE).index('fileId').getAll(recoveryKey(path)) as IDBRequest<RecoveryEntry[]>);
		return rows.sort((a, b) => b.createdAt - a.createdAt);
	}

	async move(oldPath: string, newPath: string): Promise<void> {
		if (oldPath === newPath) return;
		const db = await this.opened();
		const transaction = db.transaction(STORE, 'readwrite');
		await throughStore(transaction.objectStore(STORE), (cursor) => {
			const entry = cursor.value as RecoveryEntry;
			const path = movedTo(entry, oldPath, newPath);
			if (path !== null) cursor.update({ ...entry, path, fileId: recoveryKey(path) });
		});
		await transactionDone(transaction);
	}

	async remove(id: string): Promise<void> {
		const db = await this.opened();
		const transaction = db.transaction(STORE, 'readwrite');
		transaction.objectStore(STORE).delete(id);
		await transactionDone(transaction);
	}

	async mark(id: string, status: RecoveryStatus): Promise<void> {
		const db = await this.opened();
		const transaction = db.transaction(STORE, 'readwrite');
		const store = transaction.objectStore(STORE);
		const entry = await requestToPromise(store.get(id) as IDBRequest<RecoveryEntry | undefined>);
		if (entry) store.put({ ...entry, status });
		await transactionDone(transaction);
		// A record that has just become history is history like the rest: the two newest saves of a file are kept.
		if (entry && status === 'saved') await this.trim(entry.path);
	}

	async clearAll(): Promise<void> {
		const db = await this.opened();
		const transaction = db.transaction(STORE, 'readwrite');
		transaction.objectStore(STORE).clear();
		await transactionDone(transaction);
	}

	close(): void {
		// Lets go of the database, as the plugin is unloaded, so that a later version of it is not kept from it.
		const db = this.db;
		this.db = null;
		this.opening = null;
		this.adopted = false;
		db?.close();
	}
}
