import { describe, expect, it } from 'vitest';
import type { Candidate, Handler } from '../../src/core/contracts';
import { candidateOf, compactRecovery, MemoryRecoveryStore, recoveryClass, recoveryNotice, settledBySave, sortRecovery, type RecoveryEntry } from '../../src/core/draft';
import { sha256Hex } from '../../src/core/bytes';
import { MemoryVault } from './memory-vault';
import { createHarness, FakeEditor, MockHandler, type Harness } from './session-harness';

/**
 * Scribe S15: a file saved and opened again said it had recovery drafts, all of them saved; a file whose
 * saves kept failing piled up fourteen waiting records, many of the same version and the same length.
 */

const FILE = 'file:a';
/** Where the file is: what its records are found by. */
const AT = '资料/a.txt';
const bytes = (text: string): Uint8Array => new TextEncoder().encode(text);
const hash = (text: string): string => sha256Hex(bytes(text));

let clock = 1_000;
function record(status: RecoveryEntry['status'], base: string, content: string, revision = 1): RecoveryEntry {
	clock += 60_000;
	return {
		id: `${status}:${base}:${content}`,
		fileId: FILE,
		path: AT,
		format: 'text',
		baseHash: hash(base),
		candidateHash: hash(content),
		bytes: bytes(content),
		baseBytes: bytes(base),
		revision,
		engineVersion: 'anyview-1',
		createdAt: clock,
		status,
	};
}

describe('what a recovery record means once the file is opened again (Scribe S15)', () => {
	it('S15.1 records of what was saved are history, and nothing is asked of the user', () => {
		const disk = hash('saved');
		const entries = [record('saved', 'older', 'saved', 1), record('saved', 'older', 'saved', 2)];
		const sorted = sortRecovery(entries, disk);
		expect(sorted.attention).toEqual([]);
		expect(sorted.history).toHaveLength(2);
		expect(recoveryNotice(sorted.attention, disk)).toBeNull();
		// A file saved once and opened again: the same.
		expect(recoveryNotice(sortRecovery([record('saved', 'base', 'saved')], disk).attention, disk)).toBeNull();
	});

	it('S15.2 a draft whose base is still the file is unsaved and can be restored; one whose base is gone can only be saved beside the file', () => {
		const disk = hash('base');
		const waiting = record('pending', 'base', 'edited');
		const moved = record('pending', 'base', 'edited');
		const conflict = record('conflict', 'base', 'edited');
		expect(recoveryClass(waiting, disk)).toBe('unsaved');
		expect(recoveryClass(conflict, disk)).toBe('conflict');
		// The file moved on to something else: the draft's base is nowhere on the disk.
		expect(recoveryClass(moved, hash('someone else'))).toBe('conflict');
		// The file came to hold the draft, whichever way: it was written.
		expect(recoveryClass(record('pending', 'base', 'edited'), hash('edited'))).toBe('history');
		const sorted = sortRecovery([waiting, conflict, record('saved', 'base', 'saved')], disk);
		// What can be restored as it is is put before what has lost its base.
		expect(sorted.attention.map((entry) => recoveryClass(entry, disk))).toEqual(['unsaved', 'conflict']);
		expect(sorted.history).toHaveLength(1);
		expect(recoveryNotice(sorted.attention, disk)).toContain('1 份未保存');
		expect(recoveryNotice(sorted.attention, disk)).toContain('1 份与磁盘版本冲突');
	});
});

describe('records that say the same thing (Scribe S15)', () => {
	it('S15.3 a save that keeps failing does not pile up records of the same draft', async () => {
		const store = new MemoryRecoveryStore();
		let kept = '';
		for (let attempt = 0; attempt < 14; attempt++) kept = await store.put(record('pending', 'base', 'edited'));
		const entries = await store.list(AT);
		expect(entries).toHaveLength(1);
		expect(entries[0]?.id).toBe(kept);
		expect(entries[0]?.status).toBe('pending');
	});

	it('S15.4 every distinct version is kept, and a record of another file or another base is not taken for it', async () => {
		const store = new MemoryRecoveryStore();
		await store.put(record('pending', 'base', 'one'));
		await store.put(record('pending', 'base', 'two'));
		await store.put(record('pending', 'base', 'three'));
		const otherBase = { ...record('pending', 'other base', 'one'), id: 'elsewhere' };
		await store.put(otherBase);
		const otherFile = { ...record('pending', 'base', 'one'), id: 'other-file', fileId: 'file:b', path: '资料/b.txt' };
		await store.put(otherFile);
		expect(await store.list(AT)).toHaveLength(4);
		expect(await store.list('资料/b.txt')).toHaveLength(1);
	});

	it('S15.5 what became of a draft is kept through its repeats: verified stays verified, a conflict is not washed out by a later try', async () => {
		const store = new MemoryRecoveryStore();
		const id = await store.put(record('pending', 'base', 'edited'));
		await store.put(record('verified', 'base', 'edited'));
		expect((await store.list(AT))[0]).toMatchObject({ id, status: 'verified' });
		await store.mark(id, 'conflict');
		await store.put(record('pending', 'base', 'edited'));
		expect((await store.list(AT))[0]).toMatchObject({ id, status: 'conflict' });
		// A record of a draft that reached the file is history, and a repeat of the draft is a record of its own.
		await store.mark(id, 'saved');
		await store.put(record('pending', 'base', 'edited'));
		expect((await store.list(AT)).map((entry) => entry.status).sort()).toEqual(['pending', 'saved']);
	});

	it('S15.6 a draft verified but never written is not history, and is not trimmed as history is', async () => {
		const store = new MemoryRecoveryStore({ maxEntries: 2 });
		for (const content of ['one', 'two', 'three', 'four']) await store.put(record('verified', 'base', content));
		expect(await store.list(AT)).toHaveLength(4);
		for (const content of ['five', 'six', 'seven']) await store.put({ ...record('saved', 'base', content), id: `saved:${content}` });
		const entries = await store.list(AT);
		expect(entries.filter((entry) => entry.status === 'verified')).toHaveLength(4);
		expect(entries.filter((entry) => entry.status === 'saved')).toHaveLength(2);
	});
});

describe('a draft restored and saved, and what is left to do (Scribe S15)', () => {
	it('S15.7 leaves nothing to attend to: the record of the draft becomes history, not a second record', async () => {
		const vault = new MemoryVault({ '资料/a.txt': 'base' });
		const h = createHarness(vault, '资料/a.txt');
		const baseHash = hash('base');
		// The draft of the failed save, as a tab finds it when the file is opened again.
		h.editor.setText('edited');
		await h.coordinator.checkpoint(h.session);
		expect(await h.recovery.list(h.session.path)).toHaveLength(1);
		// Restored into a new editor, then saved: the same draft once more, now written.
		h.editor.setText('edited');
		h.session.markChanged();
		await h.coordinator.save(h.session, { immediate: true, waitRevision: h.session.revision() });
		const entries = await h.recovery.list(h.session.path);
		expect(entries).toHaveLength(1);
		expect(entries[0]?.status).toBe('saved');
		const sorted = sortRecovery(entries, hash('edited'));
		expect(sorted.attention).toEqual([]);
		expect(recoveryNotice(sorted.attention, hash('edited'))).toBeNull();
		expect(baseHash).toBe(hash('base'));
	});

	it('S15.8 the record carries what its editor said, so that it can be verified again as it was', async () => {
		const vault = new MemoryVault({ '资料/a.txt': 'base' });
		const h = createHarness(vault, '资料/a.txt');
		h.editor.setText('edited');
		await h.coordinator.checkpoint(h.session);
		const [entry] = await h.recovery.list(h.session.path);
		expect(entry?.declaration?.changedParts).toEqual(['test']);
		expect(candidateOf(entry!)).toMatchObject({ changedParts: ['test'], bytes: bytes('edited') });
	});

	it('S15.9 a draft restored into the editor is history once anything is saved of it, typed after or not; other records are left as they are', async () => {
		const store = new MemoryRecoveryStore();
		const draftId = await store.put(record('pending', 'base', 'edited'));
		const otherId = await store.put(record('pending', 'base', 'another draft'));
		const conflictId = await store.put(record('conflict', 'base', 'a draft beside a moved file'));
		const before = await store.list(AT);
		// Typed after the restore: what is written is not the draft's own content, and the draft is done all the same.
		expect(settledBySave(before, hash('edited more'), draftId).map((entry) => entry.id)).toEqual([draftId]);
		// Saved as it was: one settle, not two.
		expect(settledBySave(before, hash('edited'), draftId).map((entry) => entry.id)).toEqual([draftId]);
		// Without a restore, only what was written is history.
		expect(settledBySave(before, hash('edited'), null).map((entry) => entry.id)).toEqual([draftId]);
		expect(settledBySave(before, hash('edited more'), null)).toEqual([]);
		for (const entry of settledBySave(before, hash('edited more'), draftId)) await store.mark(entry.id, 'saved');
		expect((await store.list(AT)).map((entry) => [entry.id, entry.status])).toEqual([
			[conflictId, 'conflict'],
			[otherId, 'pending'],
			[draftId, 'saved'],
		]);
		// The file now holds the typed draft: nothing is said of it, and only what truly waits for the user is.
		const sorted = sortRecovery(await store.list(AT), hash('edited more'));
		expect(sorted.history.map((entry) => entry.id)).toEqual([draftId]);
		expect(recoveryNotice(sorted.attention, hash('edited more'))).toBe('发现 2 份与磁盘版本冲突的恢复稿。');
	});
});

/**
 * Found while the fix was being verified in the real vault: a draft kept under one start of the plugin was not
 * found under the next. The application numbers the files it sees at every start, and the records had been filed
 * under that number.
 */
describe('records found again after the application or the plugin was restarted (Scribe S15)', () => {
	it('S15.10 a draft kept before a restart is offered after it, and is not kept a second time', async () => {
		const recovery = new MemoryRecoveryStore();
		const vault = new MemoryVault({ [AT]: 'base' });
		// Before the restart the file is the twelfth the application has seen; after it, the first.
		const before = createHarness(vault, AT, { recovery, identity: 'file-12:' + AT });
		before.editor.setText('edited');
		await before.coordinator.checkpoint(before.session);
		before.session.close();
		expect(await before.coordinator.recoveryEntries(AT)).toHaveLength(1);

		const after = createHarness(vault, AT, { recovery, identity: 'file-1:' + AT });
		expect(after.session.writable()).toBe(true);
		const entries = await after.coordinator.recoveryEntries(AT);
		expect(entries.map((entry) => [entry.status, new TextDecoder().decode(entry.bytes)])).toEqual([['pending', 'edited']]);
		// The same draft again from the new session, which was given another number, is the same record.
		after.editor.setText('edited');
		await after.coordinator.checkpoint(after.session);
		expect(await after.coordinator.recoveryEntries(AT)).toHaveLength(1);
		// Restored and saved as the report's tab does it; the draft is history, and nothing is left to attend to.
		after.coordinator.restoredFrom(after.session, entries[0]!.id);
		after.session.markChanged();
		await after.coordinator.save(after.session, { immediate: true, waitRevision: after.session.revision() });
		const kept = await after.coordinator.recoveryEntries(AT);
		expect(kept.map((entry) => entry.status)).toEqual(['saved']);
		expect(recoveryNotice(sortRecovery(kept, hash('edited')).attention, hash('edited'))).toBeNull();
		expect(vault.text(AT)).toBe('edited');
	});

	it('S15.11 a file, or a folder above it, renamed: the records follow, and nothing else moves', async () => {
		const store = new MemoryRecoveryStore();
		const draft = await store.put(record('pending', 'base', 'edited'));
		const beside = { ...record('pending', 'base', 'beside'), id: 'beside', path: '资料/旧目录/另一份.txt' };
		const lookalike = { ...record('pending', 'base', 'lookalike'), id: 'lookalike', path: '资料/旧目录二/文章.txt' };
		await store.put(beside);
		await store.put(lookalike);
		await store.move(AT, '资料/改名.txt');
		expect((await store.list(AT))).toHaveLength(0);
		expect((await store.list('资料/改名.txt')).map((entry) => entry.id)).toEqual([draft]);
		// A folder is renamed: all that is in it moves, and a folder whose name only starts the same does not.
		await store.move('资料/旧目录', '资料/新目录');
		expect((await store.list('资料/新目录/另一份.txt')).map((entry) => entry.id)).toEqual(['beside']);
		expect((await store.list('资料/旧目录二/文章.txt')).map((entry) => entry.id)).toEqual(['lookalike']);
		expect((await store.list('资料/旧目录/另一份.txt'))).toHaveLength(0);
	});
});

/**
 * Seen in the vault as the fix was verified: one edit, kept at a checkpoint and again when the tab closed,
 * came out as two “未保存的恢复稿”. The engine stamps each export with the time it was made, so the same draft
 * had two hashes.
 */
describe('one draft, exported twice with different stamps (Scribe S15)', () => {
	/** An editor as the Word engine is: every export carries the moment it was made. */
	class StampingEditor extends FakeEditor {
		stamps = 0;

		override async serialize(): Promise<Candidate> {
			const candidate = await super.serialize();
			this.stamps++;
			return { ...candidate, bytes: bytes(`${this.text}\n<!-- exported at ${this.stamps} -->`) };
		}
	}

	/** As the Word handler is: it says of two exports whether they are one draft, stamps aside. */
	class StampingHandler extends MockHandler {
		async sameDraft(first: Uint8Array, second: Uint8Array): Promise<boolean> {
			const text = (draft: Uint8Array): string => new TextDecoder().decode(draft).replace(/\n<!-- exported at \d+ -->$/, '');
			return text(first) === text(second);
		}
	}

	function stamped(handler?: Handler): Harness & { editor: StampingEditor } {
		const vault = new MemoryVault({ [AT]: 'base' });
		const h = createHarness(vault, AT, { handler });
		const editor = new StampingEditor('edited', () => h.session, () => h.session.markChanged());
		h.session.setEditor(editor);
		h.session.markChanged();
		return { ...h, editor };
	}

	it('S15.12 kept at a checkpoint and again when the tab closes, it is one record; typed after, it is another', async () => {
		const h = stamped(new StampingHandler());
		await h.coordinator.checkpoint(h.session);
		await h.coordinator.checkpoint(h.session);
		expect(h.editor.stamps).toBe(2);
		expect(await h.coordinator.recoveryEntries(AT)).toHaveLength(1);
		// What was typed after the first export is another version, and is kept as its own record.
		h.editor.setText('edited, then typed');
		await h.coordinator.checkpoint(h.session);
		const textOf = (draft: Uint8Array): string => new TextDecoder().decode(draft).replace(/\n<!-- exported at \d+ -->$/, '');
		expect((await h.coordinator.recoveryEntries(AT)).map((entry) => textOf(entry.bytes)).sort()).toEqual(['edited', 'edited, then typed']);
	});

	it('S15.13 a format that says nothing of two exports is held to their bytes: two exports that differ are two records', async () => {
		const h = stamped();
		await h.coordinator.checkpoint(h.session);
		await h.coordinator.checkpoint(h.session);
		expect(h.editor.stamps).toBe(2);
		expect(await h.coordinator.recoveryEntries(AT)).toHaveLength(2);
	});

	it('S15.14 records of one draft kept before the stamps were known are kept once when the file is opened again; another version is not touched', async () => {
		const store = new MemoryRecoveryStore();
		const text = (draft: Uint8Array): string => new TextDecoder().decode(draft);
		const stampedAt = (at: number, content: string, status: RecoveryEntry['status'] = 'pending'): RecoveryEntry => ({
			...record(status, 'base', `${content}<!-- ${at} -->`),
			id: `kept-${at}`,
			createdAt: at,
			path: AT,
		});
		const entries = [
			stampedAt(5, 'edited', 'verified'),
			stampedAt(4, 'edited'),
			stampedAt(3, 'edited, then typed'),
			stampedAt(2, 'another draft'),
			stampedAt(1, 'what was saved', 'saved'),
		];
		for (const entry of entries) await store.put(entry);
		const equivalent = async (a: RecoveryEntry, b: RecoveryEntry): Promise<boolean> => text(a.bytes).replace(/<!-- \d+ -->$/, '') === text(b.bytes).replace(/<!-- \d+ -->$/, '');
		const { keep, drop } = await compactRecovery(await store.list(AT), equivalent);
		// The two exports of one draft are one record, saying the most either said; every other version stays, and
		// what was saved is history, which this leaves alone.
		expect(keep.map((entry) => [entry.id, entry.status])).toEqual([
			['kept-5', 'verified'],
			['kept-3', 'pending'],
			['kept-2', 'pending'],
		]);
		expect(drop.map((entry) => entry.id)).toEqual(['kept-4']);
		// Applied, the file has four records where it had five, and still has what was saved.
		await store.mark('kept-5', 'verified');
		await store.remove('kept-4');
		expect((await store.list(AT)).map((entry) => [entry.id, entry.status])).toEqual([
			['kept-5', 'verified'],
			['kept-3', 'pending'],
			['kept-2', 'pending'],
			['kept-1', 'saved'],
		]);
		// A format that says nothing makes two exports two records, and nothing is let go.
		expect((await compactRecovery(await store.list(AT), async () => false)).drop).toEqual([]);
	});
});
