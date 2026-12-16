import { describe, expect, it } from 'vitest';
import { AppError, type Candidate } from '../../src/core/contracts';
import { MemoryRecoveryStore } from '../../src/core/draft';
import { sha256Hex } from '../../src/core/bytes';
import type { DocumentSession } from '../../src/core/session';
import { SaveCoordinator } from '../../src/core/save';
import { recoveryNotice, sortRecovery } from '../../src/core/draft';
import { MemoryVault } from './memory-vault';
import { createHarness, defer, FakeEditor, MockHandler, type Harness } from './session-harness';

const PATH = '资料/保存测试.txt';

describe('save coordinator fault sequences', () => {
		it('S01 keeps revision 4 distinct from revision 5 and never writes in parallel', async () => {
			const vault = new MemoryVault({ [PATH]: 'version 0' });
			const h = createHarness(vault, PATH);
			const gate = defer();
			const writeStarted = defer();
			h.editor.setText('version 4');
			// Version 4 is under way: its write is parked. New input and two save requests arrive.
			vault.writeGate = gate.promise;
			vault.writeStarted = writeStarted.resolve;
			const first = h.coordinator.save(h.session, { immediate: true, waitRevision: 1 });
			await writeStarted.promise;
			h.editor.setText('version 5');
			const second = h.coordinator.save(h.session, { immediate: true, waitRevision: 2 });
			const third = h.coordinator.save(h.session, { immediate: true, waitRevision: 2 });
			const dirtyDuringFirstWrite: boolean[] = [];
			vault.onWrite = () => {
				dirtyDuringFirstWrite.push(h.session.dirty());
			};
			gate.resolve();
			await Promise.all([first, second, third]);
			expect(vault.text(PATH)).toBe('version 5');
			expect(h.session.savedRevision()).toBe(h.session.revision());
			expect(h.session.dirty()).toBe(false);
			expect(vault.maxConcurrentWrites).toBe(1);
			expect(vault.writes).toBe(2);
			expect(dirtyDuringFirstWrite[0]).toBe(true);
		});

		it('S01b a change made while a revision is exported has that export dropped, and only the newest revision is written', async () => {
			const vault = new MemoryVault({ [PATH]: 'version 0' });
			const h = createHarness(vault, PATH);
			const gate = defer();
			const serializeStarted = defer();
			h.editor.serializeGate = gate.promise;
			h.editor.serializeStarted = serializeStarted.resolve;
			h.editor.setText('version 4');
			const saving = h.coordinator.save(h.session, { immediate: true, waitRevision: 1 });
			await serializeStarted.promise;
			h.editor.setText('version 5');
			gate.resolve();
			await saving;
			// The export of version 4 was taken while the document moved on under it: not a word of it reaches the file.
			expect(vault.text(PATH)).toBe('version 5');
			expect(vault.writes).toBe(1);
			expect(h.session.savedRevision()).toBe(h.session.revision());
			expect(h.session.dirty()).toBe(false);
		});

	it('S02 detects an external change with identical size and never overwrites it', async () => {
		const vault = new MemoryVault({ [PATH]: 'ABC' });
		const h = createHarness(vault, PATH);
		h.editor.setText('LOCAL');
		vault.files.set(PATH, new TextEncoder().encode('DEF'));
		await h.coordinator.save(h.session, { immediate: true, waitRevision: 1 });
		expect(vault.text(PATH)).toBe('DEF');
		expect(h.session.dirty()).toBe(true);
		expect(h.events.some((event) => event.kind === 'conflict')).toBe(true);
		const entries = await h.recovery.list(h.session.path);
		expect(entries).toHaveLength(1);
		expect(entries[0]?.status).toBe('conflict');
		expect(entries[0]?.baseBytes && new TextDecoder().decode(entries[0].baseBytes)).toBe('ABC');
	});

	it('S03 stops on write permission, corrupt readback and full recovery storage, and retries', async () => {
		const vault = new MemoryVault({ [PATH]: 'base' });
		const h = createHarness(vault, PATH);
		 h.editor.setText('changed');
		vault.writeFault = 'permission';
		await h.coordinator.save(h.session, { immediate: true, waitRevision: 1 });
		expect(vault.text(PATH)).toBe('base');
		expect(vault.writes).toBe(0);
		expect(
			h.events.some(
				(event) => event.kind === 'error' && (event.error.code === 'write-failed' || event.error.code === 'permission'),
			),
		).toBe(true);
		vault.writeFault = null;
		await h.coordinator.save(h.session, { immediate: true, waitRevision: 1 });
		expect(vault.text(PATH)).toBe('changed');
		expect(h.session.dirty()).toBe(false);

		// Corrupt readback: the saved bytes are corrupted, so the coordinator must
		// report a mismatch and keep the recovery copy.
		h.editor.setText('second');
		vault.writeFault = 'corrupt-readback';
		await h.coordinator.save(h.session, { immediate: true, waitRevision: 2 });
		expect(h.session.dirty()).toBe(true);
		expect(h.events.some((event) => event.kind === 'error' && event.error.code === 'readback-mismatch')).toBe(true);
		expect((await h.recovery.list(h.session.path)).length).toBeGreaterThan(0);
		vault.writeFault = null;
		vault.files.set(PATH, new TextEncoder().encode('changed'));
		await h.coordinator.save(h.session, { immediate: true, waitRevision: 2 });
		expect(vault.text(PATH)).toBe('second');
	});

	it('S03c refuses to write when recovery storage is full', async () => {
		const vault = new MemoryVault({ [PATH]: 'base' });
		const recovery = new MemoryRecoveryStore({ failOnPut: true });
		const h = createHarness(vault, PATH, { recovery });
		h.editor.setText('new');
		await h.coordinator.save(h.session, { immediate: true, waitRevision: 1 });
		expect(vault.text(PATH)).toBe('base');
		expect(vault.writes).toBe(0);
		expect(h.events.some((event) => event.kind === 'error' && event.error.code === 'resource-limit')).toBe(true);
	});

	it('S04 follows renames, refuses deleted identities, and allows only one writable tab', async () => {
		const vault = new MemoryVault({ [PATH]: 'base' });
		const h = createHarness(vault, PATH);
		h.session.rename('资料/改名后.txt');
		vault.files.set('资料/改名后.txt', vault.files.get(PATH)!);
		h.editor.setText('renamed content');
		await h.coordinator.save(h.session, { immediate: true, waitRevision: 1 });
		expect(vault.text('资料/改名后.txt')).toBe('renamed content');

		expect(h.registry.acquire(h.session.fileId, h.session.path)).toBeNull();
		h.session.invalidate();
		await h.coordinator.save(h.session, { immediate: true, waitRevision: 2 });
		expect(vault.writes).toBe(1);
		expect(h.registry.acquire(h.session.fileId, h.session.path)).toBeNull();
	});

	for (const stage of ['before-write', 'after-write-before-readback'] as const) {
		it(`S05 ${stage}: a restart can distinguish a pending recovery from a saved file`, async () => {
			const vault = new MemoryVault({ [PATH]: 'base' });
			const recovery = new MemoryRecoveryStore();
			const h = createHarness(vault, PATH, { recovery });
			h.editor.setText(`draft ${stage}`);
			if (stage === 'before-write') {
				await h.coordinator.checkpoint(h.session);
				expect(vault.writes).toBe(0);
			} else {
				await h.coordinator.save(h.session, { immediate: true, waitRevision: 1 });
			}
			const entries = await recovery.list(h.session.path);
			expect(entries.length).toBeGreaterThan(0);
			const candidate = new TextDecoder().decode(entries[0]!.bytes);
			const disk = vault.text(PATH);
			if (stage === 'after-write-before-readback') {
				expect(disk).toBe(candidate);
				expect(entries[0]!.candidateHash).toBe(sha256Hex(new TextEncoder().encode(candidate)));
			} else {
				expect(disk).toBe('base');
				expect(candidate).toBe(`draft ${stage}`);
			}
		});
	}

	it('S06 waits for the final IME selection before exporting', async () => {
		const vault = new MemoryVault({ [PATH]: '起点' });
		const h = createHarness(vault, PATH);
		const composition = defer();
		const started = defer();
		h.editor.compositionGate = composition.promise;
		h.editor.compositionStarted = started.resolve;
		h.editor.setText('中');
		const saving = h.coordinator.save(h.session, { immediate: true, waitRevision: 1 });
		await started.promise;
		// The final Chinese word arrives after the save request.
		h.editor.setText('中文');
		composition.resolve();
		await saving;
		expect(vault.text(PATH)).toBe('中文');
	});

	it('S07 only writes after semantic changes', async () => {
		const vault = new MemoryVault({ [PATH]: 'base' });
		const h = createHarness(vault, PATH);
		await h.coordinator.save(h.session, { immediate: true, waitRevision: 0 });
		expect(vault.writes).toBe(0);
		await h.coordinator.checkpoint(h.session);
		expect(vault.writes).toBe(0);
	});

	it('S08 save-as refuses existing names and still allows undo afterwards', async () => {
		const vault = new MemoryVault({ [PATH]: 'base', '资料/已存在.txt': 'x' });
		const h = createHarness(vault, PATH);
		await expect(h.coordinator.saveAs(h.session, '资料/已存在.txt')).rejects.toMatchObject({ code: 'conflict' });
		expect(vault.text('资料/已存在.txt')).toBe('x');
		h.editor.setText('copy content');
		const result = await h.coordinator.saveAs(h.session, '资料/副本.txt');
		expect(vault.text(result.path)).toBe('copy content');
		expect(h.session.dirty()).toBe(true);
		await h.editor.undo();
		expect(h.editor.undoCount).toBe(1);
	});

	it('S08b accepts an empty TXT but rejects an empty DOCX', async () => {
		const vault = new MemoryVault({ [PATH]: 'base' });
		const h = createHarness(vault, PATH);
		h.editor.setText('');
		await h.coordinator.save(h.session, { immediate: true, waitRevision: 1 });
		expect(vault.text(PATH)).toBe('');
		expect(vault.files.get(PATH)?.length).toBe(0);

		const office = new MemoryVault({ '资料/空.docx': 'PK' });
		const invalid = createHarness(office, '资料/空.docx', {
			format: 'docx',
			handler: new MockHandler({ kind: 'invalid', reasons: ['empty office document'] }),
		});
		invalid.editor.setText('');
		await invalid.coordinator.save(invalid.session, { immediate: true, waitRevision: 1 });
		expect(new TextDecoder().decode(office.files.get('资料/空.docx'))).toBe('PK');
		expect(invalid.events.some((event) => event.kind === 'error' && event.error instanceof AppError)).toBe(true);
	});

	it('S08c a copy-only verdict never overwrites, and save-as writes the edited bytes', async () => {
		const vault = new MemoryVault({ [PATH]: 'base' });
		const h = createHarness(vault, PATH, {
			handler: new MockHandler({ kind: 'copy-only', reasons: ['原件含签名'] }),
		});
		h.editor.setText('edited');
		await h.coordinator.save(h.session, { immediate: true, waitRevision: 1 });
		expect(vault.text(PATH)).toBe('base');
		expect(h.session.dirty()).toBe(true);
		expect(h.events.some((event) => event.kind === 'copy-only' && event.reasons[0] === '原件含签名')).toBe(true);

		const result = await h.coordinator.saveAs(h.session, '资料/签名副本.txt');
		expect(vault.text(result.path)).toBe('edited');
		expect(vault.text(PATH)).toBe('base');
		expect(h.session.dirty()).toBe(true);
	});

	it('S08d a copy-only candidate is reported without touching the original', async () => {
		const vault = new MemoryVault({ [PATH]: 'base' });
		const h = createHarness(vault, PATH);
		h.editor.setText('exported copy');
		h.editor.writeMode = 'copy-only';
		h.editor.intent = ['保真存疑'];
		await h.coordinator.save(h.session, { immediate: true, waitRevision: 1 });
		expect(vault.text(PATH)).toBe('base');
		expect(vault.writes).toBe(0);
		expect(h.events.some((event) => event.kind === 'copy-only' && event.reasons[0] === '保真存疑')).toBe(true);
		expect(vault.text((await h.coordinator.saveAs(h.session, '资料/副本.txt')).path)).toBe('exported copy');
	});
});

/**
 * An editor that counts its own changes from the point where it starts, as every engine editor does. What it counts
 * and what the session counts are two numbers: a draft restored into a new editor has the session at 1 and the editor
 * at 0, and they stay that far apart for good.
 */
class OwnCountEditor extends FakeEditor {
	ownRevision = 0;
	exports = 0;
	/** Reports a change while exporting, every time, as an engine that rewrites something on each save would. */
	changeOnExport = false;
	private readonly touch: () => void;

	constructor(text: string, sessionRef: () => DocumentSession, onChange: () => void) {
		super(text, sessionRef, onChange);
		this.touch = onChange;
	}

	override async serialize(): Promise<Candidate> {
		this.exports++;
		// A real export takes a turn of the event loop; without one, a save that never ends starves the timers that would say so.
		await new Promise<void>((done) => setTimeout(done, 0));
		const candidate = await super.serialize();
		if (this.changeOnExport) {
			this.ownRevision++;
			this.touch();
		}
		return { ...candidate, revision: this.ownRevision };
	}

	edit(text: string): void {
		this.ownRevision++;
		this.setText(text);
	}
}

describe('a draft restored into a new editor (Scribe S02)', () => {
	/** The host's own doing: a fresh editor is given the draft and the session is marked changed once for it. */
	function restored(text: string): Harness & { editor: OwnCountEditor } {
		const vault = new MemoryVault({ [PATH]: 'base' });
		const h = createHarness(vault, PATH);
		const editor = new OwnCountEditor(text, () => h.session, () => h.session.markChanged());
		h.session.setEditor(editor);
		h.session.markChanged();
		return { ...h, editor };
	}

	/** What a closing tab or a switch to another file waits for: the save ends, or this says it did not. */
	async function settledWithin(saving: Promise<void>, ms = 1000): Promise<boolean> {
		return Promise.race([saving.then(() => true, () => true), new Promise<boolean>((done) => setTimeout(() => done(false), ms))]);
	}

	it('S02.1 saving right after the restore writes the restored draft once, and the save ends', async () => {
		const h = restored('restored');
		try {
			expect(h.session.revision()).toBe(1);
			expect(await settledWithin(h.coordinator.save(h.session, { immediate: true, waitRevision: h.session.revision() }))).toBe(true);
		} finally {
			h.coordinator.dispose();
		}
		expect(h.vault.text(PATH)).toBe('restored');
		expect(h.session.dirty()).toBe(false);
		expect(h.session.savedRevision()).toBe(1);
		expect(h.editor.exports).toBe(1);
		expect(h.coordinator.isSaving(h.session)).toBe(false);
	});

	it('S02.2 typing after the restore, then saving, writes what was typed last', async () => {
		const h = restored('restored');
		try {
			h.editor.edit('restored, then typed');
			expect(await settledWithin(h.coordinator.save(h.session, { immediate: true, waitRevision: h.session.revision() }))).toBe(true);
		} finally {
			h.coordinator.dispose();
		}
		expect(h.vault.text(PATH)).toBe('restored, then typed');
		expect(h.session.savedRevision()).toBe(h.session.revision());
		expect(h.editor.exports).toBe(1);
	});

	it('S02.3 a change made while the restored draft is exported is saved as the newer revision', async () => {
		const h = restored('restored');
		const gate = defer();
		const started = defer();
		try {
			h.editor.serializeGate = gate.promise;
			h.editor.serializeStarted = started.resolve;
			const saving = h.coordinator.save(h.session, { immediate: true, waitRevision: 1 });
			await started.promise;
			h.editor.edit('typed during the export');
			gate.resolve();
			expect(await settledWithin(saving)).toBe(true);
		} finally {
			h.coordinator.dispose();
		}
		expect(h.vault.text(PATH)).toBe('typed during the export');
		expect(h.session.savedRevision()).toBe(h.session.revision());
		expect(h.session.dirty()).toBe(false);
		expect(h.editor.exports).toBe(2);
	});

	it('S02.4 an export that reports a change every time, with nothing typed, ends the save, says so and keeps a draft', async () => {
		const h = restored('restored');
		try {
			h.editor.changeOnExport = true;
			expect(await settledWithin(h.coordinator.save(h.session, { immediate: true, waitRevision: 1 }))).toBe(true);
		} finally {
			h.coordinator.dispose();
		}
		expect(h.vault.text(PATH)).toBe('base');
		expect(h.vault.writes).toBe(0);
		expect(h.coordinator.isSaving(h.session)).toBe(false);
		expect(h.session.dirty()).toBe(true);
		// It does not go on for ever, and it does not go on quietly.
		expect(h.editor.exports).toBeLessThanOrEqual(8);
		const said = h.events.find((event) => event.kind === 'error');
		expect(said?.kind === 'error' ? said.error.message : '').toContain('导出期间');
		const entries = await h.recovery.list(h.session.path);
		expect(entries.some((entry) => entry.status === 'pending' && new TextDecoder().decode(entry.bytes) === 'restored')).toBe(true);
	});

	it('S02.5 a checkpoint of the restored draft keeps it, instead of taking the editor for having moved on', async () => {
		const h = restored('restored');
		await h.coordinator.checkpoint(h.session);
		const entries = await h.recovery.list(h.session.path);
		expect(entries).toHaveLength(1);
		expect(entries[0]?.status).toBe('pending');
		expect(new TextDecoder().decode(entries[0]!.bytes)).toBe('restored');
		expect(entries[0]!.revision).toBe(1);
	});

	it('S02.6 a checkpoint whose export cannot be made ends with an error said, not a rejection left to no one', async () => {
		const vault = new MemoryVault({ [PATH]: 'base' });
		const h = createHarness(vault, PATH);
		h.editor.setText('draft');
		h.session.setEditor({
			flushInput: async () => undefined,
			serialize: () => Promise.reject(new AppError('engine-unavailable', '文档引擎尚未就绪')),
		});
		await expect(h.coordinator.checkpoint(h.session)).resolves.toBeUndefined();
		// The editor's own reason is passed on as it was.
		const said = h.events.find((event) => event.kind === 'error');
		expect(said?.kind === 'error' ? `${said.error.code}: ${said.error.message}` : '').toBe('engine-unavailable: 文档引擎尚未就绪');
	});

	it('S02.8 the record a draft was restored from is history once anything is saved of the session, typed after or not', async () => {
		for (const typedAfter of [false, true]) {
			const vault = new MemoryVault({ [PATH]: 'base' });
			const h = createHarness(vault, PATH);
			// The draft of the failed save, as the tab finds and restores it.
			h.editor.setText('restored');
			await h.coordinator.checkpoint(h.session);
			const [draft] = await h.recovery.list(PATH);
			const restored = new OwnCountEditor('restored', () => h.session, () => h.session.markChanged());
			h.session.setEditor(restored);
			h.session.markChanged();
			h.coordinator.restoredFrom(h.session, draft!.id);
			if (typedAfter) restored.edit('restored, then typed');
			try {
				expect(await settledWithin(h.coordinator.save(h.session, { immediate: true, waitRevision: h.session.revision() }))).toBe(true);
			} finally {
				h.coordinator.dispose();
			}
			expect(vault.text(PATH)).toBe(typedAfter ? 'restored, then typed' : 'restored');
			// The draft is not left to say the file has moved on from it; nothing waits for the user.
			const kept = await h.recovery.list(PATH);
			expect(kept.filter((entry) => entry.status !== 'saved')).toEqual([]);
			expect(kept.map((entry) => entry.id)).toContain(draft!.id);
			expect(recoveryNotice(sortRecovery(kept, sha256Hex(new TextEncoder().encode(vault.text(PATH)))).attention, '')).toBeNull();
		}
	});

	it('S02.9 the record a draft was restored from is kept when the save ends without writing', async () => {
		const vault = new MemoryVault({ [PATH]: 'base' });
		const h = createHarness(vault, PATH);
		h.editor.setText('restored');
		await h.coordinator.checkpoint(h.session);
		const [draft] = await h.recovery.list(PATH);
		h.session.markChanged();
		h.coordinator.restoredFrom(h.session, draft!.id);
		// The original moved on under the draft: nothing is written, and the record still says what it did.
		vault.files.set(PATH, new TextEncoder().encode('someone else'));
		try {
			await h.coordinator.save(h.session, { immediate: true, waitRevision: h.session.revision() });
		} finally {
			h.coordinator.dispose();
		}
		expect(vault.text(PATH)).toBe('someone else');
		const kept = await h.recovery.list(PATH);
		expect(kept.map((entry) => [entry.id, entry.status])).toEqual([[draft!.id, 'conflict']]);
	});

	it('S02.7 after the save stopped, the next change saves as usual', async () => {
		const h = restored('restored');
		try {
			h.editor.changeOnExport = true;
			await h.coordinator.save(h.session, { immediate: true, waitRevision: 1 });
		} finally {
			h.coordinator.dispose();
		}
		h.coordinator = new SaveCoordinator({ recovery: h.recovery, debounceMs: 5, checkpointMs: 20 });
		h.editor.changeOnExport = false;
		h.editor.edit('typed after');
		try {
			expect(await settledWithin(h.coordinator.save(h.session, { immediate: true, waitRevision: h.session.revision() }))).toBe(true);
		} finally {
			h.coordinator.dispose();
		}
		expect(h.vault.text(PATH)).toBe('typed after');
		expect(h.session.dirty()).toBe(false);
	});
});

describe('a save made while the user is typing', () => {
	const settle = (ms: number): Promise<void> => new Promise((resolve) => setTimeout(resolve, ms));

	it('S09 a save made on its own waits for the typing and says nothing; one asked for settles what was typed into the file', async () => {
		const vault = new MemoryVault({ [PATH]: 'base' });
		const h = createHarness(vault, PATH);
		h.editor.typing = true;
		h.editor.setText('半');
		h.coordinator.changed(h.session);
		await settle(45);
		// Nothing was written, nothing was said of saving or failing, and the editor was not asked to settle anything.
		expect(vault.writes).toBe(0);
		expect(h.events.filter((event) => event.kind !== 'changed')).toEqual([]);
		expect(h.editor.settled).toEqual([]);
		expect(h.session.dirty()).toBe(true);
		// The typing ends with a change, as committing a cell does: the save is made then, on its own, asked to settle nothing.
		h.editor.typing = false;
		h.editor.setText('中文');
		h.coordinator.changed(h.session);
		await settle(45);
		expect(vault.text(PATH)).toBe('中文');
		expect(h.editor.settled).toEqual([false]);
		// Typing again, a save asked for takes what was typed, as a spreadsheet's own save does, and writes it.
		h.editor.typing = true;
		h.editor.setText('中文再');
		await h.coordinator.save(h.session, { immediate: true, waitRevision: 3 });
		expect(h.editor.settled).toEqual([false, true]);
		expect(vault.text(PATH)).toBe('中文再');
		expect(h.session.dirty()).toBe(false);
	});

	it('S09b typing an editor cannot say of before the export is waited for the same way, and the status is put back', async () => {
		const vault = new MemoryVault({ [PATH]: 'base' });
		const h = createHarness(vault, PATH);
		// An editor without the saying: the typing is found only when the export is refused.
		h.session.setEditor({ flushInput: (asked?: boolean) => h.editor.flushInput(asked), serialize: () => h.editor.serialize() });
		h.editor.refusesWhileTyping = true;
		h.editor.typing = true;
		h.editor.setText('半');
		h.coordinator.changed(h.session);
		await settle(45);
		expect(vault.writes).toBe(0);
		expect(h.events.some((event) => event.kind === 'error')).toBe(false);
		// Saving was said to be under way; that is taken back by what says there are changes not saved.
		expect(h.events.at(-1)?.kind).toBe('changed');
		expect(h.session.dirty()).toBe(true);
		await h.coordinator.save(h.session, { immediate: true, waitRevision: 1 });
		expect(vault.text(PATH)).toBe('半');
	});

	it('S09c a recovery draft and a copy made while the user is typing have what was typed', async () => {
		const vault = new MemoryVault({ [PATH]: 'base' });
		const h = createHarness(vault, PATH);
		h.editor.typing = true;
		h.editor.setText('草稿');
		await h.coordinator.checkpoint(h.session);
		expect(h.editor.settled).toEqual([true]);
		const entries = await h.recovery.list(h.session.path);
		expect(new TextDecoder().decode(entries[0]?.bytes)).toBe('草稿');
		h.editor.typing = true;
		h.editor.setText('副本');
		await h.coordinator.saveAs(h.session, '资料/输入中的副本.txt');
		expect(h.editor.settled).toEqual([true, true]);
		expect(vault.text('资料/输入中的副本.txt')).toBe('副本');
	});
});
