/**
 * A tab with changes that are not on the disk closes, and its last save has ended. That save ends without an error of its own when
 * it could not write and kept a draft, so nothing was said as the tab went: the tab's status line went with it, and what waited for
 * the file was found only when the file was opened again. Said by what is so — the coordinator's own ending, as in the application.
 */
import { describe, expect, it } from 'vitest';
import { closingNotice, recoveryClass, sortRecovery, type RecoveryEntry } from '../../src/core/draft';
import { MemoryVault } from './memory-vault';
import { createHarness } from './session-harness';

const PATH = '资料/关闭提示.txt';
const BASE = 'a'.repeat(64);
const OTHER = 'b'.repeat(64);

/** A record as the store keeps one, of which only its status and hashes matter here. */
const record = (id: string, status: RecoveryEntry['status'], candidateHash = OTHER): RecoveryEntry => ({
	id,
	fileId: PATH,
	path: PATH,
	format: 'text',
	baseHash: BASE,
	candidateHash,
	bytes: new Uint8Array([1]),
	revision: 1,
	engineVersion: 'test',
	createdAt: 0,
	status,
});

/** What waits for the user once the tab has closed: the records of the file that are not history. */
const waiting = async (vault: MemoryVault, recovery: { list(path: string): Promise<RecoveryEntry[]> }): Promise<RecoveryEntry[]> => sortRecovery(await recovery.list(PATH), vault.hash(PATH)).attention;

describe('what is said as a tab with changes not on the disk closes', () => {
	it('R2.1 a save that could not write ends without an error, the changes stay off the disk, and a draft waits for the file', async () => {
		const vault = new MemoryVault({ [PATH]: '原件' });
		const h = createHarness(vault, PATH);
		h.editor.setText('关标签前改的');
		vault.writeFault = 'permission';
		await expect(h.coordinator.save(h.session, { immediate: true, waitRevision: h.session.revision(), reason: 'close' })).resolves.toBeUndefined();
		// The one who closed the tab was told nothing by the save itself.
		expect(vault.text(PATH)).toBe('原件');
		expect(h.session.dirty()).toBe(true);
		const drafts = await waiting(vault, h.recovery);
		expect(drafts).toHaveLength(1);
		expect(recoveryClass(drafts[0]!, vault.hash(PATH))).toBe('unsaved');
		const said = closingNotice(h.session.dirty(), drafts);
		expect(said).toContain('关闭前未能保存');
		expect(said).toContain('1 份恢复稿已保留');
		expect(said).toContain('再次打开这个文件时会提示');
	});

	it('R2.2 when every change was written, nothing is said', async () => {
		const vault = new MemoryVault({ [PATH]: '原件' });
		const h = createHarness(vault, PATH);
		h.editor.setText('关标签前改的');
		await h.coordinator.save(h.session, { immediate: true, waitRevision: h.session.revision(), reason: 'close' });
		expect(vault.text(PATH)).toBe('关标签前改的');
		expect(h.session.dirty()).toBe(false);
		expect(await waiting(vault, h.recovery)).toEqual([]);
		expect(closingNotice(h.session.dirty(), [])).toBeNull();
	});

	it('R2.3 changes off the disk and no draft kept are said to be gone with the tab, not to be waiting', () => {
		const said = closingNotice(true, []) ?? '';
		expect(said).toContain('没有写入文件');
		expect(said).toContain('没有留下恢复稿');
		expect(said).not.toContain('已保留');
	});

	it('R2.4 more drafts than one are counted as they are, a conflicting one among them', () => {
		const said = closingNotice(true, [record('1', 'pending'), record('2', 'verified'), record('3', 'conflict')]) ?? '';
		expect(said).toContain('3 份恢复稿已保留');
		// History is not a draft that waits: what was written is not counted.
		expect(closingNotice(true, sortRecovery([record('4', 'saved'), record('5', 'pending')], BASE).attention)).toContain('1 份恢复稿已保留');
	});
});
