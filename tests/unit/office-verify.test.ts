import { describe, expect, it } from 'vitest';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { Uint8ArrayReader, Uint8ArrayWriter, ZipReader, ZipWriter } from '@zip.js/zip.js';
import { OfficeHandler } from '../../src/office/legacy-handler';
import type { Snapshot } from '../../src/core/contracts';
import { candidateOf, MemoryRecoveryStore, type RecoveryEntry } from '../../src/core/draft';
import { sha256Hex } from '../../src/core/bytes';
import { MemoryVault } from './memory-vault';
import { createHarness } from './session-harness';

/**
 * Scribe S01: a Word edit reached the verifier with a declaration the verifier did not understand, and a
 * recovery draft reached it with no declaration at all. Both are held here against the real handler and the
 * real save coordinator, with candidates made from the sample the way the engine's are: parts rewritten.
 */

const fixture = (name: string): Uint8Array => new Uint8Array(readFileSync(join(import.meta.dirname, '../fixtures/source', name)));

async function unpack(bytes: Uint8Array): Promise<Map<string, Uint8Array>> {
	const files = new Map<string, Uint8Array>();
	const reader = new ZipReader(new Uint8ArrayReader(bytes), { useWebWorkers: false });
	try {
		for (const entry of await reader.getEntries()) {
			if (entry.directory) continue;
			files.set(entry.filename, new Uint8Array(await entry.getData(new Uint8ArrayWriter())));
		}
	} finally {
		await reader.close();
	}
	return files;
}

async function pack(files: Map<string, Uint8Array>): Promise<Uint8Array> {
	const writer = new ZipWriter(new Uint8ArrayWriter(), { useWebWorkers: false });
	for (const [name, data] of files) await writer.add(name, new Uint8ArrayReader(data), { level: 6 });
	return new Uint8Array(await writer.close());
}

/** The sample with parts rewritten, as an engine rewrites them when it saves. */
async function rewritten(name: string, edits: Record<string, (text: string) => string>): Promise<Uint8Array> {
	const files = await unpack(fixture(name));
	for (const [part, edit] of Object.entries(edits)) {
		const before = files.get(part);
		if (!before) throw new Error(`the sample has no ${part}`);
		files.set(part, new TextEncoder().encode(edit(new TextDecoder().decode(before))));
	}
	return pack(files);
}

const PATH = '资料/项目报告.docx';
const snapshotOf = (bytes: Uint8Array): Snapshot => ({ id: `file:${sha256Hex(bytes).slice(0, 8)}`, path: PATH, format: 'docx', bytes, hash: sha256Hex(bytes) });

/** What the Word editor says of a save: the engine's edit, and the parts the document layer rewrote itself. */
const WORD_DECLARATION = ['document', 'word/document.xml', 'word/_rels/document.xml.rels', '_rels/.rels', 'word/header1.xml', 'word/footer1.xml', 'word/footnotes.xml', 'word/endnotes.xml'];

describe('a Word edit declared and verified (Scribe S01)', () => {
	const handler = new OfficeHandler('docx');
	const base = snapshotOf(fixture('项目.docx'));

	it('S01.1 the title edited, declared as the Word editor declares it, is safe to write over the original', async () => {
		const bytes = await rewritten('项目.docx', { 'word/document.xml': (text) => text.replace('计划甲', '计划乙') });
		expect(sha256Hex(bytes)).not.toBe(base.hash);
		const verdict = await handler.verify(base, { revision: 1, bytes, changedParts: WORD_DECLARATION });
		expect(verdict).toEqual({ kind: 'safe' });
	});

	it('S01.2 a comment reply and an accepted revision, as Word 02 had them, pass the same check', async () => {
		const bytes = await rewritten('项目.docx', {
			'word/comments.xml': (text) => text.replace('</w:comments>', '<w:comment w:id="90" w:author="本地用户" w:date="2026-12-16T00:00:00Z"><w:p><w:r><w:t>方向无误</w:t></w:r></w:p></w:comment></w:comments>'),
			'word/document.xml': (text) => text.replace(/<w:del [^>]*>[\s\S]*?<\/w:del>/g, '').replace(/<w:ins ([^>]*)>/g, '<w:ins $1><w:r><w:t></w:t></w:r>'),
		});
		const verdict = await handler.verify(base, { revision: 2, bytes, changedParts: WORD_DECLARATION });
		expect(verdict).toEqual({ kind: 'safe' });
	});

	it('S01.3 a change the declaration does not explain is refused, and the part is named', async () => {
		const bytes = await rewritten('项目.docx', {
			'word/document.xml': (text) => text.replace('计划甲', '计划乙'),
			'word/header1.xml': (text) => text.replace('内测', '内测二'),
		});
		const verdict = await handler.verify(base, { revision: 1, bytes, changedParts: ['word/header1.xml'] });
		expect(verdict.kind).toBe('invalid');
		expect(verdict.kind === 'invalid' ? verdict.reasons : []).toEqual(['候选改动了未声明的部件：word/document.xml']);
		// A declaration naming parts the package does not have explains nothing either.
		const nowhere = await handler.verify(base, { revision: 1, bytes, changedParts: ['word/header1.xml', 'word/header9.xml'] });
		expect(nowhere.kind === 'invalid' ? nowhere.reasons : []).toEqual(['候选改动了未声明的部件：word/document.xml', '候选声明了包里没有的部件：word/header9.xml']);
	});

	it('S01.4 a draft that says only that it is a draft is refused, as one that says nothing is', async () => {
		const bytes = await rewritten('项目.docx', { 'word/document.xml': (text) => text.replace('计划甲', '计划乙') });
		for (const declared of [['recovery'], []]) {
			const verdict = await handler.verify(base, { revision: 1, bytes, changedParts: declared });
			expect(verdict.kind).toBe('invalid');
			expect(verdict.kind === 'invalid' ? verdict.reasons[0] : '').toContain('候选未声明任何文档修改');
		}
	});

	it('S01.5 an embedded workbook changed stays copy-only, as the chart data edit was', async () => {
		const files = await unpack(fixture('项目.docx'));
		const workbook = files.get('word/embeddings/Microsoft_Excel_Sheet1.xlsx')!;
		// A workbook is a container too: one more byte at its end is a different part.
		const changed = new Uint8Array(workbook.length + 1);
		changed.set(workbook);
		changed[workbook.length] = 0x20;
		files.set('word/embeddings/Microsoft_Excel_Sheet1.xlsx', changed);
		const verdict = await handler.verify(base, { revision: 1, bytes: await pack(files), changedParts: WORD_DECLARATION });
		expect(verdict.kind).toBe('copy-only');
		expect(verdict.kind === 'copy-only' ? verdict.reasons[0] : '').toContain('word/embeddings/Microsoft_Excel_Sheet1.xlsx');
	});

	it('S01.6 a candidate that cannot be opened, or that is encrypted, is still refused', async () => {
		const broken = await handler.verify(base, { revision: 1, bytes: new Uint8Array([1, 2, 3, 4]), changedParts: WORD_DECLARATION });
		expect(broken.kind).toBe('invalid');
		const files = await unpack(fixture('项目.docx'));
		files.set('EncryptionInfo', new TextEncoder().encode('x'));
		const encrypted = await handler.verify(base, { revision: 1, bytes: await pack(files), changedParts: WORD_DECLARATION });
		expect(encrypted.kind).toBe('invalid');
	});

	/** A session whose editor hands back the given candidate, as the Word editor does. */
	async function editing(bytes: Uint8Array, changedParts: readonly string[]) {
		const vault = new MemoryVault({ [PATH]: fixture('项目.docx') });
		const h = createHarness(vault, PATH, { format: 'docx', handler: new OfficeHandler('docx') });
		h.session.setEditor({
			flushInput: async () => undefined,
			serialize: async () => ({ revision: h.session.revision(), bytes, changedParts, writeMode: 'in-place' as const }),
		});
		h.session.markChanged();
		return h;
	}

	it('S01.7 the automatic save writes the edited document, and the session ends saved', async () => {
		const bytes = await rewritten('项目.docx', { 'word/document.xml': (text) => text.replace('计划甲', '计划乙') });
		const h = await editing(bytes, WORD_DECLARATION);
		h.coordinator.changed(h.session);
		await h.coordinator.save(h.session, { immediate: true, waitRevision: 1 });
		expect(sha256Hex(h.vault.files.get(PATH)!)).toBe(sha256Hex(bytes));
		expect(h.session.dirty()).toBe(false);
		expect((await unpack(h.vault.files.get(PATH)!)).get('word/media/image1.png')).toEqual((await unpack(fixture('项目.docx'))).get('word/media/image1.png'));
	});

	it('S01.8 a manual save, and a copy saved as, both carry the edit', async () => {
		const bytes = await rewritten('项目.docx', { 'word/document.xml': (text) => text.replace('计划甲', '计划乙') });
		const h = await editing(bytes, WORD_DECLARATION);
		const copy = await h.coordinator.saveAs(h.session, '资料/项目报告（副本）.docx');
		expect(sha256Hex(copy.bytes)).toBe(sha256Hex(bytes));
		expect(sha256Hex(h.vault.files.get(PATH)!)).toBe(base.hash);
		await h.coordinator.save(h.session, { immediate: true, waitRevision: 1 });
		expect(h.session.dirty()).toBe(false);
	});

	it('S01.9 a recovery draft keeps what its editor said of its changes, and verifies again with it', async () => {
		const bytes = await rewritten('项目.docx', { 'word/document.xml': (text) => text.replace('计划甲', '计划乙') });
		const h = await editing(bytes, WORD_DECLARATION);
		// The original moved under the save: nothing was written, and the draft is what is left.
		h.vault.files.set(PATH, await rewritten('项目.docx', { 'word/header1.xml': (text) => text.replace('内测', '外部的修改') }));
		await h.coordinator.save(h.session, { immediate: true, waitRevision: 1 });
		const entries = await h.recovery.list(h.session.path);
		expect(entries).toHaveLength(1);
		expect(entries[0]?.status).toBe('conflict');
		expect(entries[0]?.declaration?.changedParts).toEqual(WORD_DECLARATION);
		// Saving the draft as a copy verifies it once more, against the base it was made from.
		const verdict = await new OfficeHandler('docx').verify({ ...base, bytes: entries[0]!.baseBytes! }, candidateOf(entries[0]!));
		expect(verdict).toEqual({ kind: 'safe' });
		// A draft from before declarations were kept is held to the document as a whole, not waved through as "a draft".
		const old: RecoveryEntry = { ...entries[0]!, declaration: undefined };
		expect(candidateOf(old).changedParts).toEqual(['document']);
		const csvOld: RecoveryEntry = { ...entries[0]!, format: 'csv', declaration: undefined };
		expect(candidateOf(csvOld).changedParts).toEqual([]);
	});

	it('S01.10 a copy of a recovery draft is created with the draft in it', async () => {
		const bytes = await rewritten('项目.docx', { 'word/document.xml': (text) => text.replace('计划甲', '计划乙') });
		const h = await editing(bytes, WORD_DECLARATION);
		await h.coordinator.save(h.session, { immediate: true, waitRevision: 1 });
		const entries: RecoveryEntry[] = (await h.recovery.list(h.session.path)).map((entry) => ({ ...entry, status: 'pending' as const }));
		const store = new MemoryRecoveryStore();
		for (const entry of entries) await store.put(entry);
		const copy = await h.coordinator.saveAs(
			// The session of the restored tab: its editor is the draft itself, and its base is what the draft was made from.
			(() => {
				const session = h.session;
				session.setEditor({
					flushInput: async () => undefined,
					serialize: async () => candidateOf(entries[0]!),
				});
				return session;
			})(),
			'资料/项目报告（恢复副本）.docx',
		);
		expect(sha256Hex(copy.bytes)).toBe(sha256Hex(bytes));
	});

	it('S01.11 one draft exported twice differs only in the stamp of when it was made, and is one draft; anything else that differs makes two', async () => {
		const stamp = (when: string) => (text: string) =>
			text.replace(/<dcterms:modified\b[^>]*>[^<]*<\/dcterms:modified>/, `<dcterms:modified xsi:type="dcterms:W3CDTF">${when}</dcterms:modified>`);
		const edit = { 'word/document.xml': (text: string) => text.replace('计划甲', '计划乙') };
		// The same edit exported twice by the engine, as the real one did in the vault: the stamps are twelve seconds apart.
		const first = await rewritten('项目.docx', { ...edit, 'docProps/core.xml': stamp('2026-12-16T04:43:12.016Z') });
		const again = await rewritten('项目.docx', { ...edit, 'docProps/core.xml': stamp('2026-12-16T04:43:24.131Z') });
		expect(sha256Hex(first)).not.toBe(sha256Hex(again));
		expect(await handler.sameDraft(first, again)).toBe(true);
		expect(await handler.sameDraft(first, first)).toBe(true);
		// Typed after the first export: another content, another version.
		const typed = await rewritten('项目.docx', { 'word/document.xml': (text) => text.replace('计划甲', '计划丙'), 'docProps/core.xml': stamp('2026-12-16T04:43:24.131Z') });
		expect(await handler.sameDraft(first, typed)).toBe(false);
		// Another part differs: two drafts.
		const commented = await rewritten('项目.docx', {
			...edit,
			'word/comments.xml': (text) => text.replace('</w:comments>', '<w:comment w:id="90" w:author="本地用户"><w:p><w:r><w:t>方向无误</w:t></w:r></w:p></w:comment></w:comments>'),
			'docProps/core.xml': stamp('2026-12-16T04:43:24.131Z'),
		});
		expect(await handler.sameDraft(first, commented)).toBe(false);
		// The stamping part differs in more than its stamp: the author of the last change.
		const renamed = await rewritten('项目.docx', {
			...edit,
			'docProps/core.xml': (text) => stamp('2026-12-16T04:43:24.131Z')(text).replace(/<cp:lastModifiedBy>[^<]*<\/cp:lastModifiedBy>/, '<cp:lastModifiedBy>另一个人</cp:lastModifiedBy>'),
		});
		expect(await handler.sameDraft(first, renamed)).toBe(false);
		// A part only one of them has, and a package that is not one: never one draft.
		const files = await unpack(again);
		files.set('word/extra.xml', new TextEncoder().encode('<x/>'));
		expect(await handler.sameDraft(first, await pack(files))).toBe(false);
		expect(await handler.sameDraft(first, new TextEncoder().encode('not a package'))).toBe(false);
	});
});
