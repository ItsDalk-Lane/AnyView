/**
 * Scribe S01 and S02, at the boundary the report was made at: what the real Word engine exports, handed to
 * the save coordinator through the real Office handler, written, opened again, and restored from a recovery
 * draft. Nothing here stands in for the engine or for the verifier.
 */
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { expect, test as base, type Page } from '@playwright/test';
import { ZipReader, Uint8ArrayReader, Uint8ArrayWriter, ZipWriter } from '@zip.js/zip.js';
import { expectClean, watch, type Watch } from './watch';

/** Every test is recorded from before its first navigation and must end without a failed request or error. */
const test = base.extend<{ watch: Watch }>({
	watch: [async ({ page }, use) => {
		const record = watch(page);
		await use(record);
		expectClean(record);
	}, { auto: true }],
});

const fixtureBytes = (name: string): Buffer => readFileSync(join(import.meta.dirname, '../fixtures/source', name));
const fixture = (name: string): string => fixtureBytes(name).toString('base64');
const sha256 = (bytes: Uint8Array): string => createHash('sha256').update(bytes).digest('hex');

test.use({ viewport: { width: 1400, height: 1000 } });

/** Every part of a container, by name. */
async function partsOf(bytes: Uint8Array): Promise<Map<string, Uint8Array>> {
	const out = new Map<string, Uint8Array>();
	const reader = new ZipReader(new Uint8ArrayReader(bytes), { useWebWorkers: false });
	try {
		for (const entry of await reader.getEntries()) {
			if (entry.directory) continue;
			out.set(entry.filename, new Uint8Array(await entry.getData(new Uint8ArrayWriter())));
		}
	} finally {
		await reader.close();
	}
	return out;
}

/** The container again, with one of its parts replaced. */
async function withPart(bytes: Uint8Array, name: string, part: Uint8Array): Promise<Uint8Array> {
	const writer = new ZipWriter(new Uint8ArrayWriter(), { useWebWorkers: false });
	const reader = new ZipReader(new Uint8ArrayReader(bytes), { useWebWorkers: false });
	try {
		for (const entry of await reader.getEntries()) {
			if (entry.directory) continue;
			const data = entry.filename === name ? part : new Uint8Array(await entry.getData(new Uint8ArrayWriter()));
			await writer.add(entry.filename, new Uint8ArrayReader(data));
		}
	} finally {
		await reader.close();
	}
	return new Uint8Array(await writer.close());
}

const text = (parts: Map<string, Uint8Array>, name: string): string => new TextDecoder().decode(parts.get(name) ?? new Uint8Array());
const count = (source: string, pattern: RegExp): number => (source.match(pattern) ?? []).length;

const engine = (page: Page, method: string, args: unknown[] = []): Promise<unknown> =>
	page.evaluate(([name, rest]) => window.__anyviewHarness.officeCall(name, rest), [method, args] as const);
const word = (page: Page, method: string, args: unknown[] = []): Promise<unknown> =>
	page.evaluate(([name, rest]) => window.__anyviewHarness.officeWord(name, rest), [method, args] as const);
type Listed = { paraId: string; text: string };
const paragraphs = async (page: Page): Promise<Listed[]> =>
	((await engine(page, 'readParagraphs', [{ view: 'accepted' }])) as { paragraphs: Listed[] }).paragraphs;
const state = (page: Page) => page.evaluate(() => window.__anyviewHarness.officeFlowState());

/** Brings a paragraph into what the editor shows. */
async function reveal(page: Page, blockId: string): Promise<void> {
	await page.evaluate((id) => {
		const shadow = document.querySelector('#office-host .anyview-office-shadow-host')?.shadowRoot;
		const scroller = shadow?.querySelector<HTMLElement>('.docx-editor__scroll-container');
		const paragraph = Array.from(shadow?.querySelectorAll<HTMLElement>('.layout-paragraph') ?? []).find((one) => one.getAttribute('data-block-id') === id);
		const line = paragraph?.querySelector<HTMLElement>('.layout-run, .layout-mirror-structural-anchor');
		if (!scroller || !line) return;
		const rect = line.getBoundingClientRect();
		const room = scroller.getBoundingClientRect();
		scroller.scrollTop += rect.top + rect.height / 2 - (room.top + room.height / 2);
	}, blockId);
	await page.waitForTimeout(300);
}

/** Puts the caret at an offset of a paragraph, as a tap would; the arrow keys make the offset exact. */
async function clickIn(page: Page, paraId: string, offset: number): Promise<void> {
	let landed = false;
	for (let attempt = 0; attempt < 6 && !landed; attempt++) {
		const point = await page.evaluate(([id, at]) => {
			const shadow = document.querySelector('#office-host .anyview-office-shadow-host')?.shadowRoot;
			const paragraph = Array.from(shadow?.querySelectorAll('.layout-paragraph') ?? []).find((one) => one.getAttribute('data-block-id') === id);
			if (!paragraph) return null;
			const walker = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT);
			let node = walker.nextNode();
			while (node && node.parentElement?.closest('.layout-list-marker')) node = walker.nextNode();
			let remaining = at;
			while (node && remaining > (node.textContent?.length ?? 0)) {
				remaining -= node.textContent?.length ?? 0;
				node = walker.nextNode();
				while (node && node.parentElement?.closest('.layout-list-marker')) node = walker.nextNode();
			}
			const rect = node ? (() => {
				const range = document.createRange();
				range.setStart(node, remaining);
				range.setEnd(node, remaining);
				return range.getBoundingClientRect();
			})() : paragraph.querySelector<HTMLElement>('.layout-run')?.getBoundingClientRect();
			if (!rect || (rect.width === 0 && rect.height === 0)) return null;
			const room = shadow?.querySelector('.docx-editor__scroll-container')?.getBoundingClientRect();
			if (rect.top < (room?.top ?? 0) || rect.bottom > (room?.bottom ?? window.innerHeight)) return null;
			return { x: rect.x + 0.5, y: rect.y + rect.height / 2 };
		}, [paraId, offset] as const);
		if (!point) {
			await engine(page, 'scrollToParagraph', [paraId]).catch(() => undefined);
			await reveal(page, paraId);
			continue;
		}
		await page.mouse.click(point.x, point.y);
		landed = await expect
			.poll(async () => ((await engine(page, 'readSelectionInfo')) as { paraId?: string } | null)?.paraId, { timeout: 1500 })
			.toBe(paraId)
			.then(
				() => true,
				() => false,
			);
	}
	if (!landed) throw new Error('the tap did not reach the paragraph');
	for (let step = 0; step < 100; step++) {
		const info = (await engine(page, 'readSelectionInfo')) as { before?: string } | null;
		const at = info?.before?.length ?? -1;
		if (at === offset) return;
		await page.keyboard.press(at < offset ? 'ArrowRight' : 'ArrowLeft');
	}
	throw new Error('the caret could not be moved to the offset');
}

/**
 * Opens the sample in a tab's editor, wired to the save coordinator; the file on the "disk" is the sample.
 * The application is started afresh only when asked: a file closed and opened again keeps its recovery records.
 */
async function start(
	page: Page,
	bytes = fixture('项目.docx'),
	options: { fresh?: boolean; autoSave?: boolean } = {},
): Promise<void> {
	if (options.fresh) await page.goto('/');
	const opened = await page.evaluate(
		([data, autoSave]) => window.__anyviewHarness.officeFlowStart(data, { autoSave }),
		[bytes, options.autoSave ?? true] as const,
	);
	expect(opened.ready, opened.error).toBe(true);
	await expect.poll(async () => (await engine(page, 'getTotalPages')) as number).toBeGreaterThan(0);
}

/** Replaces the title of the document, as the report's reproduction does: the title selected, other text typed. */
async function retitle(page: Page, to: string): Promise<void> {
	const title = (await paragraphs(page))[0]!;
	await clickIn(page, title.paraId, 3);
	await page.keyboard.press('End');
	await page.keyboard.press('Shift+Home');
	await page.keyboard.insertText(to);
	await expect.poll(async () => (await paragraphs(page))[0]?.text).toBe(to);
}

/** Waits until the automatic save has written something other than what is given. */
async function autosaved(page: Page, notThis: string): Promise<Map<string, Uint8Array>> {
	await expect.poll(async () => sha256(new Uint8Array((await state(page)).disk)), { timeout: 20_000 }).not.toBe(notThis);
	await expect.poll(async () => (await state(page)).dirty, { timeout: 20_000 }).toBe(false);
	return partsOf(new Uint8Array((await state(page)).disk));
}

test.describe('Scribe S01: a Word edit from the engine, verified, written and opened again', () => {
	test('the title edited in the engine verifies against the original and is written by the automatic save; opened again it is the edited document', async ({ page }) => {
		await start(page, fixture('项目.docx'), { fresh: true });
		const original = new Uint8Array(fixtureBytes('项目.docx'));
		const before = await paragraphs(page);
		expect(before[0]?.text).toBe('计划甲');
		await retitle(page, '计划乙');
		// What the editor hands the coordinator, and what the handler makes of it.
		const verdict = await page.evaluate(() => window.__anyviewHarness.officeVerify());
		expect(verdict, verdict.reasons.join('；')).toEqual({ kind: 'safe', reasons: [] });
		// The declaration says the engine edited the document, and keeps the parts the document layer rewrote itself.
		const candidate = await page.evaluate(() => window.__anyviewHarness.officeCandidate());
		expect(candidate.changedParts[0]).toBe('document');
		expect(candidate.changedParts.length).toBeGreaterThan(1);
		expect(candidate.writeMode).toBe('in-place');
		const saved = await autosaved(page, sha256(original));
		const document = text(saved, 'word/document.xml');
		expect(document).toContain('计划乙');
		expect(document).not.toContain('计划甲');
		// What was not edited is as it was: the picture, the header, the landscape section, the comment and the revisions.
		expect(saved.get('word/media/image1.png')).toEqual((await partsOf(original)).get('word/media/image1.png'));
		expect(text(saved, 'word/header1.xml')).toContain('内测');
		expect(count(document, /w:orient="landscape"/g)).toBe(1);
		const opened = await partsOf(original);
		expect(count(text(saved, 'word/comments.xml'), /<w:comment /g)).toBe(count(text(opened, 'word/comments.xml'), /<w:comment /g));
		expect(count(document, /<w:ins /g)).toBe(count(text(opened, 'word/document.xml'), /<w:ins /g));
		const events = (await state(page)).events;
		expect(events).toContain('saved');
		expect(events.filter((one) => one.startsWith('error') || one.startsWith('copy-only'))).toEqual([]);
		// Opened from the disk as a tab opens any file, it is the edited document, saved and not dirty.
		await start(page, Buffer.from((await state(page)).disk).toString('base64'));
		await expect.poll(async () => (await paragraphs(page))[0]?.text).toBe('计划乙');
		expect((await state(page)).dirty).toBe(false);
		await page.evaluate(() => window.__anyviewHarness.officeDispose());
	});

	test('a comment answered and resolved, and the revisions accepted, go through the same chain', async ({ page }) => {
		await start(page, fixture('项目.docx'), { fresh: true });
		const original = new Uint8Array(fixtureBytes('项目.docx'));
		const comments = (await word(page, 'comments')) as Array<{ id: number; done: boolean }>;
		expect(comments.length).toBeGreaterThan(0);
		const first = comments[0]!;
		expect(first.done).toBe(false);
		await word(page, 'replyComment', [first.id, '方向无误']);
		await word(page, 'resolveComment', [first.id]);
		await word(page, 'resolveAllRevisions', [true]);
		expect(((await word(page, 'comments')) as Array<{ id: number; done: boolean }>).find((one) => one.id === first.id)?.done).toBe(true);
		const verdict = await page.evaluate(() => window.__anyviewHarness.officeVerify());
		expect(verdict, verdict.reasons.join('；')).toEqual({ kind: 'safe', reasons: [] });
		const saved = await autosaved(page, sha256(original));
		const document = text(saved, 'word/document.xml');
		const before = text(await partsOf(original), 'word/document.xml');
		expect(count(document, /<w:ins /g)).toBe(0);
		expect(count(document, /<w:del /g)).toBe(0);
		expect(document).toContain('（新增）');
		expect(document).not.toContain('（旧文字）');
		expect(count(document, /w:orient="landscape"/g)).toBe(count(before, /w:orient="landscape"/g));
		expect(saved.get('word/media/image1.png')).toEqual((await partsOf(original)).get('word/media/image1.png'));
		expect(text(saved, 'word/comments.xml')).toContain('方向无误');
		// The reply, and the thread marked resolved, are in the package as Word keeps them.
		expect([...saved.keys()].filter((name) => /comments/i.test(name)).map((name) => text(saved, name)).join('\n')).toMatch(/w15:done="1"/);
		await page.evaluate(() => window.__anyviewHarness.officeDispose());
	});

	test('a copy saved as holds the edit and leaves the original as it was; a recovery draft saved as a copy verifies with the declaration it kept', async ({ page }) => {
		await start(page, fixture('项目.docx'), { fresh: true });
		const original = new Uint8Array(fixtureBytes('项目.docx'));
		await retitle(page, '计划乙');
		const copy = await page.evaluate(() => window.__anyviewHarness.officeFlowSaveAs('资料/报告（副本）.docx'));
		expect(copy.ok, copy.error).toBe(true);
		expect(text(await partsOf(new Uint8Array(copy.bytes)), 'word/document.xml')).toContain('计划乙');
		expect(sha256(new Uint8Array((await state(page)).disk))).toBe(sha256(original));
		// The original is changed by another program under the edit: the save ends in a conflict and keeps the draft.
		const header = text(await partsOf(original), 'word/header1.xml').replace('内测', '外部修改');
		const movedBytes = await withPart(original, 'word/header1.xml', new TextEncoder().encode(header));
		await page.evaluate((bytes) => window.__anyviewHarness.officeFlowMoveDisk(bytes), Array.from(movedBytes));
		const saved = await page.evaluate(() => window.__anyviewHarness.officeFlowSave());
		expect(saved.ended).toBe(true);
		expect(saved.events.some((one) => one.startsWith('conflict'))).toBe(true);
		expect(saved.disk).toEqual(Array.from(movedBytes));
		const kept = await state(page);
		expect(kept.entries).toHaveLength(1);
		expect(kept.entries[0]?.status).toBe('conflict');
		expect(kept.entries[0]?.declared?.[0]).toBe('document');
		// The draft as a copy: verified once more with what its editor had said, and created beside the file.
		const recovered = await page.evaluate(() => window.__anyviewHarness.officeFlowEntrySaveAs(0, '资料/报告（恢复副本）.docx'));
		expect(recovered.ok, recovered.error).toBe(true);
		expect(text(await partsOf(new Uint8Array(recovered.bytes)), 'word/document.xml')).toContain('计划乙');
		await page.evaluate(() => window.__anyviewHarness.officeDispose());
	});
});

test.describe('Scribe S02: a draft restored into a new editor', () => {
	/** A draft of the retitled document, as a failed save leaves one: made from an edit, kept without a write. */
	async function draftOf(page: Page, title: string): Promise<void> {
		await start(page, fixture('项目.docx'), { fresh: true });
		await retitle(page, title);
		// What a tab does when its page goes: the draft is kept, the file is not written.
		await page.evaluate(() => window.__anyviewHarness.officeFlowCheckpoint());
		const kept = await state(page);
		expect(kept.entries.some((one) => one.status === 'pending')).toBe(true);
	}

	test('saving right after the restore writes the draft once, and the save ends', async ({ page }) => {
		const original = new Uint8Array(fixtureBytes('项目.docx'));
		await draftOf(page, '计划乙');
		// Closed and opened again: the file is still the original, the draft is offered.
		await start(page);
		const restored = await page.evaluate(() => window.__anyviewHarness.officeFlowRestore(0));
		expect(restored.ready, restored.error).toBe(true);
		await expect.poll(async () => (await paragraphs(page))[0]?.text).toBe('计划乙');
		const after = await state(page);
		expect(after.revision).toBe(1);
		expect(after.dirty).toBe(true);
		const saved = await page.evaluate(() => window.__anyviewHarness.officeFlowSave());
		expect(saved.ended).toBe(true);
		expect(saved.saving).toBe(false);
		expect(saved.dirty).toBe(false);
		expect(saved.savedRevision).toBe(saved.revision);
		expect(text(await partsOf(new Uint8Array(saved.disk)), 'word/document.xml')).toContain('计划乙');
		expect(saved.events.filter((one) => one.startsWith('error'))).toEqual([]);
		await start(page, Buffer.from(saved.disk).toString('base64'));
		await expect.poll(async () => (await paragraphs(page))[0]?.text).toBe('计划乙');
		expect(sha256(new Uint8Array((await state(page)).disk))).not.toBe(sha256(original));
		await page.evaluate(() => window.__anyviewHarness.officeDispose());
	});

	test('typing after the restore, then saving, writes what was typed last', async ({ page }) => {
		await draftOf(page, '计划乙');
		await start(page);
		await page.evaluate(() => window.__anyviewHarness.officeFlowRestore(0));
		await expect.poll(async () => (await paragraphs(page))[0]?.text).toBe('计划乙');
		await retitle(page, '计划丙');
		const saved = await page.evaluate(() => window.__anyviewHarness.officeFlowSave());
		expect(saved.ended).toBe(true);
		expect(saved.dirty).toBe(false);
		const document = text(await partsOf(new Uint8Array(saved.disk)), 'word/document.xml');
		expect(document).toContain('计划丙');
		expect(document).not.toContain('计划乙');
		await page.evaluate(() => window.__anyviewHarness.officeDispose());
	});

	test('the original changed under the restored draft: the save ends in a conflict, the disk is not touched, the draft is kept', async ({ page }) => {
		await draftOf(page, '计划乙');
		const other = fixtureBytes('保留.docx');
		await start(page);
		await page.evaluate(() => window.__anyviewHarness.officeFlowRestore(0));
		await expect.poll(async () => (await paragraphs(page))[0]?.text).toBe('计划乙');
		await page.evaluate((bytes) => window.__anyviewHarness.officeFlowMoveDisk(bytes), Array.from(other));
		const saved = await page.evaluate(() => window.__anyviewHarness.officeFlowSave());
		expect(saved.ended).toBe(true);
		expect(saved.saving).toBe(false);
		expect(saved.dirty).toBe(true);
		expect(saved.events.some((one) => one.startsWith('conflict'))).toBe(true);
		expect(saved.disk).toEqual(Array.from(other));
		expect((await state(page)).entries.some((one) => one.status === 'conflict')).toBe(true);
		await page.evaluate(() => window.__anyviewHarness.officeDispose());
	});
});

/**
 * Found while the fix was verified in the real vault: the application numbers the files it sees at every start,
 * and the records had been filed under that number, so a draft kept before a restart was not found after it.
 * Every opening of the file here is a new start of the application, with its own number for the file.
 */
test.describe('Scribe S15: a draft kept before a restart is found after it', () => {
	test('a draft kept under one number is restored under the next, and saving it leaves nothing waiting', async ({ page }) => {
		const original = new Uint8Array(fixtureBytes('项目.docx'));
		await start(page, fixture('项目.docx'), { fresh: true });
		await retitle(page, '计划乙');
		await page.evaluate(() => window.__anyviewHarness.officeFlowCheckpoint());
		expect((await state(page)).entries.some((one) => one.status === 'pending')).toBe(true);
		// Started again: the file is another number to the application, at the same place in the vault.
		await start(page);
		const restored = await page.evaluate(() => window.__anyviewHarness.officeFlowRestore(0));
		expect(restored.ready, restored.error).toBe(true);
		await expect.poll(async () => (await paragraphs(page))[0]?.text).toBe('计划乙');
		const saved = await page.evaluate(() => window.__anyviewHarness.officeFlowSave());
		expect(saved.ended).toBe(true);
		expect(text(await partsOf(new Uint8Array(saved.disk)), 'word/document.xml')).toContain('计划乙');
		// Opened once more, from what was written: the draft is history, and no record waits for the user.
		await start(page, Buffer.from(saved.disk).toString('base64'));
		const after = await state(page);
		expect(after.entries.filter((one) => one.status !== 'saved')).toEqual([]);
		expect(sha256(new Uint8Array(after.disk))).not.toBe(sha256(original));
		await page.evaluate(() => window.__anyviewHarness.officeDispose());
	});

	/** The database as the first version of the plugin left it, made by hand. */
	const makeFirstVersion = (page: Page) => page.evaluate(() => window.__anyviewHarness.recoveryIndexed('open'));
	const step = (page: Page, op: 'block' | 'unblock' | 'start' | 'version' | 'close') =>
		page.evaluate((name) => window.__anyviewHarness.recoveryIndexed(name), op);
	const FILE = '资料/项目报告.docx';

	test('one edit, kept at a checkpoint and again when the tab goes, is one draft: the engine stamps every export with its time', async ({ page }) => {
		await start(page, fixture('项目.docx'), { fresh: true, autoSave: false });
		await retitle(page, '计划乙');
		// Two exports of the one edit, as the real one gave in the vault: not the same bytes.
		const exportHash = async (): Promise<string> => sha256(new Uint8Array((await page.evaluate(() => window.__anyviewHarness.officeCandidate())).bytes));
		const first = await exportHash();
		await page.waitForTimeout(400);
		expect(await exportHash()).not.toBe(first);
		await page.evaluate(() => window.__anyviewHarness.officeFlowCheckpoint());
		await page.waitForTimeout(300);
		await page.evaluate(() => window.__anyviewHarness.officeFlowCheckpoint());
		expect((await state(page)).entries.filter((one) => one.status !== 'saved')).toHaveLength(1);
		// Opened again, it is one draft that is offered, and restoring and saving it leaves nothing waiting.
		await start(page);
		const restored = await page.evaluate(() => window.__anyviewHarness.officeFlowRestore(0));
		expect(restored.ready, restored.error).toBe(true);
		const saved = await page.evaluate(() => window.__anyviewHarness.officeFlowSave());
		expect(saved.ended).toBe(true);
		expect(text(await partsOf(new Uint8Array(saved.disk)), 'word/document.xml')).toContain('计划乙');
		expect((await state(page)).entries.filter((one) => one.status !== 'saved')).toEqual([]);
		await page.evaluate(() => window.__anyviewHarness.officeDispose());
	});

	test('the database the first version left is taken over as it is: its records are found by where their files are', async ({ page }) => {
		await page.goto('/');
		await makeFirstVersion(page);
		await step(page, 'start');
		// The database keeps the layout that version made: a window still running it is never waited on.
		expect((await step(page, 'version')).version).toBe(1);
		const read = (path: string) => page.evaluate((at) => window.__anyviewHarness.recoveryIndexed('list', { path: at }), path);
		// Its records are filed under where their files are.
		expect((await read(FILE)).rows?.map((row) => [row.id, row.status, row.fileId])).toEqual([
			['old-draft', 'pending', `path:${FILE}`],
			['old-saved', 'saved', `path:${FILE}`],
		]);
		expect((await read('资料/另一份.docx')).rows?.map((row) => row.id)).toEqual(['old-other']);
		// The same draft kept again by a session given another number is the record already kept, not one more.
		const put = (row: { id: string; fileId: string; path: string; status: string; base: string; content: string; at?: number }) =>
			page.evaluate((given) => window.__anyviewHarness.recoveryIndexed('put', { row: given }), row);
		const again = await put({ id: 'new-draft', fileId: 'file-1:' + FILE, path: FILE, status: 'verified', base: 'base', content: 'the draft kept before the restart' });
		expect(again.id).toBe('old-draft');
		// What is saved is trimmed to the newest two, the draft that was not written never.
		await put({ id: 'saved-again', fileId: 'file-1:' + FILE, path: FILE, status: 'saved', base: 'base', content: 'what was written after', at: 5 });
		await put({ id: 'saved-later', fileId: 'file-1:' + FILE, path: FILE, status: 'saved', base: 'base', content: 'what was written last', at: 6 });
		expect((await read(FILE)).rows?.map((row) => [row.id, row.status])).toEqual([
			['saved-later', 'saved'],
			['saved-again', 'saved'],
			['old-draft', 'verified'],
		]);
		// A folder renamed: all that is in it follows, filed under where it is now.
		await page.evaluate(() => window.__anyviewHarness.recoveryIndexed('move', { path: '资料', to: '归档' }));
		expect((await read('归档/项目报告.docx')).rows?.map((row) => [row.id, row.fileId])).toEqual([
			['saved-later', 'path:归档/项目报告.docx'],
			['saved-again', 'path:归档/项目报告.docx'],
			['old-draft', 'path:归档/项目报告.docx'],
		]);
		expect((await read('归档/另一份.docx')).rows?.map((row) => row.id)).toEqual(['old-other']);
		expect((await read(FILE)).rows).toEqual([]);
		// A record that becomes history later, as one does that was restored and saved, is history like the rest:
		// the two newest records of a file are kept, by when each was made.
		await page.evaluate(() => window.__anyviewHarness.recoveryIndexed('mark', { id: 'old-draft', status: 'saved' }));
		expect((await read('归档/项目报告.docx')).rows?.map((row) => [row.id, row.status])).toEqual([
			['saved-later', 'saved'],
			['saved-again', 'saved'],
		]);
		await step(page, 'close');
	});

	test('a window still running the earlier version, which holds the database and does not let go, keeps nothing from being read or kept', async ({ page }) => {
		await page.goto('/');
		await makeFirstVersion(page);
		await step(page, 'block');
		await step(page, 'start');
		const read = (path: string) => page.evaluate((at) => window.__anyviewHarness.recoveryIndexed('list', { path: at }), path);
		expect((await read(FILE)).rows?.map((row) => [row.id, row.status])).toEqual([
			['old-draft', 'pending'],
			['old-saved', 'saved'],
		]);
		const kept = await page.evaluate(
			(path) => window.__anyviewHarness.recoveryIndexed('put', { row: { id: 'new-draft', fileId: '', path, status: 'pending', base: 'older', content: 'kept while the other window is open' } }),
			FILE,
		);
		expect(kept.id).toBe('new-draft');
		expect((await read(FILE)).rows?.map((row) => row.id)).toEqual(['new-draft', 'old-draft', 'old-saved']);
		await step(page, 'unblock');
		await step(page, 'close');
	});
});
