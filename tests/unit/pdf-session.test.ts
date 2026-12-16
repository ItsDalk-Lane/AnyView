import { describe, expect, it, beforeAll, afterAll } from 'vitest';
import { randomUUID } from 'node:crypto';
import { PDFDocument } from '@cantoo/pdf-lib';
import { AppError } from '../../src/core/contracts';
import { PdfDocumentSession, MAX_PDF_EPOCHS } from '../../src/formats/pdf/document';
import { setPdfContentBackendFactory, type PdfContentBackend } from '../../src/formats/pdf/content-editor';
import {
	createNodeContentBackend,
	expectOf,
	fixture,
	nodeEngine,
	resetPdfRuntime,
} from './pdf-harness';

describe('PDF document session: history across engine and content edits', () => {
	let backend: PdfContentBackend;

	beforeAll(async () => {
		backend = createNodeContentBackend();
		setPdfContentBackendFactory(() => backend);
	});

	afterAll(async () => {
		setPdfContentBackendFactory(null);
		await resetPdfRuntime();
	});

	async function rewriteText(session: PdfDocumentSession, pageIndex: number, from: string, to: string) {
		const revision = session.revision();
		const bytes = await session.download();
		const page = await backend.inspect(bytes, pageIndex);
		const target = page.objects.find((o) => o.kind === 'text' && o.text === from);
		if (!target) throw new Error(`no text object ${from}`);
		const result = await backend.apply(bytes, pageIndex, page, [{ kind: 'replace-text', object: target.index, expect: expectOf(target), text: to }]);
		const pageRef = (await session.pages())[pageIndex]?.ref.objectNumber ?? -1;
		await session.replaceContent(revision, result.bytes, pageRef);
	}

	async function search(session: PdfDocumentSession, text: string) {
		return (await session.doc().search.query({ text })).matches.length;
	}

	it('keeps engine edits undoable across a content rewrite, in both directions', async () => {
		const session = await PdfDocumentSession.open(await nodeEngine(), await fixture('合同.pdf'));
		try {
			expect(session.capabilities.signed).toBe(false);
			expect(session.capabilities.canAnnotate).toBe(true);
			const page1 = (await session.pages())[0]!;
			await session.apply({
				ops: [{
					type: 'annotations.create',
					page: page1.ref,
					data: {
						subtype: 'highlight',
						quadPoints: [{ upperLeft: { x: 60, y: 60 }, upperRight: { x: 160, y: 60 }, lowerLeft: { x: 60, y: 90 }, lowerRight: { x: 160, y: 90 } }],
					},
				}],
			}, 'annotate');
			expect(await search(session, 'ABC')).toBe(1);

			// Content rewrite: the document instance changes, the highlight survives.
			await rewriteText(session, 0, 'ABC', 'XYZ');
			expect(session.intent()).toEqual(['annotate', 'content']);
			expect(await search(session, 'XYZ')).toBe(1);
			expect(await search(session, 'ABC')).toBe(0);
			expect((await session.doc().annotations.list()).annotations.filter((a) => a.subtype === 'highlight')).toHaveLength(1);

			// Undo the rewrite: back on the previous instance, where ABC still exists.
			expect(await session.undo()).toBe(true);
			expect(await search(session, 'ABC')).toBe(1);
			expect(await search(session, 'XYZ')).toBe(0);

			// The engine edit before the rewrite is still individually undoable.
			expect(await session.undo()).toBe(true);
			expect((await session.doc().annotations.list()).annotations.filter((a) => a.subtype === 'highlight')).toHaveLength(0);
			expect(session.isPristine()).toBe(true);
			expect(session.intent()).toEqual([]);

			expect(await session.redo()).toBe(true);
			expect(await session.redo()).toBe(true);
			expect(await search(session, 'XYZ')).toBe(1);
			expect((await session.doc().annotations.list()).annotations.filter((a) => a.subtype === 'highlight')).toHaveLength(1);

			// An engine edit on the rewritten instance, then a new rewrite: three live states.
			const page2 = (await session.pages())[1]!;
			await session.apply({
				ops: [{ type: 'annotations.create', page: page2.ref, data: { subtype: 'text', rect: { x: 20, y: 20, width: 24, height: 24 }, contents: '审阅' } }],
			}, 'annotate');
			await rewriteText(session, 0, 'XYZ', 'XYZ2');
			expect(await search(session, 'XYZ2')).toBe(1);
			await session.undo();
			await session.undo();
			expect(await search(session, 'XYZ')).toBe(1);
			expect((await session.doc().annotations.list()).annotations.filter((a) => a.subtype === 'text' && a.contents === '审阅')).toHaveLength(0);

			// A fresh edit discards the redo branch and releases its rewritten copies.
			expect(session.canRedo()).toBe(true);
			await session.apply({
				ops: [{ type: 'annotations.create', page: page2.ref, data: { subtype: 'square', rect: { x: 40, y: 40, width: 40, height: 40 } } }],
			}, 'annotate');
			expect(session.canRedo()).toBe(false);
		} finally {
			await session.close();
		}
	});

	it('bounds live rewritten copies and stays consistent after trimming', async () => {
		const session = await PdfDocumentSession.open(await nodeEngine(), await fixture('合同.pdf'));
		try {
			for (let step = 0; step < 10; step++) {
				const bytes = await session.download();
				const page = await backend.inspect(bytes, 1);
				// Single digits sit side by side without touching each other.
				const result = await backend.apply(bytes, 1, page, [{
					kind: 'insert-text',
					origin: { x: 60 + step * 14, y: 300 },
					fontSize: 12,
					color: [0, 0, 0],
					text: String(step),
				}]);
				await session.replaceContent(session.revision(), result.bytes, (await session.pages())[1]?.ref.objectNumber ?? -1);
			}
			expect((await session.doc().pages.list()).pageCount).toBe(3);
			// More rewrites than the epoch limit: the oldest steps were released, the document is intact.
			let steps = 0;
			while (await session.undo()) steps++;
			expect(steps).toBeGreaterThan(0);
			expect(steps).toBeLessThan(10);
			expect(MAX_PDF_EPOCHS).toBe(8);
			expect((await session.doc().pages.list()).pageCount).toBe(3);
		} finally {
			await session.close();
		}
	});

	it('reports password, permission and signature states and refuses what the file forbids', async () => {
		const engine = await nodeEngine();
		const base = await fixture('合同.pdf');
		// Ephemeral values for this run only.
		const owner = randomUUID();
		const user = randomUUID();

		const lockedDoc = await PDFDocument.load(base);
		lockedDoc.encrypt({ userPassword: user, ownerPassword: owner });
		const lockedBytes = new Uint8Array(await lockedDoc.save());
		const locked = await PdfDocumentSession.open(engine, lockedBytes);
		try {
			expect(locked.capabilities.requiresPassword).toBe(true);
			expect(locked.capabilities.signed).toBe(false);
			await expect(locked.pages()).rejects.toMatchObject({ code: 'encrypted' });
			expect(await locked.unlock('wrong')).toBe(false);
			expect(locked.capabilities.requiresPassword).toBe(true);
			expect(await locked.unlock(user)).toBe(true);
			expect(locked.capabilities.requiresPassword).toBe(false);
			expect((await locked.pages()).length).toBe(3);
			// The sample was encrypted without granting any editing right to the user password.
			expect(locked.capabilities.canAnnotate).toBe(false);
			await expect(locked.apply({
				ops: [{ type: 'annotations.create', page: (await locked.pages())[0]!.ref, data: { subtype: 'square', rect: { x: 4, y: 4, width: 20, height: 20 } } }],
			}, 'annotate')).rejects.toSatisfy((error: unknown) => error instanceof AppError && error.code === 'permission');
		} finally {
			await locked.close();
		}

		const signed = await PdfDocumentSession.open(engine, await fixture('边界/签名.pdf'));
		try {
			expect(signed.capabilities.signed).toBe(true);
		} finally {
			await signed.close();
		}

		const damaged = await PdfDocumentSession.open(engine, await fixture('边界/损坏.pdf')).catch((error: unknown) => error);
		expect(damaged).toBeInstanceOf(AppError);
		expect((damaged as AppError).code).toBe('format-mismatch');
	});
});
