import { describe, expect, it, beforeAll, afterAll } from 'vitest';
import { randomUUID } from 'node:crypto';
import { PDFDocument } from '@cantoo/pdf-lib';
import { PdfDocumentSession } from '../../src/formats/pdf/document';
import { setPdfContentBackendFactory, type PdfContentBackend } from '../../src/formats/pdf/content-editor';
import { comparePdfFidelity, contentPagesOf, intentsOf, sameBytes } from '../../src/formats/pdf/fidelity';
import {
	createNodeContentBackend,
	expectOf,
	fixture,
	nodeEngine,
	resetPdfRuntime,
} from './pdf-harness';

const NONE = { annotate: false, forms: false, pages: false, content: false };
const objectNumber = (ref: { objectNumber: number }): number => ref.objectNumber;

describe('PDF fidelity comparison between a file and its edited candidate', () => {
	let backend: PdfContentBackend;

	beforeAll(async () => {
		backend = createNodeContentBackend();
		setPdfContentBackendFactory(() => backend);
	});

	afterAll(async () => {
		setPdfContentBackendFactory(null);
		await resetPdfRuntime();
	});

	it('reads an untouched round trip as unchanged, and tells intents from part names', async () => {
		const engine = await nodeEngine();
		const bytes = await fixture('合同.pdf');
		const session = await PdfDocumentSession.open(engine, bytes);
		try {
			const out = await session.download();
			const report = await comparePdfFidelity(engine, bytes, out, NONE, new Set());
			expect(report.changed).toEqual([]);
			// Saving without editing must be recognised as "nothing to write", not as corruption.
			expect(report.problems).toEqual(['候选文件与原件完全相同']);
			expect(sameBytes(bytes, out.slice(0))).toBe(true);
			expect(sameBytes(bytes, bytes.slice(0, 10))).toBe(false);
		} finally {
			await session.close();
		}
		expect(intentsOf(['annotate', 'content:7'])).toEqual({ annotate: true, forms: false, pages: false, content: true });
		expect([...contentPagesOf(['content:7,10', 'annotate'])]).toEqual([7, 10]);
	});

	it('accepts each kind of edit only under its own intent', async () => {
		const engine = await nodeEngine();
		const bytes = await fixture('合同.pdf');
		const session = await PdfDocumentSession.open(engine, bytes);
		try {
			const [first, second] = await session.pages();
			const third = (await session.pages())[2]!;

			await session.apply({
				ops: [{ type: 'annotations.create', page: first!.ref, data: { subtype: 'text', rect: { x: 20, y: 20, width: 24, height: 24 }, contents: '便签' } }],
			}, 'annotate');
			const noted = await session.download();
			const flagged = await comparePdfFidelity(engine, bytes, noted, NONE, new Set());
			expect(flagged.problems.some((problem) => problem.includes('批注'))).toBe(true);
			expect(flagged.changed).toContain('annotate');
			expect((await comparePdfFidelity(engine, bytes, noted, { ...NONE, annotate: true }, new Set())).problems).toEqual([]);

			const forms = await session.doc().forms.list();
			const customer = forms.fields.find((field) => field.name === 'customer.name')!;
			await session.apply({ ops: [{ type: 'forms.setValue', field: customer.ref, value: { value: '王小明' } }] }, 'forms');
			const filled = await session.download();
			const both = { ...NONE, annotate: true, forms: true };
			expect((await comparePdfFidelity(engine, bytes, filled, { ...NONE, annotate: true }, new Set())).problems.some((p) => p.includes('表单'))).toBe(true);
			expect((await comparePdfFidelity(engine, bytes, filled, both, new Set())).problems).toEqual([]);

			await session.apply({ ops: [{ type: 'pages.reorder', pages: [third.ref], position: 'start' }] }, 'pages');
			const reordered = await session.download();
			expect((await comparePdfFidelity(engine, bytes, reordered, both, new Set())).problems.some((p) => p.includes('页面顺序'))).toBe(true);
			const everything = { ...both, pages: true };
			// With pages allowed, per-page comparison is skipped; page rotation, text and widgets are not checked positionally.
			expect((await comparePdfFidelity(engine, bytes, reordered, everything, new Set())).problems).toEqual([]);
			expect(objectNumber(second!.ref)).toBeGreaterThan(0);
		} finally {
			await session.close();
		}
	});

	it('accepts a rewritten page only on the page that was rewritten', async () => {
		const engine = await nodeEngine();
		const bytes = await fixture('合同.pdf');
		const session = await PdfDocumentSession.open(engine, bytes);
		try {
			const first = (await session.pages())[0]!;
			const page = await backend.inspect(bytes, 0);
			const target = page.objects.find((item) => item.kind === 'text' && item.text === 'ABC');
			if (!target) throw new Error('sample text object missing');
			const result = await backend.apply(bytes, 0, page, [{ kind: 'replace-text', object: target.index, expect: expectOf(target), text: 'XYZ' }]);
			const content = { ...NONE, content: true };
			const right = await comparePdfFidelity(engine, bytes, result.bytes, content, new Set([objectNumber(first.ref)]));
			expect(right.problems).toEqual([]);
			expect(right.changed).toContain('content');
			const wrong = await comparePdfFidelity(engine, bytes, result.bytes, content, new Set([999]));
			expect(wrong.problems.some((problem) => problem.includes('第 1 页的文字'))).toBe(true);
			const silent = await comparePdfFidelity(engine, bytes, result.bytes, NONE, new Set([objectNumber(first.ref)]));
			expect(silent.problems.some((problem) => problem.includes('第 1 页的文字'))).toBe(true);
		} finally {
			await session.close();
		}
	});

	it('keeps an encrypted file encrypted when it is saved', async () => {
		const engine = await nodeEngine();
		// Ephemeral values for this run only.
		const user = randomUUID();
		const owner = randomUUID();
		const source = await PDFDocument.load(await fixture('合同.pdf'));
		source.encrypt({ userPassword: user, ownerPassword: owner });
		const lockedBytes = new Uint8Array(await source.save());
		const session = await PdfDocumentSession.open(engine, lockedBytes);
		try {
			expect(await session.unlock(owner)).toBe(true);
			const page = (await session.pages())[0]!;
			await session.apply({
				ops: [{ type: 'annotations.create', page: page.ref, data: { subtype: 'square', rect: { x: 30, y: 30, width: 40, height: 40 } } }],
			}, 'annotate');
			const out = await session.download();
			// The saved file must still ask for its opening secret: either it refuses to
			// open without one, or it opens locked.
			const outcome = await engine.open({ kind: 'bytes', bytes: out.slice(0) })
				.then((doc) => ({ opened: true as const, doc }))
				.catch((error: unknown) => ({ opened: false as const, error }));
			let asksForSecret = true;
			if (outcome.opened) {
				asksForSecret = outcome.doc.security.state.encryption.requiresPassword === true;
				await outcome.doc.close();
			}
			expect(asksForSecret).toBe(true);
			const report = await comparePdfFidelity(engine, lockedBytes, out, { ...NONE, annotate: true }, new Set(), owner);
			expect(report.problems).toEqual([]);
			expect(report.changed).toContain('annotate');
		} finally {
			await session.close();
		}
	});
});
