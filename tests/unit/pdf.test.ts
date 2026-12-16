import { describe, expect, it, beforeAll, afterAll } from 'vitest';
import { readFile } from 'node:fs/promises';
import { randomUUID } from 'node:crypto';
import { zstdDecompressSync } from 'node:zlib';
import { init, type WrappedPdfiumModule } from '@embedpdf/pdfium';
import { localEngine, type LocalEngine } from '@embedpdf/engine/portable';
import { PDFDocument, StandardFonts, degrees } from '@cantoo/pdf-lib';
import {
	clientPointToPage,
	devicePointToPdf,
	pagePointToDisplay,
	pagePointToPdfPoint,
	pageRectToPdfBox,
	pdfBoxToPageRect,
	pdfPointToPagePoint,
	rotatedSize,
} from '../../src/formats/pdf/coordinates';
import { coveredCodePoints, createFontSubsetter, type FontSubsetter } from '../../src/formats/pdf/font-subset';
import {
	PdfEditError,
	applyPdfEdits,
	inspectPdfPage,
	placeRaster,
	type PdfBox,
	type PdfObjectInfo,
	type Raster,
} from '../../src/formats/pdf/edit-core';

const FIXTURE = (name: string) => new URL(`../fixtures/source/${name}`, import.meta.url);

function at<T>(list: readonly T[], index: number): T {
	const value = list[index];
	if (value === undefined) throw new Error(`缺少第 ${index} 项`);
	return value;
}

/** Engine refs are object numbers in every file these tests produce. */
function numberOf(ref: { kind: string; objectNumber?: number } | null | undefined): number {
	if (!ref || ref.kind !== 'objectNumber' || typeof ref.objectNumber !== 'number') {
		throw new Error(`unexpected ref kind ${ref?.kind}`);
	}
	return ref.objectNumber;
}

function expectOf(obj: PdfObjectInfo) {
	return {
		kind: obj.kind,
		bounds: obj.bounds,
		matrix: obj.matrix,
		text: obj.text,
		font: obj.font,
		fontSize: obj.fontSize,
	};
}

function makeRaster(width: number, height: number, rgb: [number, number, number]): Raster {
	const rgba = new Uint8Array(width * height * 4);
	for (let i = 0; i < width * height; i++) {
		rgba[i * 4] = rgb[0];
		rgba[i * 4 + 1] = rgb[1];
		rgba[i * 4 + 2] = rgb[2];
		rgba[i * 4 + 3] = 255;
	}
	return { width, height, rgba };
}

describe('PDF engine and PDFium original-content editing (D01–D05)', () => {
	let pdfium: WrappedPdfiumModule;
	let engine: LocalEngine;
	let cjkFont: Uint8Array;
	let subsetter: FontSubsetter | null = null;
	let contractBytes: Uint8Array;

	beforeAll(async () => {
		const [wasmBinary, hbWasm, packedFont, contract] = await Promise.all([
			readFile(new URL('../../node_modules/@embedpdf/pdfium/dist/pdfium.wasm', import.meta.url)),
			readFile(new URL('../../node_modules/harfbuzzjs/dist/harfbuzz-subset.wasm', import.meta.url)),
			readFile(new URL('../../node_modules/@betteroffice/fonts-cjk/assets/NotoSansSC-Regular.otf.zst', import.meta.url)),
			readFile(FIXTURE('合同.pdf')),
		]);
		cjkFont = new Uint8Array(zstdDecompressSync(packedFont));
		contractBytes = new Uint8Array(contract);
		pdfium = await init({ wasmBinary: Uint8Array.from(wasmBinary).buffer });
		pdfium.PDFiumExt_Init();
		subsetter = await createFontSubsetter(new Uint8Array(hbWasm), cjkFont);
		engine = localEngine({
			defaultFallbackFonts: false,
			fallbackFonts: [{ key: 'noto-cjk', familyName: 'Noto Sans SC', data: cjkFont }],
		});
	}, 60_000);

	afterAll(async () => {
		subsetter?.dispose();
		await engine?.destroy();
	});

	it('D01: opens contract, renders page 1, checks security/encryption/signature/damaged/scanned boundaries', async () => {
		const doc = await engine.open({ kind: 'bytes', bytes: contractBytes.slice(0) });
		try {
			const { pages, pageCount } = await doc.pages.list();
			expect(pageCount).toBe(3);
			expect(at(pages, 1).rotation).toBe(90);
			const image = await doc.page(at(pages, 0).ref).render.image({ viewport: { kind: 'width', width: 600 } });
			expect(image.width).toBe(600);
			expect(image.height).toBeGreaterThan(700);
			expect(doc.security.allows('doc.download')).toBe(true);
			const downloaded = await doc.download();
			expect(downloaded.length).toBe(contractBytes.length);
		} finally {
			await doc.close();
		}

		// Encrypted PDF generated with an ephemeral per-run token: locked without it, unlocks only in session.
		const userCode = randomUUID();
		const ownerCode = randomUUID();
		const encDoc = await PDFDocument.load(contractBytes);
		encDoc.encrypt({ userPassword: userCode, ownerPassword: ownerCode });
		const encBytes = new Uint8Array(await encDoc.save());
		const locked = await engine.open({ kind: 'bytes', bytes: encBytes.slice(0) });
		try {
			expect(locked.security.state.encryption.requiresPassword).toBe(true);
			await expect(locked.pages.list()).rejects.toThrow();
			await locked.security.unlock({ password: userCode });
			expect(locked.security.state.encryption.requiresPassword).toBe(false);
			expect((await locked.pages.list()).pageCount).toBe(3);
		} finally {
			await locked.close();
		}

		// Restricted PDF: permissions block modification until owner unlock lifts them.
		const restDoc = await PDFDocument.load(contractBytes);
		restDoc.encrypt({
			userPassword: '',
			ownerPassword: ownerCode,
			permissions: { printing: 'highResolution', copying: true },
		});
		const restrictedBytes = new Uint8Array(await restDoc.save());
		const restricted = await engine.open({ kind: 'bytes', bytes: restrictedBytes.slice(0) });
		try {
			expect(restricted.security.allows('doc.annotate.modify')).toBe(false);
			expect(restricted.security.allows('doc.forms.fill')).toBe(false);
			expect(restricted.security.allows('doc.pages.assemble')).toBe(false);
			await restricted.security.unlock({ password: ownerCode });
			expect(restricted.security.allows('doc.annotate.modify')).toBe(true);
			expect(restricted.security.allows('doc.forms.fill')).toBe(true);
		} finally {
			await restricted.close();
		}

		// Signed PDF: signature is detected so callers preserve the original and warn on save-as.
		const signedBytes = new Uint8Array(await readFile(FIXTURE('边界/签名.pdf')));
		const signed = await engine.open({ kind: 'bytes', bytes: signedBytes.slice(0) });
		try {
			const sigs = await signed.signatures.list();
			expect(sigs.signatures.length).toBe(1);
		} finally {
			await signed.close();
		}

		// Damaged & fake PDFs are refused cleanly.
		const damaged = new Uint8Array(await readFile(FIXTURE('边界/损坏.pdf')));
		await expect(engine.open({ kind: 'bytes', bytes: damaged })).rejects.toThrow();
		const fake = new Uint8Array(await readFile(FIXTURE('边界/伪装.pdf')));
		await expect(engine.open({ kind: 'bytes', bytes: fake })).rejects.toThrow();

		// Scanned PDF has only an image object and zero editable text objects.
		const scanned = new Uint8Array(await readFile(FIXTURE('边界/扫描页.pdf')));
		const scannedPage = inspectPdfPage(pdfium, scanned, 0);
		expect(scannedPage.objects.filter((o) => o.kind === 'text')).toHaveLength(0);
		expect(scannedPage.objects.filter((o) => o.kind === 'image')).toHaveLength(1);
	});

	it('D01: converts coordinates accurately across 0/90/180/270 rotations and non-zero crop origins', async () => {
		const crop: PdfBox = { left: 40, bottom: 60, right: 540, top: 760 };
		const rawPoint = { x: 140, y: 660 };
		const pagePoint = pdfPointToPagePoint(rawPoint, crop);
		expect(pagePoint).toEqual({ x: 100, y: 100 });
		expect(pagePointToPdfPoint(pagePoint, crop)).toEqual(rawPoint);

		const rawBox: PdfBox = { left: 100, bottom: 200, right: 250, top: 320 };
		const pageRect = pdfBoxToPageRect(rawBox, crop);
		expect(pageRectToPdfBox(pageRect, crop)).toEqual(rawBox);

		for (const rotation of [0, 90, 180, 270] as const) {
			const dims = rotatedSize(crop, rotation);
			const scale = 1.5;
			const displayW = dims.width * scale;
			const displayH = dims.height * scale;
			const display = pagePointToDisplay(pagePoint, crop, rotation, displayW, displayH);
			const back = clientPointToPage(
				display.x + 25,
				display.y + 40,
				{ left: 25, top: 40, width: displayW, height: displayH },
				crop,
				rotation,
			);
			expect(back.x).toBeCloseTo(pagePoint.x, 4);
			expect(back.y).toBeCloseTo(pagePoint.y, 4);
		}

		// Verify PDFium's own FPDF_DeviceToPage on a real page with non-zero crop box and all 4 rotations.
		const doc = await PDFDocument.create();
		const p = doc.addPage([600, 800]);
		p.setCropBox(50, 80, 400, 600);
		p.setRotation(degrees(90));
		const helv = await doc.embedFont(StandardFonts.Helvetica);
		p.drawText('CROP', { x: 120, y: 300, size: 18, font: helv });
		const raw = new Uint8Array(await doc.save());

		const mem = pdfium.pdfium;
		const ptr = mem.wasmExports.malloc(raw.length);
		mem.HEAPU8.set(raw, ptr);
		const pdfDoc = pdfium.FPDF_LoadMemDocument(ptr, raw.length, '');
		const pdfPage = pdfium.FPDF_LoadPage(pdfDoc, 0);
		try {
			for (const rotate of [0, 1, 2, 3] as const) {
				const center = devicePointToPdf(pdfium, pdfPage, { startX: 0, startY: 0, width: 800, height: 600, rotate }, 400, 300);
				expect(center).not.toBeNull();
				expect(center!.x).toBeCloseTo(250, 0);
				expect(center!.y).toBeCloseTo(380, 0);
			}
			// Arbitrary points: our own rotation math must agree with PDFium's device-to-page
			// conversion for the page's intrinsic 90° turn and each extra quarter turn.
			const intrinsic: PdfBox = { left: 50, bottom: 80, right: 450, top: 680 };
			for (const extra of [0, 90, 180, 270] as const) {
				const shown = rotatedSize(intrinsic, (90 + extra) % 360);
				const width = shown.width * 1.25;
				const height = shown.height * 1.25;
				const probes: ReadonlyArray<readonly [number, number]> = [[10, 20], [width * 0.3, height * 0.7], [width - 5, 4]];
				for (const [dx, dy] of probes) {
					const expected = devicePointToPdf(pdfium, pdfPage, { startX: 0, startY: 0, width, height, rotate: (extra / 90) as 0 | 1 | 2 | 3 }, dx, dy)!;
					const unrotated = clientPointToPage(dx, dy, { left: 0, top: 0, width, height }, intrinsic, (90 + extra) % 360);
					const ours = pagePointToPdfPoint(unrotated, intrinsic);
					expect(ours.x).toBeCloseTo(expected.x, 2);
					expect(ours.y).toBeCloseTo(expected.y, 2);
				}
			}
		} finally {
			pdfium.FPDF_ClosePage(pdfPage);
			pdfium.FPDF_CloseDocument(pdfDoc);
			mem.wasmExports.free(ptr);
		}
	});

	it('D02 & D03: highlights rotated page 2 with reply, fills Chinese form, reorders/rotates/copies/deletes/extracts and reopens', async () => {
		const doc = await engine.open({ kind: 'bytes', bytes: contractBytes.slice(0) });
		let saved: Uint8Array;
		let extracted: Uint8Array;
		try {
			await doc.fonts.setEmbeddingPolicy('subset');
			const initialPages = (await doc.pages.list()).pages;
			const p1Ref = at(initialPages, 0).ref;
			const p2Ref = at(initialPages, 1).ref;
			const p3Ref = at(initialPages, 2).ref;

			// D02: Highlight text on rotated page 2 and attach a reply.
			const found = await doc.search.query({ text: 'ROTATED' });
			expect(found.matches).toHaveLength(1);
			expect(numberOf(at(found.matches, 0).page)).toBe(numberOf(p2Ref));
			const hl = await doc.page(p2Ref).annotations.create({
				subtype: 'highlight',
				quadPoints: at(found.matches, 0).segments.map((segment) => segment.quad),
				color: '#ffeb3b',
			});
			const reply = await doc.page(p2Ref).annotations.create({
				subtype: 'text',
				rect: { x: 120, y: 120, width: 24, height: 24 },
				contents: '已核对旋转页条款',
				reply: { to: hl.annotation.ref, type: 'reply' },
			});
			expect(numberOf(reply.annotation.reply?.to)).toBe(numberOf(hl.annotation.ref));

			// Free-text annotation with Chinese using local subset font, plus undo transaction check.
			const noteTx = await doc.apply({
				ops: [{
					type: 'annotations.create',
					page: p1Ref,
					data: {
						subtype: 'free-text',
						rect: { x: 80, y: 400, width: 180, height: 28 },
						contents: '临时批注',
						fontFamily: 'noto-cjk',
						fontSize: 12,
					},
				}],
			});
			expect((await doc.page(p1Ref).annotations.list()).annotations).toHaveLength(1);
			await doc.apply({ undoOf: noteTx.meta.opId });
			expect((await doc.page(p1Ref).annotations.list()).annotations).toHaveLength(0);

			// D02: Fill page 3 form with Chinese and toggle checkbox & combobox.
			const forms = await doc.forms.list();
			const customer = forms.fields.find((f) => f.name === 'customer.name')!;
			const agree = forms.fields.find((f) => f.name === 'agree')!;
			const plan = forms.fields.find((f) => f.name === 'plan')!;
			await doc.forms.setValue(customer.ref, { value: '张伟明' });
			await doc.forms.setValue(agree.ref, { checked: true });
			await doc.forms.setValue(plan.ref, { value: '乙' });

			// D03: Move page 3 before page 1, rotate original page 2 to 180°, copy & delete one page, extract page 3.
			await doc.pages.reorder([p3Ref], 'start');
			await doc.pages.rotate([p2Ref], 180);
			const copied = await doc.pages.copy([p1Ref], 'end');
			expect((await doc.pages.list()).pageCount).toBe(4);
			await doc.pages.delete([at(copied.insertedPages, 0)]);
			expect((await doc.pages.list()).pageCount).toBe(3);
			// Refuses deleting every page.
			const remaining = (await doc.pages.list()).pages;
			await expect(doc.pages.delete(remaining.map((p) => p.ref))).rejects.toThrow();

			extracted = await doc.pages.extract([p3Ref]);
			saved = await doc.download();
			// Subsetting keeps the output compact (well under 500 KB, not 7+ MB).
			expect(saved.length).toBeLessThan(500_000);
		} finally {
			await doc.close();
		}

		// Reopen from bytes and verify every change persisted accurately.
		const reopened = await engine.open({ kind: 'bytes', bytes: saved.slice(0) });
		try {
			const pages = (await reopened.pages.list()).pages;
			expect(pages).toHaveLength(3);
			const p0Text = (await reopened.page(at(pages, 0).ref).text.get()).text;
			expect(p0Text).toContain('第三页：表单与批注');
			expect(at(pages, 2).rotation).toBe(180);

			const anns = (await reopened.annotations.list()).annotations;
			expect(anns.some((a) => a.subtype === 'highlight' && numberOf(a.page) === numberOf(at(pages, 2).ref))).toBe(true);
			expect(anns.some((a) => a.subtype === 'text' && a.contents === '已核对旋转页条款' && a.reply !== null)).toBe(true);

			const forms = (await reopened.forms.list()).fields;
			expect(forms.find((f) => f.name === 'customer.name')).toMatchObject({ value: '张伟明' });
			expect(forms.find((f) => f.name === 'agree')).toMatchObject({ checked: true });
			expect(forms.find((f) => f.name === 'plan')).toMatchObject({ value: '乙' });

			const outline = (await reopened.outline.get()).items;
			expect(outline.map((i) => i.title)).toEqual(['封面', '付款条款', '签署页']);
			const last = at(outline, 2);
			expect(last.target?.kind === 'goto' ? numberOf(last.target.destination.page) : -1).toBe(numberOf(at(pages, 0).ref));
		} finally {
			await reopened.close();
		}

		const extDoc = await engine.open({ kind: 'bytes', bytes: extracted });
		try {
			expect((await extDoc.pages.list()).pageCount).toBe(1);
			const extForms = (await extDoc.forms.list()).fields;
			expect(extForms.find((f) => f.name === 'customer.name')).toMatchObject({ value: '张伟明' });
		} finally {
			await extDoc.close();
		}
	});

	it('D04 & D05: rewrites ABC to XYZ and replaces PNG via PDFium, verifies via EmbedPDF, refuses unsafe edits', async () => {
		const page0 = inspectPdfPage(pdfium, contractBytes, 0);
		const abc = page0.objects.find((o) => o.kind === 'text' && o.text === 'ABC')!;
		const png = page0.objects.find((o) => o.kind === 'image')!;
		expect(abc).toBeDefined();
		expect(png).toBeDefined();

		const replacementRaster = makeRaster(64, 64, [20, 180, 90]);
		const edited = applyPdfEdits(
			pdfium,
			contractBytes,
			0,
			page0,
			[
				{ kind: 'replace-text', object: abc.index, expect: expectOf(abc), text: 'XYZ' },
				{ kind: 'replace-image', object: png.index, expect: expectOf(png), raster: replacementRaster, fit: 'cover' },
			],
			{ bytes: cjkFont, subsetter },
		);

		const reopened = await engine.open({ kind: 'bytes', bytes: edited.bytes.slice(0) });
		try {
			expect((await reopened.search.query({ text: 'XYZ' })).matches).toHaveLength(1);
			expect((await reopened.search.query({ text: 'ABC' })).matches).toHaveLength(0);
			const pages = (await reopened.pages.list()).pages;
			expect(pages).toHaveLength(3);
			expect((await reopened.page(at(pages, 0).ref).text.get()).text).toContain('合成合同');
			expect(at(pages, 1).rotation).toBe(90);
			expect((await reopened.forms.list()).fields.find((f) => f.name === 'customer.name')).toMatchObject({ value: '李明' });
			expect((await reopened.outline.get()).items).toHaveLength(3);
		} finally {
			await reopened.close();
		}

		const afterPage0 = inspectPdfPage(pdfium, edited.bytes, 0);
		const newImg = afterPage0.objects.find((o) => o.kind === 'image')!;
		expect(newImg.image).toEqual({ width: 64, height: 43 });

		const page1 = inspectPdfPage(pdfium, edited.bytes, 1);
		const rotatedText = page1.objects.find((o) => o.kind === 'text' && o.text === 'ROTATED')!;
		expect(page1.rotation).toBe(90);
		const zhEdited = applyPdfEdits(
			pdfium,
			edited.bytes,
			1,
			page1,
			[{ kind: 'replace-text', object: rotatedText.index, expect: expectOf(rotatedText), text: '中文条款' }],
			{ bytes: cjkFont, subsetter },
		);
		expect(zhEdited.bytes.length - edited.bytes.length).toBeLessThan(80_000);
		const zhDoc = await engine.open({ kind: 'bytes', bytes: zhEdited.bytes.slice(0) });
		try {
			expect((await zhDoc.search.query({ text: '中文条款' })).matches).toHaveLength(1);
			expect((await zhDoc.search.query({ text: 'ROTATED' })).matches).toHaveLength(0);
		} finally {
			await zhDoc.close();
		}

		const clippedBytes = new Uint8Array(await readFile(FIXTURE('边界/裁剪.pdf')));
		const clippedPage = inspectPdfPage(pdfium, clippedBytes, 0);
		const clippedObj = clippedPage.objects.find((o) => o.text === 'CLIPPED')!;
		expect(clippedObj.clipped).toBe(true);
		expect(() => applyPdfEdits(
			pdfium,
			clippedBytes,
			0,
			clippedPage,
			[{ kind: 'replace-text', object: clippedObj.index, expect: expectOf(clippedObj), text: 'NEW' }],
			{ bytes: cjkFont, subsetter },
		)).toThrow(PdfEditError);

		try {
			applyPdfEdits(
				pdfium,
				contractBytes,
				0,
				page0,
				[{ kind: 'replace-text', object: abc.index, expect: { ...expectOf(abc), text: 'STALE' }, text: 'XYZ' }],
				{ bytes: cjkFont, subsetter },
			);
			expect.unreachable('should reject stale target');
		} catch (error) {
			expect(error).toBeInstanceOf(PdfEditError);
			expect((error as PdfEditError).code).toBe('target-changed');
		}

		try {
			applyPdfEdits(
				pdfium,
				contractBytes,
				0,
				page0,
				[{ kind: 'move-object', object: abc.index, expect: expectOf(abc), dx: 1000, dy: 0 }],
				{ bytes: cjkFont, subsetter },
			);
			expect.unreachable('should reject out-of-page move');
		} catch (error) {
			expect(error).toBeInstanceOf(PdfEditError);
			expect((error as PdfEditError).code).toBe('out-of-page');
		}

		const contain = placeRaster({ width: 100, height: 50 }, { left: 0, bottom: 0, right: 100, top: 100 }, 'contain');
		expect(contain.crop).toBeNull();
		expect(contain.matrix).toEqual([100, 0, 0, 50, 0, 25]);
		const cover = placeRaster({ width: 100, height: 50 }, { left: 0, bottom: 0, right: 100, top: 100 }, 'cover');
		expect(cover.crop).toEqual({ x: 25, y: 0, width: 50, height: 50 });
		expect(cover.matrix).toEqual([100, 0, 0, 100, 0, 0]);
		expect(coveredCodePoints(cjkFont)?.has('中'.codePointAt(0)!)).toBe(true);
	});

	it('D04 & D05: supports insert/size/color/delete text, insert/scale/rotate image, and isolates shared images across pages', async () => {
		// Create a 2-page PDF whose pages share one embedded image resource.
		const doc = await PDFDocument.create();
		doc.registerFontkit((await import('@cantoo/fontkit')).default);
		const helv = await doc.embedFont(StandardFonts.Helvetica);
		const p1 = doc.addPage([600, 800]);
		const p2 = doc.addPage([600, 800]);
		// A 1×1 opaque PNG, embedded once and drawn on both pages.
		const onePxPng = Buffer.from(
			'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==',
			'base64',
		);
		const sharedImg = await doc.embedPng(onePxPng);
		p1.drawText('HELLO', { x: 80, y: 700, size: 18, font: helv });
		p1.drawImage(sharedImg, { x: 80, y: 400, width: 100, height: 100 });
		p2.drawImage(sharedImg, { x: 80, y: 400, width: 100, height: 100 });
		const raw = new Uint8Array(await doc.save());

		const info0 = inspectPdfPage(pdfium, raw, 0);
		const hello = info0.objects.find((o) => o.kind === 'text' && o.text === 'HELLO')!;
		const img0 = info0.objects.find((o) => o.kind === 'image')!;
		expect(img0.image).toEqual({ width: 1, height: 1 });

		// Replace image on page 0 only, plus insert text, change color, insert image.
		const step1 = applyPdfEdits(
			pdfium,
			raw,
			0,
			info0,
			[
				{ kind: 'replace-image', object: img0.index, expect: expectOf(img0), raster: makeRaster(16, 16, [0, 120, 240]), fit: 'contain' },
				{ kind: 'set-color', object: hello.index, expect: expectOf(hello), color: [200, 40, 20] },
				{ kind: 'insert-text', origin: { x: 80, y: 200 }, fontSize: 16, color: [10, 20, 30], text: '新增文字' },
				{ kind: 'insert-image', rect: { left: 300, bottom: 400, right: 380, top: 480 }, raster: makeRaster(8, 8, [10, 200, 10]), fit: 'contain', index: null },
			],
			{ bytes: cjkFont, subsetter },
		);

		// Page 1's shared image must remain untouched (1x1), while page 0 has 16x16 + 8x8.
		const after0 = inspectPdfPage(pdfium, step1.bytes, 0);
		const after1 = inspectPdfPage(pdfium, step1.bytes, 1);
		expect(after1.objects.find((o) => o.kind === 'image')?.image).toEqual({ width: 1, height: 1 });
		expect(after0.objects.filter((o) => o.kind === 'image').map((o) => o.image)).toEqual([
			{ width: 16, height: 16 },
			{ width: 8, height: 8 },
		]);
		expect(after0.objects.find((o) => o.text === 'HELLO')?.fill).toEqual([200, 40, 20, 255]);
		expect(after0.objects.some((o) => o.text === '新增文字')).toBe(true);

		// Scale & rotate image, resize text, and delete inserted text.
		const addedText = after0.objects.find((o) => o.text === '新增文字')!;
		const helloAfter = after0.objects.find((o) => o.text === 'HELLO')!;
		const imgAfter = after0.objects.find((o) => o.kind === 'image' && o.image?.width === 16)!;
		const step2 = applyPdfEdits(
			pdfium,
			step1.bytes,
			0,
			after0,
			[
				{ kind: 'set-text-size', object: helloAfter.index, expect: expectOf(helloAfter), fontSize: 24 },
				{ kind: 'delete-object', object: addedText.index, expect: expectOf(addedText) },
				{ kind: 'scale-image', object: imgAfter.index, expect: expectOf(imgAfter), factor: 0.5 },
			],
			{ bytes: cjkFont, subsetter },
		);
		const after2 = inspectPdfPage(pdfium, step2.bytes, 0);
		expect(after2.objects.find((o) => o.text === 'HELLO')?.fontSize).toBeCloseTo(24, 1);
		expect(after2.objects.some((o) => o.text === '新增文字')).toBe(false);
		const scaledImg = after2.objects.find((o) => o.kind === 'image' && o.image?.width === 16)!;
		expect(scaledImg.bounds.right - scaledImg.bounds.left).toBeCloseTo(50, 1);

		const step3 = applyPdfEdits(
			pdfium,
			step2.bytes,
			0,
			after2,
			[{ kind: 'rotate-image', object: scaledImg.index, expect: expectOf(scaledImg), degrees: 90 }],
			{ bytes: cjkFont, subsetter },
		);
		const after3 = inspectPdfPage(pdfium, step3.bytes, 0);
		const rotatedImg = after3.objects.find((o) => o.kind === 'image' && o.image?.width === 16)!;
		expect(Math.abs(rotatedImg.matrix[1])).toBeCloseTo(50, 1);
	});
});
