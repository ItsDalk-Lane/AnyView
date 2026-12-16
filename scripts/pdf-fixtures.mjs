// Builds the synthetic PDF samples with real structure: three pages with an
// independent text object, a PNG, a rotated page, form fields, an annotation
// and bookmarks, plus encrypted / restricted / signed / corrupted / scanned
// boundary copies. Passwords are artificial test values only.
import { mkdir, readFile, writeFile } from 'node:fs/promises';
import { createHash } from 'node:crypto';
import { deflateSync, zstdDecompressSync } from 'node:zlib';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { PDFDocument, PDFName, PDFHexString, PDFNumber, StandardFonts, degrees, rgb } from '@cantoo/pdf-lib';
import fontkit from '@cantoo/fontkit';

const root = new URL('../tests/fixtures/source/', import.meta.url).pathname;
/** Artificial values for the encrypted boundary samples. Never real secrets. */
export const TEST_PASSWORD = 'anyview-test';
export const TEST_OWNER_PASSWORD = 'anyview-owner';
export const A4 = [595.28, 841.89];

/** Registers the font parser on each new document before embedding. */
async function createDocument() {
	const doc = await PDFDocument.create();
	doc.registerFontkit(fontkit);
	return doc;
}

/** Minimal PNG writer: 8-bit RGB, no interlace. */
export function encodePng(width, height, pixel) {
	const crcTable = new Int32Array(256).map((_, n) => {
		let c = n;
		for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
		return c;
	});
	const crc32 = (buffer) => {
		let c = -1;
		for (const byte of buffer) c = crcTable[(c ^ byte) & 0xff] ^ (c >>> 8);
		return (c ^ -1) >>> 0;
	};
	const chunk = (type, data) => {
		const length = Buffer.alloc(4);
		length.writeUInt32BE(data.length);
		const body = Buffer.concat([Buffer.from(type, 'ascii'), data]);
		const crc = Buffer.alloc(4);
		crc.writeUInt32BE(crc32(body));
		return Buffer.concat([length, body, crc]);
	};
	const raw = Buffer.alloc((width * 3 + 1) * height);
	for (let y = 0; y < height; y++) {
		raw[y * (width * 3 + 1)] = 0;
		for (let x = 0; x < width; x++) {
			const [r, g, b] = pixel(x, y);
			const at = y * (width * 3 + 1) + 1 + x * 3;
			raw[at] = r;
			raw[at + 1] = g;
			raw[at + 2] = b;
		}
	}
	const header = Buffer.alloc(13);
	header.writeUInt32BE(width, 0);
	header.writeUInt32BE(height, 4);
	header[8] = 8;
	header[9] = 2;
	return Buffer.concat([
		Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
		chunk('IHDR', header),
		chunk('IDAT', deflateSync(raw)),
		chunk('IEND', Buffer.alloc(0)),
	]);
}

async function cjkFontBytes() {
	const packed = await readFile(new URL('../node_modules/@betteroffice/fonts-cjk/assets/NotoSansSC-Regular.otf.zst', import.meta.url));
	return new Uint8Array(zstdDecompressSync(packed));
}

function addNote(context, page, { x, y, contents, author }) {
	const height = page.getHeight();
	const annotation = context.obj({
		Type: 'Annot',
		Subtype: 'Text',
		Rect: [x, height - y - 24, x + 24, height - y],
		Contents: PDFHexString.fromText(contents),
		T: PDFHexString.fromText(author),
		F: 4,
	});
	page.node.addAnnot(context.register(annotation));
}

function addOutline(context, doc, items) {
	const outline = context.obj({});
	doc.catalog.set(PDFName.of('Outlines'), outline);
	const refs = items.map((item) => {
		const page = item.getPage();
		return context.register(context.obj({
			Title: PDFHexString.fromText(item.title),
			Parent: outline,
			Dest: [page.ref, 'XYZ', PDFNumber.of(0), PDFNumber.of(page.getHeight()), PDFNumber.of(0)],
		}));
	});
	outline.set(PDFName.of('Type'), PDFName.of('Outlines'));
	outline.set(PDFName.of('First'), refs[0]);
	outline.set(PDFName.of('Last'), refs[refs.length - 1]);
	outline.set(PDFName.of('Count'), PDFNumber.of(refs.length));
	refs.forEach((ref, index) => {
		const node = context.lookup(ref);
		if (index > 0) node.set(PDFName.of('Prev'), refs[index - 1]);
		if (index < refs.length - 1) node.set(PDFName.of('Next'), refs[index + 1]);
	});
}

async function buildContract() {
	const doc = await createDocument();
	doc.setTitle('合成合同（AnyView 测试样本）');
	doc.setAuthor('AnyView 样本生成器');
	const cjk = await doc.embedFont(await cjkFontBytes(), { subset: true });
	const latin = await doc.embedFont(StandardFonts.Helvetica);
	const latinBold = await doc.embedFont(StandardFonts.HelveticaBold);

	const first = doc.addPage(A4);
	first.drawText('合成合同', { x: 72, y: 760, size: 28, font: cjk });
	first.drawText('本文件仅用于自动化测试，内容为虚构。', { x: 72, y: 726, size: 12, font: cjk });
	// The single independent text object that the text-editing path rewrites.
	first.drawText('ABC', { x: 100, y: 600, size: 24, font: latinBold, color: rgb(0.1, 0.2, 0.6) });
	const png = encodePng(96, 64, (x, y) => {
		const frame = x < 6 || y < 6 || x >= 90 || y >= 58;
		const diagonal = Math.abs(x - 1.5 * y) < 6;
		return frame ? [20, 20, 20] : diagonal ? [230, 190, 40] : [40, 110, 200];
	});
	const image = await doc.embedPng(png);
	first.drawImage(image, { x: 300, y: 480, width: 192, height: 128 });
	first.drawText('第一页：文本与图片', { x: 72, y: 120, size: 12, font: cjk });

	const second = doc.addPage(A4);
	second.setRotation(degrees(90));
	second.drawText('第二页（页面旋转 90°）', { x: 72, y: 740, size: 22, font: cjk });
	second.drawText('ROTATED', { x: 120, y: 560, size: 20, font: latin, color: rgb(0.7, 0.1, 0.1) });
	second.drawText('付款条款：签署后三十日内支付。', { x: 72, y: 500, size: 14, font: cjk });

	const third = doc.addPage(A4);
	third.drawText('第三页：表单与批注', { x: 72, y: 780, size: 22, font: cjk });
	third.drawText('客户姓名', { x: 72, y: 700, size: 12, font: cjk });
	third.drawText('同意条款', { x: 72, y: 640, size: 12, font: cjk });
	third.drawText('方案', { x: 72, y: 580, size: 12, font: cjk });
	third.drawText('备注', { x: 72, y: 520, size: 12, font: cjk });
	const form = doc.getForm();
	const customer = form.createTextField('customer.name');
	customer.setText('李明');
	customer.addToPage(third, { x: 160, y: 686, width: 220, height: 28 });
	const agree = form.createCheckBox('agree');
	agree.addToPage(third, { x: 160, y: 626, width: 22, height: 22 });
	const plan = form.createDropdown('plan');
	plan.addOptions(['甲', '乙', '丙']);
	plan.select('甲');
	plan.addToPage(third, { x: 160, y: 566, width: 160, height: 28 });
	const notes = form.createTextField('notes');
	notes.enableMultiline();
	notes.addToPage(third, { x: 160, y: 400, width: 300, height: 100 });
	form.updateFieldAppearances();
	addNote(doc.context, third, { x: 470, y: 96, contents: '请核对付款金额。', author: '审阅人' });
	addOutline(doc.context, doc, [
		{ title: '封面', getPage: () => first },
		{ title: '付款条款', getPage: () => second },
		{ title: '签署页', getPage: () => third },
	]);
	return await doc.save({ useObjectStreams: true });
}

/**
 * Adds an approval signature whose cryptographic value is a placeholder. The
 * byte range is real, so readers see and locate one signature; validation
 * must report it as unverified. Used to exercise the copy-only path.
 */
function addPlaceholderSignature(bytes) {
	const text = Buffer.from(bytes);
	const dictionary = text.indexOf('/Type /Sig');
	if (dictionary < 0) throw new Error('signature dictionary not found');
	const arrayStart = text.indexOf('[', text.indexOf('/ByteRange', dictionary));
	const arrayEnd = text.indexOf(']', arrayStart);
	const contentsStart = text.indexOf('/Contents <', arrayEnd) + '/Contents <'.length;
	const contentsEnd = text.indexOf('>', contentsStart);
	const range = `[ 0 ${contentsStart} ${contentsEnd + 1} ${text.length - contentsEnd - 1} ]`;
	if (range.length > arrayEnd - arrayStart - 1) throw new Error('byte range placeholder too small');
	const padded = range.padEnd(arrayEnd - arrayStart - 1, ' ');
	return Buffer.concat([
		text.subarray(0, arrayStart + 1),
		Buffer.from(padded),
		text.subarray(arrayEnd),
	]);
}

async function buildSigned() {
	const doc = await PDFDocument.load(await buildContract());
	const context = doc.context;
	const catalog = doc.catalog;
	const acroForm = catalog.has(PDFName.of('AcroForm'))
		? context.lookup(catalog.get(PDFName.of('AcroForm')))
		: context.obj({});
	catalog.set(PDFName.of('AcroForm'), acroForm);
	acroForm.set(PDFName.of('SigFlags'), PDFNumber.of(3));
	const height = A4[1];
	const widget = context.obj({
		Type: 'Annot',
		Subtype: 'Widget',
		FT: 'Sig',
		T: PDFHexString.fromText('Signature1'),
		F: 4,
		Rect: [72, height - 220, 292, height - 160],
		// The byte range spans everything but the placeholder /Contents; the
		// numbers are patched after saving so they match the real offsets.
		V: context.obj({
			Type: 'Sig',
			Filter: 'Adobe.PPKLite',
			SubFilter: 'adbe.pkcs7.detached',
			ByteRange: [0, PDFName.of('PLACEHOLDER'), PDFName.of('PLACEHOLDER'), PDFName.of('PLACEHOLDER')],
			Contents: PDFHexString.of('0'.repeat(8192)),
		}),
	});
	const widgetRef = context.register(widget);
	const page = doc.getPage(2);
	widget.set(PDFName.of('P'), page.ref);
	page.node.addAnnot(widgetRef);
	const existing = acroForm.get(PDFName.of('Fields'));
	acroForm.set(PDFName.of('Fields'), context.obj([widgetRef, ...(existing ? existing.asArray() : [])]));
	return addPlaceholderSignature(await doc.save({ useObjectStreams: false }));
}

async function buildScanned() {
	// A page that is only a picture: no text object exists to edit.
	const doc = await PDFDocument.create();
	const page = doc.addPage(A4);
	const image = await doc.embedPng(encodePng(400, 560, (x, y) => {
		const line = y % 40 < 3 && x > 40 && x < 360;
		const glyph = y > 100 && y < 160 && x > 60 && x < 90;
		return glyph || line ? [40, 40, 40] : [250, 248, 240];
	}));
	page.drawImage(image, { x: 40, y: 100, width: 480, height: 672 });
	return await doc.save();
}

async function buildClipped() {
	// One text object inside a clipping path and one outside it: an editor
	// must tell them apart before rewriting page content.
	const doc = await createDocument();
	const page = doc.addPage([600, 800]);
	const latin = await doc.embedFont(StandardFonts.Helvetica);
	page.drawText('PLAIN', { x: 100, y: 400, size: 24, font: latin });
	const resources = page.node.Resources();
	const fontDict = resources.get(PDFName.of('Font'));
	const fontName = fontDict ? fontDict.keys().map(String)[0] : '/F1';
	const clip = doc.context.register(doc.context.stream(
		`q\n100 500 m 260 500 l 180 600 l h W n\nBT ${fontName} 24 Tf 110 520 Td (CLIPPED) Tj ET\nQ\n`, {}));
	page.node.addContentStream(clip);
	return await doc.save();
}

// The samples are written only when the script is invoked directly, so tests
// can import its constants and its PNG encoder without rewriting them.
async function main() {
await mkdir(join(root, '边界'), { recursive: true });
const contract = await buildContract();
await writeFile(join(root, '合同.pdf'), contract);

await writeFile(join(root, '边界/裁剪.pdf'), await buildClipped());

// Locked until the user types the artificial test password.
const locked = await PDFDocument.load(contract);
locked.encrypt({ userPassword: TEST_PASSWORD, ownerPassword: TEST_OWNER_PASSWORD });
await writeFile(join(root, '边界/加密.pdf'), await locked.save());

// Opens without a password but forbids changes and form filling for the
// reader; the owner password lifts the restriction.
const restricted = await PDFDocument.load(contract);
restricted.encrypt({
	userPassword: '',
	ownerPassword: TEST_OWNER_PASSWORD,
	permissions: { printing: 'highResolution', copying: true },
});
await writeFile(join(root, '边界/受限.pdf'), await restricted.save());

await writeFile(join(root, '边界/签名.pdf'), await buildSigned());
await writeFile(join(root, '边界/扫描页.pdf'), await buildScanned());
// A truncated copy: the engine must refuse it without touching the original.
await writeFile(join(root, '边界/损坏.pdf'), contract.subarray(0, Math.floor(contract.length * 0.6)));
// Not a PDF at all.
await writeFile(join(root, '边界/伪装.pdf'), 'This is not a PDF file.\n');

const record = {};
for (const name of ['合同.pdf', '边界/加密.pdf', '边界/受限.pdf', '边界/签名.pdf', '边界/扫描页.pdf', '边界/裁剪.pdf', '边界/损坏.pdf', '边界/伪装.pdf']) {
	record[name] = createHash('sha256').update(await readFile(join(root, name))).digest('hex');
}
await writeFile(join(root, '边界/pdf-hashes.json'), `${JSON.stringify(record, null, 2)}\n`);
console.log(`pdf fixtures written to ${root}`, Object.keys(record));
}

if (process.argv[1] && pathToFileURL(process.argv[1]).href === import.meta.url) await main();
