import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { AppError } from '../../src/core/contracts';
import { DocxPackage, NS, childIn, elementsIn, type XmlElement } from '../../src/office/docx/package';
import { ensureParagraphIds } from '../../src/office/docx/normalize';
import { paragraphById } from '../../src/office/docx/paragraphs';
import { imageFormat, imageSize, insertPicture, picturesIn, proportionate, removePicture, replacePicture, resizePicture, unusedDrawingId } from '../../src/office/docx/images';
import { marginsOf, paperOf, sectionOf, sectionsOf, textAreaOf } from '../../src/office/docx/sections';

const sample = (): Uint8Array => new Uint8Array(readFileSync(join(import.meta.dirname, '../fixtures/source/项目.docx')));

/** A PNG header and nothing else: enough to know the format and the size. */
const png = (width: number, height: number): Uint8Array => {
	const bytes = Uint8Array.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13, 0x49, 0x48, 0x44, 0x52, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]);
	new DataView(bytes.buffer).setUint32(16, width);
	new DataView(bytes.buffer).setUint32(20, height);
	return bytes;
};
/** A JPEG that begins with a JFIF segment and a frame header, which is where its size is. */
const jpeg = (width: number, height: number): Uint8Array => Uint8Array.from([0xff, 0xd8, 0xff, 0xe0, 0x00, 0x10, 0x4a, 0x46, 0x49, 0x46, 0x00, 1, 1, 0, 0, 1, 0, 1, 0, 0, 0xff, 0xdb, 0x00, 0x43, ...new Uint8Array(65), 0xff, 0xc0, 0x00, 0x11, 8, height >> 8, height & 0xff, width >> 8, width & 0xff, 3, 1, 0x11, 0, 2, 0x11, 1, 3, 0x11, 1]);

async function opened(): Promise<DocxPackage> {
	const pkg = await DocxPackage.open(sample());
	ensureParagraphIds(pkg);
	return pkg;
}

/** An empty paragraph at the end of the first section, before the section break. */
async function withEmptyParagraph(): Promise<{ pkg: DocxPackage; paragraph: XmlElement }> {
	const pkg = await opened();
	const doc = pkg.xml('word/document.xml')!;
	const body = childIn(doc.documentElement, NS.w, 'body')!;
	const paragraph = doc.createElementNS(NS.w, 'w:p');
	body.insertBefore(paragraph, body.firstChild);
	return { pkg, paragraph };
}

const mediaParts = (pkg: DocxPackage): string[] => [...pkg.parts.keys()].filter((one) => one.startsWith('word/media/'));
const imageRelationships = (pkg: DocxPackage): Array<{ id: string; target: string }> => pkg.relationshipsOfType('word/document.xml', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image');

describe('pictures: format and size from the bytes, and the parts and relationships they are kept in (W03)', () => {
	it('knows a format by what its bytes begin with, and its size from where the format keeps it', () => {
		expect(imageFormat(png(640, 480))).toEqual({ format: 'png', extension: 'png', contentType: 'image/png' });
		expect(imageSize(png(640, 480))).toEqual({ width: 640, height: 480 });
		expect(imageFormat(jpeg(320, 200))).toMatchObject({ format: 'jpeg' });
		expect(imageSize(jpeg(320, 200))).toEqual({ width: 320, height: 200 });
		const gif = Uint8Array.from([...Array.from('GIF89a', (one) => one.charCodeAt(0)), 0x20, 0x01, 0x58, 0x02, 0x00, 0x00, 0x00]);
		expect(imageSize(gif)).toEqual({ width: 0x120, height: 0x258 });
		const bmp = Uint8Array.from([...Array.from('BM', (one) => one.charCodeAt(0)), ...new Uint8Array(12), 0x28, 0, 0, 0, 0xf0, 0, 0, 0, 0x40, 0x01, 0, 0, ...new Uint8Array(28)]);
		expect(imageSize(bmp)).toEqual({ width: 240, height: 320 });
		const webp = Uint8Array.from([...Array.from('RIFF', (one) => one.charCodeAt(0)), 0x1a, 0, 0, 0, ...Array.from('WEBP', (one) => one.charCodeAt(0)), ...Array.from('VP8X', (one) => one.charCodeAt(0)), 0x0a, 0, 0, 0, 0, 0, 0, 0, 0x0f, 0, 0, 0xff, 0x03, 0]);
		expect(imageSize(webp)).toEqual({ width: 16, height: 1024 });
		// What Word does not show as a picture, or what cannot be read, is said so.
		expect(imageFormat(new TextEncoder().encode('<svg xmlns="http://www.w3.org/2000/svg"/>'))).toBeNull();
		expect(imageSize(new Uint8Array([0xff, 0xd8, 0xff, 0xd9]))).toBeNull();
	});

	it('puts a picture in an empty paragraph as a part of its own, related from the document, at the size of its pixels', async () => {
		const { pkg, paragraph } = await withEmptyParagraph();
		const bytes = png(120, 60);
		const picture = insertPicture(pkg, { part: 'word/document.xml', paragraph, bytes, name: '示意图' });
		expect(mediaParts(pkg)).toEqual(['word/media/image1.png', 'word/media/image2.png']);
		expect(pkg.bytesOf('word/media/image2.png')).toEqual(bytes);
		expect(imageRelationships(pkg).map((one) => one.target)).toEqual(['media/image1.png', 'media/image2.png']);
		expect(pkg.text('[Content_Types].xml')).toContain('Extension="png"');
		// An id no drawing had, the name, the size at 96 pixels to the inch, and the relationship in the picture itself.
		expect(unusedDrawingId(await opened())).toBe(2);
		expect(picture.docPrId).toBe('2');
		expect([picture.widthEmu, picture.heightEmu]).toEqual([120 * 9525, 60 * 9525]);
		const properties = elementsIn(picture.drawing, NS.wp, 'docPr')[0]!;
		expect([properties.getAttribute('name'), properties.getAttribute('descr')]).toEqual(['示意图', '示意图']);
		expect(elementsIn(picture.drawing, NS.a, 'blip')[0]!.getAttributeNS(NS.r, 'embed')).toBe(imageRelationships(pkg)[1]!.id);
		expect(elementsIn(picture.drawing, NS.a, 'ext')[0]!.getAttribute('cx')).toBe(String(120 * 9525));
		// The paragraph is the one it was put in, and the drawing is inside a run inside it.
		expect(picture.paragraph).toBe(paragraph);
		expect((picture.drawing.parentNode as XmlElement).localName).toBe('r');
		// Everything the drawing names is declared where the drawing is, so the part parses as it is.
		expect(pkg.xml('word/document.xml')).not.toBeNull();
	});

	it('puts a picture in a paragraph of its own after one with text, and keeps a large one inside the page', async () => {
		const pkg = await opened();
		const doc = pkg.xml('word/document.xml')!;
		const title = paragraphById(pkg, '40000000')!.element;
		const count = elementsIn(doc, NS.w, 'p').length;
		const picture = insertPicture(pkg, { part: 'word/document.xml', paragraph: title, bytes: png(2000, 1000), name: '大图' });
		expect(elementsIn(doc, NS.w, 'p').length).toBe(count + 1);
		expect(picture.paragraph.previousSibling).toBe(title);
		// The first section is portrait A4 with inch margins: the picture is as wide as the text, half as high.
		const room = textAreaOf(sectionOf(doc, picture.paragraph));
		expect([room.width, room.height]).toEqual([11906 - 2880, 16838 - 2880]);
		expect(Math.round((picture.widthEmu / 914400) * 1440)).toBe(room.width);
		expect(picture.heightEmu).toBe(Math.round(picture.widthEmu / 2));
		// In the landscape section the room is wider.
		const second = elementsIn(doc, NS.w, 'p').find((one) => one.textContent === '第二节：横向纸')!;
		const wide = insertPicture(pkg, { part: 'word/document.xml', paragraph: second, bytes: png(2000, 1000), name: '横向里的图' });
		expect(Math.round((wide.widthEmu / 914400) * 1440)).toBe(16838 - 2880);
		expect(sectionsOf(doc)).toHaveLength(2);
		expect(paperOf(sectionOf(doc, wide.paragraph)).landscape).toBe(true);
		expect(marginsOf(sectionOf(doc, wide.paragraph)).left).toBe(1440);
	});

	it('refuses what is no picture Word shows, or whose size cannot be read', async () => {
		const { pkg, paragraph } = await withEmptyParagraph();
		expect(() => insertPicture(pkg, { part: 'word/document.xml', paragraph, bytes: new TextEncoder().encode('不是图片'), name: 'x' })).toThrow(AppError);
		expect(mediaParts(pkg)).toEqual(['word/media/image1.png']);
	});

	it('replaces what a picture shows in place when nothing else shows the old bytes, and by a part of its own otherwise', async () => {
		const { pkg, paragraph } = await withEmptyParagraph();
		const picture = insertPicture(pkg, { part: 'word/document.xml', paragraph, bytes: png(120, 60), name: '旧图' });
		// The same format, shown once: the bytes change under the same name and relationship.
		replacePicture(pkg, picture, 'word/document.xml', png(120, 120), '新图');
		expect(mediaParts(pkg)).toEqual(['word/media/image1.png', 'word/media/image2.png']);
		expect([...pkg.bytesOf('word/media/image2.png')!].slice(16, 24)).toEqual([...png(120, 120).slice(16, 24)]);
		expect(imageRelationships(pkg)).toHaveLength(2);
		// The width stays; the height follows the new proportions.
		expect([picture.widthEmu, picture.heightEmu]).toEqual([120 * 9525, 120 * 9525]);
		expect(elementsIn(picture.drawing, NS.wp, 'docPr')[0]!.getAttribute('name')).toBe('新图');
		// Another format: a part of its own, and the old one goes because nothing shows it.
		replacePicture(pkg, picture, 'word/document.xml', jpeg(300, 100), '照片');
		expect(mediaParts(pkg)).toEqual(['word/media/image1.png', 'word/media/image3.jpeg']);
		expect(pkg.text('[Content_Types].xml')).toContain('Extension="jpeg"');
		expect(imageRelationships(pkg).map((one) => one.target)).toEqual(['media/image1.png', 'media/image3.jpeg']);
		expect(picture.relationship).toBe(imageRelationships(pkg)[1]!.id);
		// Shown in two places, the old bytes stay for the other place.
		const doc = pkg.xml('word/document.xml')!;
		const other = doc.createElementNS(NS.w, 'p');
		other.appendChild(picture.run.cloneNode(true));
		paragraph.parentNode?.insertBefore(other, paragraph.nextSibling);
		replacePicture(pkg, picture, 'word/document.xml', png(10, 10), '换掉一处');
		expect(mediaParts(pkg)).toEqual(['word/media/image1.png', 'word/media/image3.jpeg', 'word/media/image2.png']);
		expect(picturesIn(pkg, 'word/document.xml').map((one) => one.target)).toEqual(['word/media/image2.png', 'word/media/image3.jpeg', 'word/media/image1.png']);
	});

	it('takes a picture out with its bytes when nothing else shows them, and leaves the bytes for a place that does', async () => {
		const { pkg, paragraph } = await withEmptyParagraph();
		const picture = insertPicture(pkg, { part: 'word/document.xml', paragraph, bytes: png(120, 60), name: '图' });
		const doc = pkg.xml('word/document.xml')!;
		const other = doc.createElementNS(NS.w, 'p');
		other.appendChild(picture.run.cloneNode(true));
		paragraph.parentNode?.insertBefore(other, paragraph.nextSibling);
		expect(removePicture(pkg, picture)).toEqual({ mediaRemoved: false });
		expect(mediaParts(pkg)).toHaveLength(2);
		expect(elementsIn(paragraph, NS.w, 'drawing')).toHaveLength(0);
		const second = picturesIn(pkg, 'word/document.xml').find((one) => one.docPrId === picture.docPrId)!;
		expect(removePicture(pkg, second)).toEqual({ mediaRemoved: true });
		expect(mediaParts(pkg)).toEqual(['word/media/image1.png']);
		expect(imageRelationships(pkg).map((one) => one.target)).toEqual(['media/image1.png']);
	});

	it('resizes a picture with its proportions kept, in the document’s unit', async () => {
		const { pkg, paragraph } = await withEmptyParagraph();
		const picture = insertPicture(pkg, { part: 'word/document.xml', paragraph, bytes: png(400, 300), name: '图' });
		expect(proportionate(picture, { widthEmu: 914400 })).toEqual({ widthEmu: 914400, heightEmu: Math.round((914400 * 300) / 400) });
		resizePicture(picture, 1828800, 914400);
		expect(elementsIn(picture.drawing, NS.wp, 'extent')[0]!.getAttribute('cx')).toBe('1828800');
		expect(elementsIn(picture.drawing, NS.a, 'ext')[0]!.getAttribute('cy')).toBe('914400');
	});
});
