/**
 * Pictures as the plugin's own operations put them in a document and take
 * them out: the engine moves, wraps and turns a picture that is in one, but
 * it asks the system for a file where the plugin has a vault, and it leaves
 * a picture's bytes where they are. Every picture is a part of its own with a
 * relationship from the part that shows it; sizes are in the document's
 * unit, 914400 to the inch.
 */
import { AppError } from '../../core/contracts';
import { CONTENT_TYPE, EMU_PER_INCH, NS, REL, elementsIn, isXmlPart, parseXml, relativePart, relationshipsTo, rootOf, unusedNumber, usesOf, type DocxPackage, type XmlElement } from './package';
import { sectionOf, textAreaOf } from './sections';

/** A picture format Word shows, with the extension and the content type its part has. */
export type ImageFormat = { format: 'png' | 'jpeg' | 'gif' | 'bmp' | 'webp'; extension: string; contentType: string };

const startsWith = (bytes: Uint8Array, signature: number[]): boolean => signature.every((one, index) => bytes[index] === one);
const ascii = (text: string): number[] => Array.from(text, (one) => one.charCodeAt(0));
const u16 = (bytes: Uint8Array, at: number, little = false): number => (little ? (bytes[at]! | (bytes[at + 1]! << 8)) : ((bytes[at]! << 8) | bytes[at + 1]!)) & 0xffff;
const u32 = (bytes: Uint8Array, at: number, little = false): number => (little ? (bytes[at]! | (bytes[at + 1]! << 8) | (bytes[at + 2]! << 16) | (bytes[at + 3]! << 24)) : ((bytes[at]! << 24) | (bytes[at + 1]! << 16) | (bytes[at + 2]! << 8) | bytes[at + 3]!)) >>> 0;

/** What format an image's bytes are in, by what they begin with; null for a format Word does not show as a picture. */
export function imageFormat(bytes: Uint8Array): ImageFormat | null {
	if (startsWith(bytes, [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a])) return { format: 'png', extension: 'png', contentType: CONTENT_TYPE.png };
	if (startsWith(bytes, [0xff, 0xd8, 0xff])) return { format: 'jpeg', extension: 'jpeg', contentType: CONTENT_TYPE.jpeg };
	if (startsWith(bytes, ascii('GIF87a')) || startsWith(bytes, ascii('GIF89a'))) return { format: 'gif', extension: 'gif', contentType: CONTENT_TYPE.gif };
	if (startsWith(bytes, ascii('BM')) && bytes.length > 26) return { format: 'bmp', extension: 'bmp', contentType: CONTENT_TYPE.bmp };
	if (startsWith(bytes, ascii('RIFF')) && startsWith(bytes.subarray(8), ascii('WEBP'))) return { format: 'webp', extension: 'webp', contentType: CONTENT_TYPE.webp };
	return null;
}

/** The size of an image in pixels, read from its bytes; null when it cannot be read. */
export function imageSize(bytes: Uint8Array): { width: number; height: number } | null {
	const format = imageFormat(bytes);
	if (!format) return null;
	switch (format.format) {
		case 'png':
			return { width: u32(bytes, 16), height: u32(bytes, 20) };
		case 'gif':
			return { width: u16(bytes, 6, true), height: u16(bytes, 8, true) };
		case 'bmp':
			return { width: Math.abs(u32(bytes, 18, true)), height: Math.abs(u32(bytes, 22, true)) };
		case 'webp': {
			const kind = String.fromCharCode(...bytes.subarray(12, 16));
			if (kind === 'VP8X') return { width: 1 + (bytes[24]! | (bytes[25]! << 8) | (bytes[26]! << 16)), height: 1 + (bytes[27]! | (bytes[28]! << 8) | (bytes[29]! << 16)) };
			if (kind === 'VP8L') {
				const bits = bytes[21]! | (bytes[22]! << 8) | (bytes[23]! << 16) | (bytes[24]! << 24);
				return { width: 1 + (bits & 0x3fff), height: 1 + ((bits >>> 14) & 0x3fff) };
			}
			if (kind === 'VP8 ') return { width: u16(bytes, 26) & 0x3fff, height: u16(bytes, 28) & 0x3fff };
			return null;
		}
		case 'jpeg': {
			// Segments follow one another, each with its length; the ones that start a frame carry the size.
			let at = 2;
			while (at + 9 < bytes.length) {
				if (bytes[at] !== 0xff) return null;
				const marker = bytes[at + 1]!;
				if (marker === 0xd8 || marker === 0x01 || (marker >= 0xd0 && marker <= 0xd7)) {
					at += 2;
					continue;
				}
				const length = u16(bytes, at + 2);
				if (marker >= 0xc0 && marker <= 0xcf && marker !== 0xc4 && marker !== 0xc8 && marker !== 0xcc) return { height: u16(bytes, at + 5), width: u16(bytes, at + 7) };
				at += 2 + length;
			}
			return null;
		}
	}
}

/** Pixels at the 96 to the inch Word measures a picture by. */
const EMU_PER_PX = EMU_PER_INCH / 96;

/** A size in pixels as a size in the document's unit, kept in proportion and no larger than the room there is. */
export function fittedSize(size: { width: number; height: number }, room: { width: number; height: number } | null): { widthEmu: number; heightEmu: number } {
	let widthEmu = Math.max(1, Math.round(size.width * EMU_PER_PX));
	let heightEmu = Math.max(1, Math.round(size.height * EMU_PER_PX));
	if (room) {
		const roomWidth = Math.round((room.width / 1440) * EMU_PER_INCH);
		const roomHeight = Math.round((room.height / 1440) * EMU_PER_INCH);
		const scale = Math.min(1, roomWidth / widthEmu, roomHeight / heightEmu);
		widthEmu = Math.max(1, Math.round(widthEmu * scale));
		heightEmu = Math.max(1, Math.round(heightEmu * scale));
	}
	return { widthEmu, heightEmu };
}

/** A picture as it stands in a part: the drawing, the relationship to its bytes, and the part those bytes are. */
export type Picture = { drawing: XmlElement; run: XmlElement; paragraph: XmlElement; docPrId: string; name: string; relationship: string; target: string | null; widthEmu: number; heightEmu: number };

/** Every picture a part shows, in document order. */
export function picturesIn(pkg: DocxPackage, part: string): Picture[] {
	const doc = pkg.xml(part);
	if (!doc) return [];
	const out: Picture[] = [];
	for (const drawing of elementsIn(doc, NS.w, 'drawing')) {
		const blip = elementsIn(drawing, NS.a, 'blip')[0];
		if (!blip) continue;
		const relationship = blip.getAttributeNS(NS.r, 'embed') || blip.getAttribute('r:embed') || '';
		const extent = elementsIn(drawing, NS.wp, 'extent')[0];
		const properties = elementsIn(drawing, NS.wp, 'docPr')[0];
		let run: XmlElement | null = drawing;
		while (run && run.localName !== 'r') run = run.parentNode as XmlElement | null;
		let paragraph: XmlElement | null = run;
		while (paragraph && paragraph.localName !== 'p') paragraph = paragraph.parentNode as XmlElement | null;
		out.push({
			drawing,
			run: run ?? drawing,
			paragraph: paragraph ?? drawing,
			docPrId: properties?.getAttribute('id') ?? '',
			name: properties?.getAttribute('name') ?? '',
			relationship,
			target: relationship ? pkg.targetOf(part, relationship) : null,
			widthEmu: Number(extent?.getAttribute('cx') ?? 0),
			heightEmu: Number(extent?.getAttribute('cy') ?? 0),
		});
	}
	return out;
}

/** The parts that hold text, where a picture can be shown. */
export function storyPartsOf(pkg: DocxPackage): string[] {
	return [...pkg.parts.keys()].filter((name) => /^word\/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$/.test(name));
}

/** A drawing id no drawing of the document has. */
export function unusedDrawingId(pkg: DocxPackage): number {
	const taken = new Set<number>();
	for (const part of storyPartsOf(pkg)) {
		for (const properties of elementsIn(pkg.xml(part), NS.wp, 'docPr')) taken.add(Number(properties.getAttribute('id') ?? 0));
	}
	let id = 1;
	while (taken.has(id)) id += 1;
	return id;
}

/** A paragraph with nothing in it but its properties: a picture can go straight into it. */
function isBlank(paragraph: XmlElement): boolean {
	for (let index = 0; index < paragraph.childNodes.length; index++) {
		const child = paragraph.childNodes.item(index);
		if (child && (child.nodeType !== 1 || (child as XmlElement).localName !== 'pPr')) return false;
	}
	return true;
}

/** The drawing of a picture shown in a line of text, as Word writes it; the vocabularies are declared on it, so it goes into any part. */
function drawingXml(id: number, name: string, relationship: string, size: { widthEmu: number; heightEmu: number }): XmlElement {
	const safe = name.replace(/[<>&"]/g, '');
	const doc = parseXml(
		`<w:drawing xmlns:w="${NS.w}" xmlns:wp="${NS.wp}" xmlns:a="${NS.a}" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:r="${NS.r}">` +
			`<wp:inline distT="0" distB="0" distL="0" distR="0">` +
			`<wp:extent cx="${size.widthEmu}" cy="${size.heightEmu}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>` +
			`<wp:docPr id="${id}" name="${safe}" descr="${safe}"/>` +
			`<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>` +
			`<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
			`<pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="${safe}"/><pic:cNvPicPr/></pic:nvPicPr>` +
			`<pic:blipFill><a:blip r:embed="${relationship}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
			`<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${size.widthEmu}" cy="${size.heightEmu}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` +
			`</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>`,
		'picture',
	);
	return rootOf(doc);
}

/** A media part name with a number no media part has, whatever its format: `word/media/image3.jpeg` after `image1.png` and `image2.gif`. */
function unusedMediaName(pkg: DocxPackage, extension: string): string {
	const taken = new Set<number>();
	for (const name of pkg.parts.keys()) {
		const match = name.match(/^word\/media\/image(\d+)\./i);
		if (match) taken.add(Number(match[1]));
	}
	return `word/media/image${unusedNumber(taken)}.${extension}`;
}

/** Puts the bytes of a picture in the package as a part of their own, and relates the part that shows it to them. */
function addMedia(pkg: DocxPackage, part: string, bytes: Uint8Array, format: ImageFormat): { name: string; relationship: string } {
	const name = unusedMediaName(pkg, format.extension);
	pkg.add(name, bytes);
	pkg.declareContentType({ extension: format.extension, contentType: format.contentType });
	return { name, relationship: pkg.addRelationship(part, REL.image, relativePart(part, name)) };
}

/**
 * Puts a picture in a paragraph: in the paragraph itself when it is empty,
 * otherwise in a new paragraph after it. Its bytes become a part of their
 * own; its size is the size of its pixels at 96 to the inch, kept in
 * proportion and no wider or taller than the page has room for.
 */
export function insertPicture(pkg: DocxPackage, options: { part: string; paragraph: XmlElement; bytes: Uint8Array; name: string }): Picture {
	const format = imageFormat(options.bytes);
	if (!format) throw new AppError('unsupported', '这个文件不是 Word 能显示的图片（支持 PNG、JPEG、GIF、BMP、WebP）');
	const size = imageSize(options.bytes);
	if (!size || size.width === 0 || size.height === 0) throw new AppError('unsupported', '读不出这张图片的尺寸');
	const doc = pkg.xml(options.part);
	if (!doc) throw new AppError('unsupported', '文档里找不到放置图片的位置');
	const room = options.part === 'word/document.xml' ? textAreaOf(sectionOf(doc, options.paragraph)) : null;
	const fitted = fittedSize(size, room);
	const media = addMedia(pkg, options.part, options.bytes, format);
	const drawing = doc.importNode(drawingXml(unusedDrawingId(pkg), options.name, media.relationship, fitted), true);
	const run = doc.createElementNS(NS.w, 'w:r');
	run.appendChild(drawing);
	let paragraph = options.paragraph;
	if (!isBlank(paragraph)) {
		const added = doc.createElementNS(NS.w, 'w:p');
		options.paragraph.parentNode?.insertBefore(added, options.paragraph.nextSibling);
		paragraph = added;
	}
	paragraph.appendChild(run);
	return picturesIn(pkg, options.part).find((one) => one.drawing === drawing)!;
}

/** Takes the bytes of a picture away with every relationship to them, once nothing shows them. */
function discardMedia(pkg: DocxPackage, target: string): boolean {
	if (pkg.has(target) === false || usesOf(pkg, target) > 0) return false;
	for (const part of pkg.parts.keys()) {
		if (!isXmlPart(part)) continue;
		for (const id of relationshipsTo(pkg, part, target)) pkg.removeRelationship(part, id);
	}
	pkg.remove(target);
	return true;
}

/**
 * Changes what a picture shows. Its bytes become the new ones when nothing
 * else shows the old ones and the format is the same; otherwise the picture
 * points at a part of its own, and the old one stays for those that show it.
 * The width stays, the height follows the new picture's proportions.
 */
export function replacePicture(pkg: DocxPackage, picture: Picture, part: string, bytes: Uint8Array, name: string): void {
	const format = imageFormat(bytes);
	if (!format) throw new AppError('unsupported', '这个文件不是 Word 能显示的图片（支持 PNG、JPEG、GIF、BMP、WebP）');
	const size = imageSize(bytes);
	if (!size || size.width === 0 || size.height === 0) throw new AppError('unsupported', '读不出这张图片的尺寸');
	const blip = elementsIn(picture.drawing, NS.a, 'blip')[0];
	if (!blip) throw new AppError('unsupported', '这张图片没有可替换的内容');
	const old = picture.target;
	const sameFile = old?.endsWith(`.${format.extension}`) ?? false;
	if (sameFile && old && usesOf(pkg, old) === 1) {
		pkg.remove(old);
		pkg.add(old, bytes);
	} else {
		const media = addMedia(pkg, part, bytes, format);
		blip.setAttributeNS(NS.r, 'r:embed', media.relationship);
		picture.relationship = media.relationship;
		picture.target = media.name;
		// The old bytes go when nothing shows them any more.
		if (old) discardMedia(pkg, old);
	}
	// The width stays as it was; the height follows the new picture's proportions, within the page.
	const room = part === 'word/document.xml' ? textAreaOf(sectionOf(pkg.xml(part), picture.paragraph)) : null;
	const fitted = fittedSize({ width: picture.widthEmu / EMU_PER_PX, height: (picture.widthEmu * size.height) / size.width / EMU_PER_PX }, room);
	resizePicture(picture, fitted.widthEmu, fitted.heightEmu);
	const properties = elementsIn(picture.drawing, NS.wp, 'docPr')[0];
	if (properties) properties.setAttribute('name', name.replace(/[<>&"]/g, ''));
}

/** Sets the size a picture is shown at, in the document's unit, in the part and in what the package reports of it. */
export function resizePicture(picture: Picture, widthEmu: number, heightEmu: number): void {
	const extent = elementsIn(picture.drawing, NS.wp, 'extent')[0];
	const shape = elementsIn(picture.drawing, NS.a, 'ext')[0];
	picture.widthEmu = Math.max(1, Math.round(widthEmu));
	picture.heightEmu = Math.max(1, Math.round(heightEmu));
	for (const element of [extent, shape]) {
		if (!element) continue;
		element.setAttribute('cx', String(picture.widthEmu));
		element.setAttribute('cy', String(picture.heightEmu));
	}
}

/**
 * Takes a picture out of its paragraph. The part its bytes are in goes with
 * it when nothing else shows them; a picture shown twice keeps its bytes for
 * the other place.
 */
export function removePicture(pkg: DocxPackage, picture: Picture): { mediaRemoved: boolean } {
	const target = picture.target;
	picture.run.parentNode?.removeChild(picture.run);
	return { mediaRemoved: target ? discardMedia(pkg, target) : false };
}

/** The size of a picture with its proportions kept: the height that goes with a width, or the width that goes with a height. */
export function proportionate(picture: Picture, ask: { widthEmu?: number; heightEmu?: number }): { widthEmu: number; heightEmu: number } {
	if (ask.widthEmu !== undefined && picture.widthEmu > 0) return { widthEmu: ask.widthEmu, heightEmu: Math.round((ask.widthEmu * picture.heightEmu) / picture.widthEmu) };
	if (ask.heightEmu !== undefined && picture.heightEmu > 0) return { widthEmu: Math.round((ask.heightEmu * picture.widthEmu) / picture.heightEmu), heightEmu: ask.heightEmu };
	return { widthEmu: ask.widthEmu ?? picture.widthEmu, heightEmu: ask.heightEmu ?? picture.heightEmu };
}
