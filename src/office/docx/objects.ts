/**
 * What the paragraphs of a document hold besides text: its pictures and its
 * charts, each by the paragraph it is in and in its order there. The editor
 * names a paragraph by the id it saves with, which is the id it is read by
 * here. Every paragraph that has an id is listed, most with nothing, so that
 * a paragraph the editor made since the document was loaded can be told from
 * one that was read.
 */
import { NS, elementsIn, type DocxPackage, type XmlElement } from './package';
import { storyPartsOf } from './images';

export type ObjectKind = 'image' | 'chart';

const CHART = 'http://schemas.openxmlformats.org/drawingml/2006/chart';

/**
 * Which of a paragraph's objects the caret names, counted from 0: the one
 * that is selected; otherwise the one the caret stands right after;
 * otherwise the only one of the paragraph. -1 when it names none, or when
 * the paragraph has no such object.
 */
export function objectIndex(info: { before: string; selectedText: string }, count: number): number {
	if (count === 0) return -1;
	const before = info.before.split('\uFFFC').length - 1;
	const index = info.selectedText.includes('\uFFFC') ? before : before > 0 ? before - 1 : count === 1 ? 0 : -1;
	return index >= 0 && index < count ? index : -1;
}

/** The pictures and charts of each paragraph of every part that holds text, by the paragraph's id; a paragraph that holds none is listed with nothing. */
export function objectsInPackage(pkg: DocxPackage): Map<string, ObjectKind[]> {
	const out = new Map<string, ObjectKind[]>();
	for (const part of storyPartsOf(pkg)) {
		const doc = pkg.xml(part);
		if (!doc) continue;
		for (const paragraph of elementsIn(doc, NS.w, 'p')) {
			const id = paragraph.getAttributeNS(NS.w14, 'paraId');
			if (id) out.set(id, []);
		}
		for (const drawing of elementsIn(doc, NS.w, 'drawing')) {
			// A chart is a chart; a drawing with a picture in it is a picture; any other drawing is not touched here.
			const kind: ObjectKind | null = elementsIn(drawing, CHART, 'chart').length > 0 ? 'chart' : elementsIn(drawing, NS.a, 'blip').length > 0 ? 'image' : null;
			if (!kind) continue;
			let paragraph: XmlElement | null = drawing;
			while (paragraph && paragraph.localName !== 'p') paragraph = paragraph.parentNode as XmlElement | null;
			const id = paragraph?.getAttributeNS(NS.w14, 'paraId');
			if (!id) continue;
			out.set(id, [...(out.get(id) ?? []), kind]);
		}
	}
	return out;
}
