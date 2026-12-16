import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import type { Element as XmlElement } from '@xmldom/xmldom';
import { describe, expect, it } from 'vitest';
import { AppError } from '../../src/core/contracts';
import {
	DocxPackage, NS, REL, appendTo, attr, childIn, childrenIn, joinPart, parseXml, relativePart, relsOf, serializeXml, setAttr, setAttrIn,
} from '../../src/office/docx/package';

const sample = new Uint8Array(readFileSync(join(import.meta.dirname, '../fixtures/source/项目.docx')));

/** What a tree means, without how it was printed: names, attributes by name, and text and comments in order. */
type TreeElement = { localName: string | null; namespaceURI: string | null; attributes: Array<{ name: string; value: string }> };
type TreeNode = TreeElement & { nodeType: number; nodeValue: string | null; childNodes: { length: number; item(index: number): TreeNode | null }; target?: string; data?: string };
function shape(node: TreeNode | null, out: string[] = []): string[] {
	if (!node) return out;
	if (node.nodeType === 1) {
		const attributes = [...node.attributes].map((one) => `${one.name}=${one.value}`).sort();
		out.push(`<${node.namespaceURI ?? ''}|${node.localName} ${attributes.join(' ')}>`);
	} else if (node.nodeType === 3 || node.nodeType === 4) {
		out.push(`#${JSON.stringify(node.nodeValue ?? '')}`);
	} else if (node.nodeType === 8) {
		out.push(`<!--${node.nodeValue ?? ''}-->`);
	} else if (node.nodeType === 7) {
		out.push(`<?${node.target ?? ''} ${node.data ?? ''}>`);
	}
	for (let index = 0; index < node.childNodes.length; index++) shape(node.childNodes.item(index), out);
	if (node.nodeType === 1) out.push(`</${node.localName}>`);
	return out;
}

/** The root element of a parsed part, as the package layer sees it. */
const rootOf = (doc: unknown): XmlElement => (doc as { documentElement: XmlElement }).documentElement;
/** The same root as the comparison of trees reads it. */
const treeOf = (doc: unknown): TreeNode => rootOf(doc) as unknown as TreeNode;

describe('a Word package as trees (chapter 08)', () => {
	it('keeps every part as it read it, and the tree of a part means the same after it is written back', async () => {
		const pkg = await DocxPackage.open(sample);
		const names = [...pkg.parts.keys()];
		expect(names).toContain('word/document.xml');
		expect(names).toContain('word/comments.xml');
		// Written back without a change, the container holds the same parts with the same bytes.
		const again = await DocxPackage.open(await pkg.bytes());
		for (const name of names) expect([...again.bytesOf(name)!]).toEqual([...pkg.bytesOf(name)!]);
		// A part parsed and written back at once keeps what it means: every element, attribute and piece of text.
		for (const name of names.filter((one) => /\.(xml|rels)$/.test(one))) {
			const original = parseXml(pkg.text(name), name);
			const reparsed = parseXml(serializeXml(original), name);
			expect(shape(treeOf(reparsed)), name).toEqual(shape(treeOf(original)));
			// The declaration is the one Word writes, and it is there once.
			expect(serializeXml(original).startsWith('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<')).toBe(true);
		}
	});

	it('refuses a document type, an entity declaration and text that is not XML, before anything is looked at in it', () => {
		expect(() => parseXml('<!DOCTYPE w [<!ENTITY a "b">]><w/>', 'x.xml')).toThrow(AppError);
		expect(() => parseXml('<w a="&amp;"/><!ENTITY c "d">', 'x.xml')).toThrow(AppError);
		expect(() => parseXml('<w><a></w>', 'x.xml')).toThrow(AppError);
		expect(() => parseXml('<w/>', 'x.xml')).not.toThrow();
	});

	it('finds nodes by vocabulary and name, never by a prefix', () => {
		// The same paragraph under another prefix means the same thing.
		const doc = parseXml('<q:document xmlns:q="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><q:body><q:p><q:pPr><q:jc q:val="center"/></q:pPr><q:r><q:t xml:space="preserve"> 甲 </q:t></q:r></q:p></q:body></q:document>', 'x.xml');
		const body = childIn(doc.documentElement, NS.w, 'body');
		const paragraph = childIn(body, NS.w, 'p');
		expect(attr(childIn(childIn(paragraph, NS.w, 'pPr'), NS.w, 'jc'), 'val')).toBe('center');
		expect(childrenIn(paragraph, NS.w, 'r')).toHaveLength(1);
		expect(childIn(paragraph, 'http://schemas.openxmlformats.org/wordprocessingml/2006/main', 'nope')).toBeNull();
		// The attributes are found by vocabulary too: the same file with the Word namespace as the default reads the same.
		const plain = parseXml('<document xmlns="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><body><p><pPr><jc val="center"/></pPr></p></body></document>', 'x.xml');
		expect(attr(childIn(childIn(childIn(childIn(plain.documentElement, NS.w, 'body'), NS.w, 'p'), NS.w, 'pPr'), NS.w, 'jc'), 'val')).toBe('center');
	});

	it('resolves a relationship target against the part that owns it and writes one back the short way', () => {
		expect(relsOf('word/document.xml')).toBe('word/_rels/document.xml.rels');
		expect(relsOf('word/charts/chart1.xml')).toBe('word/charts/_rels/chart1.xml.rels');
		expect(joinPart('word/document.xml', 'charts/chart1.xml')).toBe('word/charts/chart1.xml');
		expect(joinPart('word/charts/chart1.xml', '../embeddings/Sheet1.xlsx')).toBe('word/embeddings/Sheet1.xlsx');
		expect(joinPart('word/header1.xml', 'media/image1.png')).toBe('word/media/image1.png');
		expect(joinPart('_rels/.rels', '/word/document.xml')).toBe('word/document.xml');
		expect(() => joinPart('word/document.xml', '../../outside.xml')).toThrow(AppError);
		expect(relativePart('word/document.xml', 'word/charts/chart1.xml')).toBe('charts/chart1.xml');
		expect(relativePart('word/charts/chart1.xml', 'word/embeddings/Sheet1.xlsx')).toBe('../embeddings/Sheet1.xlsx');
		expect(relativePart('word/document.xml', 'word/charts/chart1.xml').length).toBeGreaterThan(0);
	});

	it('adds a relationship with an id nothing uses, registers the part it leads to, and takes both away again', async () => {
		const pkg = await DocxPackage.open(sample);
		const before = pkg.relationshipsOfType('word/document.xml', REL.header);
		expect(before.map((one) => one.target)).toEqual(['header1.xml']);
		const existing = new Set(pkg.text('word/_rels/document.xml.rels').match(/Id="rId\d+"/g));
		const id = pkg.addRelationship('word/document.xml', REL.header, 'header2.xml');
		expect(existing.has(`Id="${id}"`)).toBe(false);
		expect(pkg.targetOf('word/document.xml', id)).toBe('word/header2.xml');
		pkg.declareContentType({ partName: 'word/header2.xml', contentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml' });
		const types = pkg.xml('[Content_Types].xml')!;
		expect(childrenIn(types.documentElement, NS.contentType, 'Override').some((one) => one.getAttribute('PartName') === '/word/header2.xml')).toBe(true);
		// Declared a second time changes nothing.
		const once = pkg.text('[Content_Types].xml');
		pkg.declareContentType({ partName: 'word/header2.xml', contentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml' });
		expect(pkg.text('[Content_Types].xml')).toBe(once);
		pkg.removeRelationship('word/document.xml', id);
		expect(pkg.targetOf('word/document.xml', id)).toBeNull();
		expect(pkg.unusedName('word', 'header', 'xml')).toBe('word/header2.xml');
		// A part that had no relationships gets its own relationships part, and loses it with the last relationship.
		expect(pkg.has(relsOf('word/styles.xml'))).toBe(false);
		const added = pkg.addRelationship('word/styles.xml', REL.image, 'media/x.png');
		expect(pkg.has(relsOf('word/styles.xml'))).toBe(true);
		pkg.removeRelationship('word/styles.xml', added);
		expect(pkg.has(relsOf('word/styles.xml'))).toBe(false);
	});

	it('writes a node and its attributes in a vocabulary the root did not declare, and declares the vocabulary once', () => {
		const doc = parseXml('<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:r/></w:p>', 'x.xml');
		const paragraph = doc.documentElement!;
		setAttrIn(doc, paragraph, 'w14', NS.w14, 'paraId', '1A2B3C4D');
		const run = childIn(paragraph, NS.w, 'r')!;
		setAttr(doc, run, 'rsidR', '00A1B2C3');
		const text = serializeXml(doc);
		expect(text).toContain('xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"');
		expect(text.match(/xmlns:w=/g)).toHaveLength(1);
		expect(text).toContain('w14:paraId="1A2B3C4D"');
		expect(text).toContain('w:rsidR="00A1B2C3"');
		// Read back, the attributes are where they were put.
		const again = parseXml(text, 'x.xml');
		expect(attr(rootOf(again), 'paraId')).toBeNull();
		expect(rootOf(again).getAttributeNS(NS.w14, 'paraId')).toBe('1A2B3C4D');
		setAttr(doc, run, 'rsidR', null);
		expect(attr(childIn(rootOf(doc), NS.w, 'r'), 'rsidR')).toBeNull();
		const appended = appendTo(doc, rootOf(doc), 'w', NS.w, 'r');
		expect(childrenIn(rootOf(doc), NS.w, 'r')).toHaveLength(2);
		expect(appended.namespaceURI).toBe(NS.w);
	});
});
