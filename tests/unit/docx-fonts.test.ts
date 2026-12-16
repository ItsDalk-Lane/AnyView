import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { DocxPackage, NS, REL, appendTo, childIn, elementsIn, rootOf, setAttr, setAttrIn } from '../../src/office/docx/package';
import { fontUses, requestedFonts } from '../../src/office/docx/fonts';

const sample = (): Uint8Array => new Uint8Array(readFileSync(join(import.meta.dirname, '../fixtures/source/项目.docx')));

const FONT_TABLE = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<w:fonts xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:font w:name="很特别的字体"><w:embedRegular r:id="rId9" w:fontKey="{1E2F3A4B-5C6D-7E8F-9A0B-1C2D3E4F5A6B}"/></w:font><w:font w:name="宋体"/></w:fonts>';

/** Gives the sample a font table. */
async function withFonts(): Promise<DocxPackage> {
	const pkg = await DocxPackage.open(sample());
	pkg.setText('word/fontTable.xml', FONT_TABLE);
	pkg.addRelationship('word/document.xml', REL.fontTable, 'fontTable.xml');
	return pkg;
}

/** Names fonts for the defaults of the styles or for the first run of the document, outright or through the theme. */
function nameFonts(pkg: DocxPackage, part: string, names: Record<string, string>): void {
	const doc = pkg.xml(part)!;
	const fonts = doc.createElementNS(NS.w, 'w:rFonts');
	for (const [slot, name] of Object.entries(names)) setAttrIn(doc, fonts, 'w', NS.w, slot, name);
	if (part === 'word/styles.xml') {
		// The defaults of the styles: docDefaults > rPrDefault > rPr.
		const defaults = elementsIn(doc, NS.w, 'rPrDefault')[0]!;
		defaults.appendChild(doc.createElementNS(NS.w, 'w:rPr')).appendChild(fonts);
	} else {
		const run = elementsIn(doc, NS.w, 'r')[0]!;
		(childIn(run, NS.w, 'rPr') ?? prependProps(doc, run)).appendChild(fonts);
	}
	pkg.setXml(part, doc);
}

function prependProps(doc: Parameters<typeof rootOf>[0], run: ReturnType<typeof rootOf>): ReturnType<typeof rootOf> {
	const properties = doc.createElementNS(NS.w, 'w:rPr');
	run.insertBefore(properties, run.firstChild);
	return properties;
}

describe('the fonts a Word document asks for (W01)', () => {
	it('names every font the text, the styles and the theme can be shown in, and the ones the document embeds', async () => {
		const pkg = await withFonts();
		nameFonts(pkg, 'word/styles.xml', { eastAsiaTheme: 'minorEastAsia', asciiTheme: 'majorHAnsi' });
		nameFonts(pkg, 'word/document.xml', { ascii: 'Calibri', eastAsia: '很特别的字体' });
		const theme = pkg.xml('word/theme/theme1.xml')!;
		expect(elementsIn(theme, NS.a, 'latin').length).toBeGreaterThan(0);
		const found = requestedFonts(pkg);
		const themeLatin = elementsIn(elementsIn(theme, NS.a, 'majorFont')[0]!, NS.a, 'latin')[0]!.getAttribute('typeface') ?? '';
		const themeEast = elementsIn(elementsIn(theme, NS.a, 'minorFont')[0]!, NS.a, 'ea')[0]!.getAttribute('typeface')
			?? elementsIn(elementsIn(theme, NS.a, 'minorFont')[0]!, NS.a, 'font').find((one) => one.getAttribute('script') === 'Hans')?.getAttribute('typeface') ?? '';
		expect(found.names).toContain('Calibri');
		expect(found.names).toContain('很特别的字体');
		if (themeLatin) expect(found.names).toContain(themeLatin);
		if (themeEast) expect(found.names).toContain(themeEast);
		expect([...found.embedded]).toEqual(['很特别的字体']);
	});

	it('says what each is shown as: itself when embedded, the bundled font that matches its measures, or the last resort', async () => {
		const pkg = await withFonts();
		const doc = pkg.xml('word/document.xml')!;
		const body = childIn(rootOf(doc), NS.w, 'body')!;
		for (const [name, where] of [['很特别的字体', 'eastAsia'], ['Calibri', 'ascii'], ['宋体', 'ascii'], ['毫无关系的字体', 'ascii']] as const) {
			const run = appendTo(doc, body, 'w', NS.w, 'r');
			const fonts = appendTo(doc, run, 'w', NS.w, 'rFonts');
			setAttr(doc, fonts, where, name);
		}
		pkg.setXml('word/document.xml', doc);
		const uses = fontUses(pkg);
		expect(uses.find((one) => one.name === '很特别的字体')).toMatchObject({ embedded: true, shown: 'embedded', substitute: null });
		// Calibri has a bundled font cut to its measures; SimSun is matched by the CJK pack.
		const calibri = uses.find((one) => one.name === 'Calibri');
		expect(calibri).toMatchObject({ embedded: false, shown: 'bundled' });
		expect(calibri?.substitute?.toLowerCase()).toBe('carlito');
		expect(uses.find((one) => one.name === '宋体')?.shown).toBe('bundled');
		// A font nothing matches falls back, and the reader is told which family it sees.
		const unknown = uses.find((one) => one.name === '毫无关系的字体');
		expect(unknown).toMatchObject({ embedded: false, shown: 'fallback' });
		expect(typeof unknown?.substitute).toBe('string');
	});
});
