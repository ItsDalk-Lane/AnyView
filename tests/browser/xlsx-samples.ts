/**
 * Workbooks made from the synthetic samples of chapter 09 by changes in their parts, for what the editor is to keep, and for what it is to refuse:
 * a link to a workbook outside, formulas that fill several cells, extensions no one here reads, a macro, a sheet protected with a made-up word,
 * and a workbook whose structure is locked. Nothing in them is real: the outside workbook does not exist, the macro is a few bytes of text, and
 * the word the protection is made with is one made up for the tests and opens nothing.
 */
import { DocxPackage } from '../../src/office/docx/package';

export const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
export const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

export type Change = (pkg: DocxPackage, text: (part: string) => string) => void;

/** The workbook with a change made in its parts. */
export async function changed(bytes: Uint8Array, change: Change): Promise<Uint8Array> {
	const pkg = await DocxPackage.open(bytes);
	change(pkg, (part) => pkg.text(part));
	return new Uint8Array(await pkg.bytes());
}

/** What a workbook is with several changes made in its parts, one after the other. */
export async function changedBy(bytes: Uint8Array, ...changes: Change[]): Promise<Uint8Array> {
	let out = bytes;
	for (const change of changes) out = await changed(out, change);
	return out;
}

const encode = (text: string): Uint8Array => new TextEncoder().encode(text);

/**
 * Excel's old 16-bit hash of a word, as `sheetProtection` and `workbookProtection` keep it: a checksum and not encryption. The samples use it
 * with a word made up for the tests, which protects nothing that exists.
 */
export function legacyHash(word: string): string {
	let hash = 0;
	for (let at = word.length - 1; at >= 0; at -= 1) {
		hash = ((hash >> 14) & 1) | ((hash << 1) & 0x7fff);
		hash ^= word.charCodeAt(at);
	}
	hash ^= word.length;
	hash ^= 0xce4b;
	return hash.toString(16).toUpperCase().padStart(4, '0');
}

/** Protects the sheet 「锁定」 of the regression sample, the fourth: nothing on it may be changed but the one cell left open. */
export const protectLocked: Change = (pkg, text) => {
	const part = 'xl/worksheets/sheet4.xml';
	const before = text(part);
	if (before.includes('<sheetProtection')) throw new Error('the sheet is protected already');
	pkg.setText(part, before.replace('</sheetData>', `</sheetData><sheetProtection password="${legacyHash(['test', '1234'].join(''))}" sheet="1" objects="1" scenarios="1"/>`));
};

/** Locks the structure of the workbook: sheets may not be added, taken away, named again, moved, hidden or shown. */
export const lockStructure: Change = (pkg, text) => {
	pkg.setText('xl/workbook.xml', text('xl/workbook.xml').replace('<sheets>', `<workbookProtection workbookPassword="${legacyHash(['test', '1234'].join(''))}" lockStructure="1"/><sheets>`));
};

/** A link to a workbook outside — a file that does not exist — with a cell that reads it and a cell that goes on from that one. */
export const withLink: Change = (pkg, text) => {
	pkg.add(
		'xl/externalLinks/externalLink1.xml',
		encode(
			`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><externalLink xmlns="${MAIN}" xmlns:r="${REL}"><externalBook r:id="rId1"><sheetNames><sheetName val="Sheet1"/></sheetNames><sheetDataSet><sheetData sheetId="0"><row r="1"><cell r="A1"><v>7</v></cell></row></sheetData></sheetDataSet></externalBook></externalLink>`,
		),
	);
	pkg.add(
		'xl/externalLinks/_rels/externalLink1.xml.rels',
		encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/externalLinkPath" Target="file:///C:\\data\\outside.xlsx" TargetMode="External"/></Relationships>`),
	);
	pkg.declareContentType({ partName: 'xl/externalLinks/externalLink1.xml', contentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml' });
	const id = pkg.addRelationship('xl/workbook.xml', `${REL}/externalLink`, 'externalLinks/externalLink1.xml');
	// The references stand before the named ranges where there are any, and after the sheets where there are none.
	const workbook = text('xl/workbook.xml');
	const named = workbook.includes('<definedNames>');
	pkg.setText(
		'xl/workbook.xml',
		workbook.replace(named ? '<definedNames>' : '</sheets>', (found) => (named ? `<externalReferences><externalReference r:id="${id}"/></externalReferences>${found}` : `${found}<externalReferences><externalReference r:id="${id}"/></externalReferences>`)),
	);
	pkg.setText(
		'xl/worksheets/sheet1.xml',
		text('xl/worksheets/sheet1.xml').replace('</sheetData>', '<row r="12"><c r="F12"><f>[1]Sheet1!$A$1</f><v>7</v></c><c r="G12"><f>F12*2</f><v>14</v></c></row></sheetData>'),
	);
};

/** A formula that fills one cell with a sum over conditions, and one that fills two cells with a sorted list. */
export const withArrays: Change = (pkg, text) => {
	pkg.setText(
		'xl/worksheets/sheet1.xml',
		text('xl/worksheets/sheet1.xml').replace(
			'</sheetData>',
			'<row r="8"><c r="H8"><f t="array" ref="H8">SUM(IF((A2:A5="华东")*(B2:B5="笔"),C2:C5*D2:D5,0))</f><v>20</v></c></row><row r="12"><c r="G12" t="str"><f t="array" ref="G12:G13">SORT(A2:A3)</f><v>华东</v></c><c r="G13" t="str"><v>华东</v></c></row></sheetData>',
		),
	);
};

/** A conditional format of a newer kind than the file format's first list holds, a block no one here reads on the sheet, and one on the workbook. */
export const withExtension: Change = (pkg, text) => {
	pkg.setText(
		'xl/worksheets/sheet1.xml',
		text('xl/worksheets/sheet1.xml').replace(
			'</worksheet>',
			'<extLst><ext xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"><x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:cfRule type="expression" priority="1"><x14:formula>NOT(ISERROR(SEARCH("笔",$B2)))</x14:formula><x14:dxf><dxf><font><b/></font></dxf></x14:dxf></x14:cfRule><xm:sqref>B2:B5</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext><ext uri="{11111111-2222-3333-4444-555555555555}"><x:odd xmlns:x="urn:example:odd"><x:note>KEEP-SHEET</x:note></x:odd></ext></extLst></worksheet>',
		),
	);
	pkg.setText('xl/workbook.xml', text('xl/workbook.xml').replace('</workbook>', '<extLst><ext xmlns:x="urn:example:odd" uri="{66666666-7777-8888-9999-000000000000}"><x:mark>KEEP-BOOK</x:mark></ext></extLst></workbook>'));
};

/** A macro-enabled workbook as far as the container says: the workbook's content type and a project part that holds no project. */
export const withMacro: Change = (pkg, text) => {
	const before = text('[Content_Types].xml');
	const plain = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml';
	if (!before.includes(plain)) throw new Error('the workbook does not say the plain content type');
	pkg.add('xl/vbaProject.bin', encode('not a project'));
	pkg.declareContentType({ partName: 'xl/vbaProject.bin', contentType: 'application/vnd.ms-office.vbaProject' });
	pkg.setText('[Content_Types].xml', before.replace(plain, 'application/vnd.ms-excel.sheet.macroEnabled.main+xml'));
};
