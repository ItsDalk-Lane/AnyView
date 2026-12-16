/**
 * The cells of a worksheet, as a chart's embedded workbook holds the chart's
 * data. A chart in a Word document keeps its numbers twice: as references
 * into a workbook embedded with it, and as a cache in the chart part. Word's
 * "Edit Data" opens the workbook, so the workbook is what is changed with the
 * data; the chart's cache and references follow. Only cells are read and
 * written here; a workbook the user edits itself is the spreadsheet editor's.
 */
import { AppError } from '../../core/contracts';
import { DocxPackage, NS, childIn, childrenIn, elementsIn, rootOf, type XmlElement, type XmlDocument } from '../docx/package';

/** The vocabularies a spreadsheet package is written in. */
export const SHEET_NS = {
	main: 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
	relationship: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
	worksheet: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet',
} as const;

/** What a cell holds: a number, text, or nothing. */
export type CellValue = number | string | null;

/** The name of a sheet as the workbook lists it, shown to the user. */
export function sheetNames(pkg: DocxPackage): string[] {
	const workbook = pkg.xml('xl/workbook.xml');
	return elementsIn(workbook, SHEET_NS.main, 'sheet').map((one) => one.getAttribute('name') ?? '');
}

/** The part of a worksheet by its sheet's name; null when the workbook has no sheet of that name. */
export function sheetPartOf(pkg: DocxPackage, sheet: string): string | null {
	const workbook = pkg.xml('xl/workbook.xml');
	const named = elementsIn(workbook, SHEET_NS.main, 'sheet').find((one) => one.getAttribute('name') === sheet);
	const id = named?.getAttributeNS(NS.r, 'id') ?? named?.getAttribute('r:id');
	const target = id ? pkg.targetOf('xl/workbook.xml', id) : null;
	return target ?? null;
}

/** The column letters of a reference, and the row: `B3` is column 2, row 3. */
export function refToA1(reference: string): { column: number; row: number } {
	const match = reference.match(/^\$?([A-Z]+)\$?(\d+)$/i);
	if (!match) throw new AppError('unsupported', '单元格地址无效');
	let column = 0;
	for (const letter of match[1]!.toUpperCase()) column = column * 26 + (letter.charCodeAt(0) - 64);
	return { column, row: Number(match[2]) };
}

/** The reference of a column and a row, with the dollars a chart's reference is written with. */
export function a1Of(column: number, row: number, absolute = false): string {
	let letters = '';
	for (let rest = column; rest > 0; rest = Math.floor((rest - 1) / 26)) letters = String.fromCharCode(64 + ((rest - 1) % 26) + 1) + letters;
	return absolute ? `$${letters}$${row}` : `${letters}${row}`;
}

/** A range as a chart writes it: `Sheet1!$A$2:$A$4`; a sheet's name with spaces in it in quotes. */
export function referenceOf(sheet: string, from: { column: number; row: number }, to?: { column: number; row: number }): string {
	const name = /^[\w.]+$/.test(sheet) ? sheet : `'${sheet.replace(/'/g, "''")}'`;
	return `${name}!${a1Of(from.column, from.row, true)}${to ? `:${a1Of(to.column, to.row, true)}` : ''}`;
}

/** A reference as a chart writes it, read back: the sheet, and the first and last cell of the range (the first when it is one cell). One into another workbook, in brackets, is not read: nothing is taken from elsewhere. */
export function parseReference(text: string): { sheet: string; from: { column: number; row: number }; to: { column: number; row: number } } | null {
	if (text.startsWith('[')) return null;
	const match = text.match(/^((?:'(?:[^']|'')*'|[^!]+))!\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$/i);
	if (!match) return null;
	const sheet = match[1]!.startsWith("'") ? match[1]!.slice(1, -1).replace(/''/g, "'") : match[1]!;
	const from = refToA1(`${match[2]!}${match[3]!}`);
	const to = match[4] && match[5] ? refToA1(`${match[4]}${match[5]}`) : from;
	return { sheet, from, to };
}

/** The text of the shared strings a cell's index stands for. */
export function sharedStrings(pkg: DocxPackage): string[] {
	const doc = pkg.xml('xl/sharedStrings.xml');
	return elementsIn(doc, SHEET_NS.main, 'si').map((one) => elementsIn(one, SHEET_NS.main, 't').map((run) => run.textContent ?? '').join(''));
}

/** What one cell element holds. */
function valueOf(cell: XmlElement, strings: string[]): CellValue {
	const type = cell.getAttribute('t') ?? 'n';
	const value = childIn(cell, SHEET_NS.main, 'v')?.textContent ?? '';
	if (type === 's') return strings[Number(value)] ?? '';
	if (type === 'inlineStr') return elementsIn(childIn(cell, SHEET_NS.main, 'is'), SHEET_NS.main, 't').map((one) => one.textContent ?? '').join('');
	if (type === 'b') return value === '1' ? 1 : 0;
	if (value === '') return null;
	return type === 'str' || type === 'e' ? value : Number(value);
}

/** The rows of a sheet's data, and the cells of each, by reference. */
function rowsOf(doc: XmlDocument): Map<number, XmlElement> {
	const rows = new Map<number, XmlElement>();
	for (const row of elementsIn(childIn(rootOf(doc), SHEET_NS.main, 'sheetData'), SHEET_NS.main, 'row')) rows.set(Number(row.getAttribute('r') ?? '0'), row);
	return rows;
}

function cellsOf(row: XmlElement): Map<string, XmlElement> {
	const cells = new Map<string, XmlElement>();
	for (const cell of childrenIn(row, SHEET_NS.main, 'c')) cells.set(cell.getAttribute('r') ?? '', cell);
	return cells;
}

/** Reads a rectangle of cells from its top-left reference: rows of values, nothing where a cell holds nothing. */
export function readCells(pkg: DocxPackage, sheet: string, from: { column: number; row: number }, size: { columns: number; rows: number }): CellValue[][] {
	const part = sheetPartOf(pkg, sheet);
	const doc = part ? pkg.xml(part) : null;
	if (!doc) throw new AppError('unsupported', `嵌入的工作簿里没有工作表「${sheet}」`);
	const strings = sharedStrings(pkg);
	const rows = rowsOf(doc);
	const out: CellValue[][] = [];
	for (let offset = 0; offset < size.rows; offset++) {
		const row = rows.get(from.row + offset);
		const cells = row ? cellsOf(row) : new Map<string, XmlElement>();
		const line: CellValue[] = [];
		for (let column = 0; column < size.columns; column++) {
			const cell = cells.get(a1Of(from.column + column, from.row + offset));
			line.push(cell ? valueOf(cell, strings) : null);
		}
		out.push(line);
	}
	return out;
}

/** The sheet data of a worksheet, and the document it is in; the part is made when the sheet has none yet. */
function sheetDataOf(pkg: DocxPackage, sheet: string): { doc: XmlDocument; data: XmlElement } {
	const part = sheetPartOf(pkg, sheet);
	if (!part) throw new AppError('unsupported', `嵌入的工作簿里没有工作表「${sheet}」`);
	const doc = pkg.xml(part);
	if (!doc) throw new AppError('unsupported', '工作表无法读取');
	const data = childIn(rootOf(doc), SHEET_NS.main, 'sheetData');
	if (data) return { doc, data };
	const created = doc.createElementNS(SHEET_NS.main, 'sheetData');
	rootOf(doc).appendChild(created);
	return { doc, data: created };
}

/** The element of a row of the sheet data in its place, made when missing; rows stand in their order. */
function rowElement(doc: XmlDocument, data: XmlElement, row: number): XmlElement {
	const existing = elementsIn(data, SHEET_NS.main, 'row').find((one) => Number(one.getAttribute('r') ?? '0') === row);
	if (existing) return existing;
	const created = doc.createElementNS(SHEET_NS.main, 'row');
	created.setAttribute('r', String(row));
	const next = elementsIn(data, SHEET_NS.main, 'row').find((one) => Number(one.getAttribute('r') ?? '0') > row);
	data.insertBefore(created, next ?? null);
	return created;
}

/** The element of a cell of a row in its place, made when missing; cells stand in their order by column. */
function cellElement(doc: XmlDocument, row: XmlElement, column: number, rowIndex: number): XmlElement {
	const reference = a1Of(column, rowIndex);
	const existing = cellsOf(row).get(reference);
	if (existing) return existing;
	const created = doc.createElementNS(SHEET_NS.main, 'c');
	created.setAttribute('r', reference);
	const next = childrenIn(row, SHEET_NS.main, 'c').find((one) => refToA1(one.getAttribute('r') ?? 'A1').column > column);
	row.insertBefore(created, next ?? null);
	return created;
}

/** Puts a value into a cell: a number as a number, text as text of its own, nothing or an empty text as an empty cell that keeps its style. */
function putValue(doc: XmlDocument, cell: XmlElement, value: CellValue): void {
	for (const local of ['v', 'is', 'f']) childIn(cell, SHEET_NS.main, local)?.parentNode?.removeChild(childIn(cell, SHEET_NS.main, local)!);
	if (value === null || value === '') {
		cell.removeAttribute('t');
		return;
	}
	if (typeof value === 'number') {
		if (!Number.isFinite(value)) throw new AppError('unsupported', '数值无效');
		cell.removeAttribute('t');
		const written = doc.createElementNS(SHEET_NS.main, 'v');
		written.textContent = String(value);
		cell.appendChild(written);
		return;
	}
	cell.setAttribute('t', 'inlineStr');
	const inline = doc.createElementNS(SHEET_NS.main, 'is');
	const text = doc.createElementNS(SHEET_NS.main, 't');
	text.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
	text.textContent = value;
	inline.appendChild(text);
	cell.appendChild(inline);
}

/** Writes values into a rectangle of cells from its top-left reference. */
export function writeCells(pkg: DocxPackage, sheet: string, from: { column: number; row: number }, values: CellValue[][]): void {
	const { doc, data } = sheetDataOf(pkg, sheet);
	values.forEach((line, offset) => {
		const row = rowElement(doc, data, from.row + offset);
		line.forEach((value, column) => putValue(doc, cellElement(doc, row, from.column + column, from.row + offset), value));
	});
	touch(pkg, sheet, doc);
}

/** Makes the cells of a rectangle empty. */
export function clearCells(pkg: DocxPackage, sheet: string, from: { column: number; row: number }, size: { columns: number; rows: number }): void {
	writeCells(pkg, sheet, from, Array.from({ length: size.rows }, () => Array<CellValue>(size.columns).fill(null)));
}

/** Keeps the part of a worksheet with what was written into its tree, and its dimension with what it holds. */
function touch(pkg: DocxPackage, sheet: string, doc: XmlDocument): void {
	const part = sheetPartOf(pkg, sheet);
	if (!part) return;
	const dimension = childIn(rootOf(doc), SHEET_NS.main, 'dimension');
	if (dimension) {
		const last = elementsIn(childIn(rootOf(doc), SHEET_NS.main, 'sheetData'), SHEET_NS.main, 'c').reduce((found, one) => {
			const place = refToA1(one.getAttribute('r') ?? 'A1');
			return { column: Math.max(found.column, place.column), row: Math.max(found.row, place.row) };
		}, { column: 1, row: 1 });
		dimension.setAttribute('ref', `A1:${a1Of(last.column, last.row)}`);
	}
	pkg.setXml(part, doc);
}

/** A workbook of one sheet with nothing in it, as a new chart's data is kept in; the bytes of a container. */
export async function emptyWorkbook(sheet: string): Promise<Uint8Array> {
	const pkg = DocxPackage.empty();
	const xml = (name: string, text: string): void => pkg.setText(name, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n${text}`);
	xml('[Content_Types].xml', `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`);
	xml('_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
	xml('xl/workbook.xml', `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet sheetId="1" name="${sheet.replace(/[<>&"]/g, '')}" r:id="rId1"/></sheets></workbook>`);
	xml('xl/_rels/workbook.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`);
	xml('xl/worksheets/sheet1.xml', `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>`);
	return pkg.bytes();
}

/** The package of an embedded workbook, from the bytes of the part that keeps it. */
export async function openWorkbook(bytes: Uint8Array): Promise<DocxPackage> {
	return DocxPackage.open(bytes);
}
