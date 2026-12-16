import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { AppError } from '../../src/core/contracts';
import { DocxPackage, NS, attr, childIn, childrenIn, declareDropped, elementsIn, parseXml } from '../../src/office/docx/package';
import { ensureParagraphIds } from '../../src/office/docx/normalize';
import { cellCovering, cellOfElement, cellOfParagraph, columnWidthOf, deleteColumn, deleteRow, gridOf, gridProblems, insertColumn, insertRow, mergeCells, rowHeightOf, setColumnWidth, setRowHeight, setVerticalAlign, spanOfCell, splitCells, tableProblems, tablesIn, verticalAlignOf } from '../../src/office/docx/tables';

const sample = (): Uint8Array => new Uint8Array(readFileSync(join(import.meta.dirname, '../fixtures/source/项目.docx')));

/** A table of three rows and three columns, each cell holding its place as text. */
const cell = (row: number, column: number, extra = ''): string => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${extra}</w:tcPr><w:p><w:r><w:t>${row}${column}</w:t></w:r></w:p></w:tc>`;
const table = (rows: string[][]): string => `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows.map((one) => `<w:tr>${one.join('')}</w:tr>`).join('')}</w:tbl>`;
const three = (): string => table([[cell(0, 0), cell(0, 1), cell(0, 2)], [cell(1, 0), cell(1, 1), cell(1, 2)], [cell(2, 0), cell(2, 1), cell(2, 2)]]);

async function withTable(xml: string): Promise<DocxPackage> {
	const pkg = await DocxPackage.open(sample());
	pkg.setText('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="${NS.w}" xmlns:w14="${NS.w14}"><w:body>${xml}<w:p/></w:body></w:document>`);
	return pkg;
}

const gridIn = (pkg: DocxPackage) => gridOf(tablesIn(pkg.xml('word/document.xml'))[0]!);
/** The texts of the cells of each row, in order. */
const textsOf = (pkg: DocxPackage): string[][] => gridIn(pkg).rows.map((cells) => cells.map((one) => childrenIn(one.cell, NS.w, 'p').map((paragraph) => childrenIn(paragraph, NS.w, 'r').map((run) => (run.textContent ?? '')).join('')).join('|')));
const spansOf = (pkg: DocxPackage): number[][] => gridIn(pkg).rows.map((cells) => cells.map((one) => one.place.end - one.place.start));
const at = (pkg: DocxPackage, row: number, column: number) => cellCovering(gridIn(pkg), row, column)!;
const widthCols = (pkg: DocxPackage): string[] => childrenIn(childIn(tablesIn(pkg.xml('word/document.xml'))[0]!, NS.w, 'tblGrid'), NS.w, 'gridCol').map((one) => attr(one, 'w') ?? '');

describe('tables: the grid, merges, splits, rows, columns and sizes (W03)', () => {
	it('reads the grid of the sample: a cell that spans two columns, and nothing wrong with it', async () => {
		const pkg = await DocxPackage.open(sample());
		ensureParagraphIds(pkg);
		const grid = gridOf(tablesIn(pkg.xml('word/document.xml'))[0]!);
		expect(grid.columns).toBe(2);
		expect(grid.rows.map((cells) => cells.map((one) => [one.place.start, one.place.end]))).toEqual([[[0, 2]], [[0, 1], [1, 2]]]);
		expect(gridProblems(grid)).toEqual([]);
		expect(tableProblems(pkg)).toEqual([]);
		// The cell of a paragraph, by the id it saves with; nothing for a paragraph outside every table.
		const cellA = cellOfParagraph(pkg, '40000009')!;
		expect([cellA.row, cellA.place.start]).toEqual([1, 0]);
		expect(cellOfParagraph(pkg, '40000000')).toBeNull();
		expect(cellOfParagraph(pkg, null)).toBeNull();
	});

	it('reports what is wrong with a grid', async () => {
		const pkg = await withTable(table([[cell(0, 0)], [cell(1, 0), cell(1, 1), cell(1, 2)]]).replace('<w:gridCol w:w="2000"/><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/>', ''));
		expect(gridProblems(gridIn(pkg))).toEqual(['第 1 行的格子覆盖 1 列，网格有 0 列', '第 2 行的格子覆盖 3 列，网格有 0 列']);
		const continued = await withTable(table([[cell(0, 0, '<w:vMerge w:val="restart"/>'), cell(0, 1), cell(0, 2)], [cell(1, 0, '<w:vMerge/>'), cell(1, 1), cell(1, 2)], [cell(2, 0, '<w:vMerge/>'), cell(2, 1), cell(2, 2)]]).replace(`<w:tr>${cell(0, 0, '<w:vMerge w:val="restart"/>')}`, '<w:tr>'));
		expect(gridProblems(gridIn(continued))).toEqual(['第 1 行的格子覆盖 2 列，网格有 3 列', '第 2 行的续接格子上方没有合并的格子']);
		const empty = await withTable(table([[cell(0, 0), '<w:tc><w:tcPr/></w:tc>', cell(0, 2)]]));
		expect(gridProblems(gridIn(empty))).toEqual(['第 1 行有一个格子没有段落']);
	});

	it('merges sideways into a cell that spans both and holds what each held, and splits it again', async () => {
		const pkg = await withTable(three());
		mergeCells(at(pkg, 0, 0), 'right');
		expect(spansOf(pkg)).toEqual([[2, 1], [1, 1, 1], [1, 1, 1]]);
		expect(textsOf(pkg)[0]).toEqual(['00|01', '02']);
		expect(gridProblems(gridIn(pkg))).toEqual([]);
		mergeCells(at(pkg, 0, 0), 'right');
		expect(spansOf(pkg)[0]).toEqual([3]);
		expect(textsOf(pkg)[0]).toEqual(['00|01|02']);
		// Split into three: the content stays in the first, the others are empty, and the first keeps the properties.
		splitCells(at(pkg, 0, 0), { columns: 3 });
		expect(spansOf(pkg)).toEqual([[1, 1, 1], [1, 1, 1], [1, 1, 1]]);
		expect(textsOf(pkg)[0]).toEqual(['00|01|02', '', '']);
		expect(childrenIn(childIn(gridIn(pkg).rows[0]![0]!.cell, NS.w, 'tcPr'), NS.w, 'tcW')).toHaveLength(1);
		expect(childrenIn(childIn(gridIn(pkg).rows[0]![1]!.cell, NS.w, 'tcPr'), NS.w, 'tcW')).toHaveLength(0);
		expect(gridProblems(gridIn(pkg))).toEqual([]);
		// Left is the same the other way round: the left cell keeps the content.
		mergeCells(at(pkg, 1, 1), 'left');
		expect(textsOf(pkg)[1]).toEqual(['10|11', '12']);
		expect(spansOf(pkg)[1]).toEqual([2, 1]);
		// A cell that spans three columns, in two: the wider one first.
		mergeCells(at(pkg, 2, 0), 'right');
		mergeCells(at(pkg, 2, 0), 'right');
		splitCells(at(pkg, 2, 0), { columns: 2 });
		expect(spansOf(pkg)[2]).toEqual([2, 1]);
		expect(gridProblems(gridIn(pkg))).toEqual([]);
	});

	it('merges downwards into a merge that continues through the rows below, and splits it back', async () => {
		const pkg = await withTable(three());
		mergeCells(at(pkg, 0, 0), 'below');
		expect(textsOf(pkg).map((row) => row[0])).toEqual(['00|10', '', '20']);
		expect(gridIn(pkg).rows.map((row) => row[0]!.merged)).toEqual(['restart', 'continue', null]);
		// The start of the merge merges again: the third row continues too, from the caret in the start cell.
		mergeCells(at(pkg, 0, 0), 'below');
		expect(gridIn(pkg).rows.map((row) => row[0]!.merged)).toEqual(['restart', 'continue', 'continue']);
		expect(textsOf(pkg)[0]?.[0]).toBe('00|10|20');
		expect(gridProblems(gridIn(pkg))).toEqual([]);
		// Upwards and downwards, two merges join into one through the cell between them.
		const other = await withTable(three());
		mergeCells(at(other, 1, 1), 'below');
		expect(gridIn(other).rows.map((row) => row[1]!.merged)).toEqual([null, 'restart', 'continue']);
		mergeCells(at(other, 0, 1), 'below');
		expect(gridIn(other).rows.map((row) => row[1]!.merged)).toEqual(['restart', 'continue', 'continue']);
		expect(textsOf(other).map((row) => row[1])).toEqual(['01|11|21', '', '']);
		expect(gridProblems(gridIn(other))).toEqual([]);
		// Split back from the bottom cell: every row has its own cell, the content stays at the top.
		splitCells(at(other, 2, 1), { rows: true });
		expect(gridIn(other).rows.map((row) => row[1]!.merged)).toEqual([null, null, null]);
		expect(textsOf(other).map((row) => row[1])).toEqual(['01|11|21', '', '']);
		expect(gridProblems(gridIn(other))).toEqual([]);
	});

	it('refuses what cannot be done, and leaves the table as it was', async () => {
		const pkg = await withTable(three());
		const before = JSON.stringify([spansOf(pkg), textsOf(pkg)]);
		expect(() => mergeCells(at(pkg, 0, 2), 'right')).toThrow(AppError);
		expect(() => mergeCells(at(pkg, 0, 0), 'left')).toThrow(AppError);
		expect(() => splitCells(at(pkg, 0, 0), { columns: 3 })).toThrow('只跨 1 列');
		expect(() => splitCells(at(pkg, 0, 0), { rows: true })).toThrow('没有纵向合并');
		expect(JSON.stringify([spansOf(pkg), textsOf(pkg)])).toBe(before);
		// Two rows go; the last one stays.
		expect(() => deleteRow(at(pkg, 2, 2))).not.toThrow();
		expect(() => deleteRow(at(pkg, 1, 2))).not.toThrow();
		expect(() => deleteRow(at(pkg, 0, 2))).toThrow('最后一行');
		// A merge does not go below a cell of another width; a vertically merged cell neither merges sideways nor splits.
		const merged = await withTable(three());
		mergeCells(at(merged, 0, 0), 'right');
		expect(() => mergeCells(at(merged, 0, 0), 'below')).toThrow('下边没有可以合并的格子');
		mergeCells(at(merged, 1, 0), 'below');
		expect(() => mergeCells(at(merged, 1, 0), 'right')).toThrow('纵向合并');
		expect(() => splitCells(at(merged, 1, 0), { columns: 2 })).toThrow('纵向合并');
	});

	it('puts rows and columns next to the caret, with the cells their neighbours have, and takes them away again', async () => {
		const pkg = await withTable(three());
		insertRow(at(pkg, 1, 1), 'below');
		expect(spansOf(pkg)).toEqual([[1, 1, 1], [1, 1, 1], [1, 1, 1], [1, 1, 1]]);
		expect(textsOf(pkg)[2]).toEqual(['', '', '']);
		expect(gridProblems(gridIn(pkg))).toEqual([]);
		insertRow(at(pkg, 0, 0), 'above');
		expect(textsOf(pkg)[0]).toEqual(['', '', '']);
		deleteRow(at(pkg, 1, 1));
		expect(textsOf(pkg).map((row) => row[0])).toEqual(['', '10', '', '20']);
		// A row put inside a merge continues it; one put beside the merge is plain.
		mergeCells(at(pkg, 1, 0), 'below');
		expect(gridIn(pkg).rows.map((row) => row[0]!.merged)).toEqual([null, 'restart', 'continue', null]);
		insertRow(at(pkg, 2, 0), 'above');
		expect(gridIn(pkg).rows.map((row) => row[0]!.merged)).toEqual([null, 'restart', 'continue', 'continue', null]);
		expect(gridProblems(gridIn(pkg))).toEqual([]);
		insertRow(at(pkg, 1, 0), 'above');
		expect(gridIn(pkg).rows.map((row) => row[0]!.merged)).toEqual([null, null, 'restart', 'continue', 'continue', null]);
		expect(gridProblems(gridIn(pkg))).toEqual([]);
		// Columns: to the right of the middle cell, then to the left of the first; the widths follow.
		const other = await withTable(three());
		insertColumn(at(other, 1, 1), 'right');
		expect(spansOf(other)).toEqual([[1, 1, 1, 1], [1, 1, 1, 1], [1, 1, 1, 1]]);
		expect(widthCols(other)).toEqual(['2000', '2000', '2000', '2000']);
		expect(attr(childIn(childIn(tablesIn(other.xml('word/document.xml'))[0]!, NS.w, 'tblPr'), NS.w, 'tblW'), 'w')).toBe('8000');
		expect(textsOf(other)[1]).toEqual(['10', '11', '', '12']);
		mergeCells(at(other, 1, 1), 'right');
		expect(textsOf(other)[1]).toEqual(['10', '11|', '12']);
		insertColumn(at(other, 0, 0), 'right');
		expect(spansOf(other)).toEqual([[1, 1, 1, 1, 1], [1, 1, 2, 1], [1, 1, 1, 1, 1]]);
		expect(gridProblems(gridIn(other))).toEqual([]);
		insertColumn(at(other, 0, 0), 'left');
		expect(widthCols(other)).toHaveLength(6);
		expect(textsOf(other)[1]?.[0]).toBe('');
		deleteColumn(at(other, 1, 1));
		expect(spansOf(other)).toEqual([[1, 1, 1, 1, 1], [1, 1, 2, 1], [1, 1, 1, 1, 1]]);
		expect(widthCols(other)).toHaveLength(5);
		expect(gridProblems(gridIn(other))).toEqual([]);
		// The last column takes the table with it.
		const last = await withTable(table([[cell(0, 0)]]).replace('<w:gridCol w:w="2000"/><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/>', '<w:gridCol w:w="2000"/>'));
		deleteColumn(at(last, 0, 0));
		expect(tablesIn(last.xml('word/document.xml'))).toHaveLength(0);
	});

	it('sets the height of a row, the width of a column and the vertical alignment of a cell, where the schema lists them', async () => {
		const pkg = await withTable(three());
		setRowHeight(at(pkg, 1, 1), 500, 'atLeast');
		const row = childrenIn(tablesIn(pkg.xml('word/document.xml'))[0]!, NS.w, 'tr')[1]!;
		expect([attr(childIn(childIn(row, NS.w, 'trPr'), NS.w, 'trHeight'), 'val'), attr(childIn(childIn(row, NS.w, 'trPr'), NS.w, 'trHeight'), 'hRule')]).toEqual(['500', 'atLeast']);
		expect((row.firstChild as { localName: string }).localName).toBe('trPr');
		setRowHeight(at(pkg, 1, 1), null);
		expect(childIn(row, NS.w, 'trPr')?.hasChildNodes()).toBe(false);
		// The column grows: its cells with it.
		setColumnWidth(at(pkg, 0, 1), 3000);
		expect(widthCols(pkg)).toEqual(['2000', '3000', '2000']);
		expect(attr(childIn(childIn(tablesIn(pkg.xml('word/document.xml'))[0]!, NS.w, 'tblPr'), NS.w, 'tblW'), 'w')).toBe('7000');
		expect(attr(childIn(childIn(at(pkg, 2, 1).cell, NS.w, 'tcPr'), NS.w, 'tcW'), 'w')).toBe('3000');
		// A cell that spans columns is as wide as both, and shrinks by the difference when one of them narrows.
		mergeCells(at(pkg, 1, 1), 'right');
		expect(attr(childIn(childIn(at(pkg, 1, 1).cell, NS.w, 'tcPr'), NS.w, 'tcW'), 'w')).toBe('5000');
		// The column is the one the caret's cell starts in, so a row without a merge names the last column.
		setColumnWidth(at(pkg, 2, 2), 1000);
		expect(widthCols(pkg)).toEqual(['2000', '3000', '1000']);
		expect(attr(childIn(childIn(at(pkg, 1, 1).cell, NS.w, 'tcPr'), NS.w, 'tcW'), 'w')).toBe('4000');
		expect(attr(childIn(childIn(tablesIn(pkg.xml('word/document.xml'))[0]!, NS.w, 'tblPr'), NS.w, 'tblW'), 'w')).toBe('6000');
		// The alignment of a merged cell is written on every cell of the merge, after the width and the span.
		mergeCells(at(pkg, 1, 0), 'below');
		setVerticalAlign(at(pkg, 1, 0), 'center');
		const order = Array.from(childIn(at(pkg, 1, 0).cell, NS.w, 'tcPr')!.childNodes).map((one) => (one as { localName: string }).localName);
		expect(order).toEqual(['tcW', 'vMerge', 'vAlign']);
		expect(attr(childIn(childIn(at(pkg, 2, 0).cell, NS.w, 'tcPr'), NS.w, 'vAlign'), 'val')).toBe('center');
		expect(gridProblems(gridIn(pkg))).toEqual([]);
	});

	it('ends a merge that ended in the row that went, reads back what was set, and refuses a table whose grid does not stand', async () => {
		const pkg = await withTable(three());
		mergeCells(at(pkg, 1, 0), 'below');
		expect(gridIn(pkg).rows.map((row) => row[0]!.merged)).toEqual([null, 'restart', 'continue']);
		deleteRow(at(pkg, 2, 0));
		// The start stays with nothing continuing it: it is a plain cell again.
		expect(gridIn(pkg).rows.map((row) => row[0]!.merged)).toEqual([null, null]);
		expect(textsOf(pkg).map((row) => row[0])).toEqual(['00', '10|20']);
		expect(gridProblems(gridIn(pkg))).toEqual([]);
		// What was set is read back as it was set.
		setRowHeight(at(pkg, 0, 0), 567, 'exact');
		expect(rowHeightOf(at(pkg, 0, 2))).toEqual({ twips: 567, rule: 'exact' });
		expect(rowHeightOf(at(pkg, 1, 0))).toBeNull();
		expect(columnWidthOf(at(pkg, 0, 1))).toBe(2000);
		setColumnWidth(at(pkg, 0, 1), 2500);
		expect(columnWidthOf(at(pkg, 1, 1))).toBe(2500);
		expect(verticalAlignOf(at(pkg, 0, 0))).toBeNull();
		setVerticalAlign(at(pkg, 0, 1), 'bottom');
		expect(verticalAlignOf(at(pkg, 0, 1))).toBe('bottom');
		expect(spanOfCell(at(pkg, 0, 1))).toBe(1);
		mergeCells(at(pkg, 0, 1), 'right');
		expect(spanOfCell(at(pkg, 0, 1))).toBe(2);
		// A cell found from an element inside it.
		const run = childIn(childIn(at(pkg, 1, 1).cell, NS.w, 'p'), NS.w, 'r');
		expect(cellOfElement(run)?.place).toEqual({ row: 1, start: 1, end: 2 });
		expect(cellOfElement(tablesIn(pkg.xml('word/document.xml'))[0])).toBeNull();
		// A table that does not stand the check before the operation: the operation is refused once it is made.
		// The change is in the tree of this package, which the document throws away; nothing of it is loaded.
		const broken = await withTable(table([[cell(0, 0), cell(0, 1), cell(0, 2)], [cell(1, 0), cell(1, 1)]]));
		expect(() => mergeCells(at(broken, 0, 0), 'right')).toThrow('改过的表格网格不一致：第 2 行的格子覆盖 2 列，网格有 3 列');
		expect(() => insertRow(at(broken, 0, 0), 'below')).toThrow('改过的表格网格不一致：第 3 行的格子覆盖 2 列，网格有 3 列');
		// A table that stands the check is not refused for what an operation made of it.
		const whole = await withTable(three());
		expect(() => mergeCells(at(whole, 0, 0), 'right')).not.toThrow();
	});
});

describe('a part the engine wrote without the declarations of its vocabularies', () => {
	it('declares, on the root, the vocabularies it uses by prefixes Word always writes them with', () => {
		const text = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:drawing><wp:inline><a:graphic><c:chart r:id="rId1"/></a:graphic></wp:inline></w:drawing></w:r></w:p></w:body></w:document>';
		const doc = parseXml(text, 'word/document.xml');
		const chart = elementsIn(doc, NS.c, 'chart')[0]!;
		expect(chart.namespaceURI).toBe('http://schemas.openxmlformats.org/drawingml/2006/chart');
		expect(chart.getAttributeNS(NS.r, 'id')).toBe('rId1');
		const graphic = elementsIn(doc, NS.a, 'graphic')[0]!;
		expect(graphic.namespaceURI).toBe('http://schemas.openxmlformats.org/drawingml/2006/main');
		// A part that declares everything is left as it is.
		const whole = '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body/></w:document>';
		expect(declareDropped(whole)).toBe(whole);
		// A vocabulary declared on one drawing of a part is not declared for the next: each is declared on the root, and what the root declares is not declared twice.
		const twice = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:drawing><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/></w:drawing></w:r></w:p><w:p><w:r><w:drawing><a:graphic/></w:drawing></w:r></w:p></w:body></w:document>';
		const repaired = declareDropped(twice);
		expect(repaired.startsWith('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><w:body>')).toBe(true);
		expect(elementsIn(parseXml(repaired, 'word/document.xml'), NS.a, 'graphic')).toHaveLength(2);
		// A prefix that is no vocabulary of Word is still refused.
		expect(() => parseXml('<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><zz:thing/></w:document>', 'x.xml')).toThrow('XML 无法解析');
	});
});
