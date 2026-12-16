import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { beforeAll, describe, expect, it } from 'vitest';
import { DocxPackage } from '../../src/office/docx/package';
import { readCells, writeCells } from '../../src/office/xlsx/sheet-cells';
import { shiftInWorkbook } from '../../src/office/xlsx/sheets';
import { copySheet, deleteSheet } from '../../src/office/xlsx/structure';
import { PIVOT_STALE, adoptCopiedPivots, allPivots, cacheRecords, gridOf, insertPivot, movePivotSources, pivotAt, pivotsOn, pruneCaches, readSource, refreshPivot, removePivot, shiftProblem, shiftReports, sourceProblem, staleOf, writePivot, type PivotData, type PivotLayout, type SheetPivot } from '../../src/office/xlsx/pivot';
import { recalculateWorkbook, startCore } from '../../src/office/xlsx/recalc';

const DETAIL = '明细';
const SUMMARY = '汇总';
const SUMMARY_PART = 'xl/worksheets/sheet2.xml';
const SOURCE = { sheet: DETAIL, area: { first: { column: 1, row: 1 }, last: { column: 5, row: 5 } } };
const AT = { column: 1, row: 5 };
/** 地区 on rows, 产品 on columns, 金额 added up. */
const REPORT: PivotLayout = { filters: [], columns: [1], rows: [0], values: [{ field: 4, aggregate: 'sum' }] };
const NOTHING: PivotLayout = { filters: [], columns: [], rows: [], values: [] };
const CACHE = 'xl/pivotCache/pivotCacheDefinition1.xml';
const RECORDS = 'xl/pivotCache/pivotCacheRecords1.xml';
const TABLE = 'xl/pivotTables/pivotTable1.xml';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

async function sample(): Promise<DocxPackage> {
	return DocxPackage.open(new Uint8Array(readFileSync(join(import.meta.dirname, '../fixtures/source/销量.xlsx'))));
}
const flat = (pkg: DocxPackage, part: string): string => pkg.text(part).replace(/>\s+</g, '><').replace(/^<\?xml[^>]*>/, '');
const types = (pkg: DocxPackage): string[] => [...pkg.text('[Content_Types].xml').matchAll(/PartName="([^"]+)"[^>]*ContentType="([^"]+)"/g)].map((one) => `${one[1]} ${one[2]?.replace('application/vnd.openxmlformats-officedocument.', '')}`);
type Shown = Array<Array<string | null>>;
/** What a sheet shows in a rectangle, as texts, from 1. */
const shown = (pkg: DocxPackage, sheet: string, from: { column: number; row: number }, size: { columns: number; rows: number }): Shown =>
	readCells(pkg, sheet, from, size).map((line) => line.map((one) => (one === null ? null : String(one))));
const shownOf = (grid: ReturnType<typeof gridOf>): Shown => grid.cells.map((line) => line.map((one) => (one === null ? null : String(one))));
const asTexts = (records: ReturnType<typeof readSource>['records']): Shown => records.map((line) => line.map((one) => String(one.kind === 'blank' ? '' : one.kind === 'text' ? one.text : one.kind === 'number' ? one.number : one.kind === 'boolean' ? one.value : '#VALUE!')));

/** Puts a report on the summary sheet from the data, with its layout. */
function made(pkg: DocxPackage, layout: PivotLayout = REPORT, at = AT): SheetPivot {
	const pivot = insertPivot(pkg, { sheet: SUMMARY, name: '', at, source: SOURCE, layout: NOTHING });
	return writePivot(pkg, pivot, { sheet: SUMMARY, name: pivot.name, at, source: SOURCE, layout }).pivot;
}
/** The first table of the summary sheet as the reopened file keeps it. */
const firstOn = (pkg: DocxPackage): SheetPivot => pivotsOn(pkg, SUMMARY)[0]!;

describe('pivot tables in the file (chapter 09, X05)', () => {
	beforeAll(async () => {
		await startCore(readFileSync(join(import.meta.dirname, '../../node_modules/@betteroffice/xlsx/dist/generated/xlsx_wasm_bg.wasm')).buffer);
	});

	it('X05.1 what a report shows from its data and its layout: rows, columns and values, with totals and the grand total; count and average; several fields of each; blanks and a number beside the text written the same', async () => {
		const pkg = await sample();
		const data = readSource(pkg, SOURCE);
		expect(data.fields).toEqual(['地区', '产品', '数量', '单价', '金额']);
		expect(data.records[0]).toEqual([{ kind: 'text', text: '华东' }, { kind: 'text', text: '笔' }, { kind: 'number', number: 2 }, { kind: 'number', number: 10 }, { kind: 'number', number: 20 }]);
		// The handbook's report — 65 in all, 40 for 华东 and 25 for 华北 — with the regions in the order text is read aloud in Chinese, 华北 before 华东.
		const grid = gridOf(data, REPORT);
		expect([grid.rows, grid.columns, grid.headerRows, grid.headerColumns]).toEqual([4, 4, 1, 1]);
		expect(shownOf(grid)).toEqual([
			['求和项:金额', '笔', '纸', '总计'],
			['华北', '10', '15', '25'],
			['华东', '20', '20', '40'],
			['总计', '30', '35', '65'],
		]);
		expect(grid.rowLines).toEqual([{ indexes: [1], kind: 'data' }, { indexes: [0], kind: 'data' }, { indexes: [], kind: 'grand' }]);
		expect(grid.colLines).toEqual([{ indexes: [0], kind: 'data' }, { indexes: [1], kind: 'data' }, { indexes: [], kind: 'grand' }]);
		// How many there are, and the average — of the numbers themselves, not of the averages beside them.
		expect(shownOf(gridOf(data, { ...REPORT, values: [{ field: 4, aggregate: 'count' }] }))).toEqual([
			['计数项:金额', '笔', '纸', '总计'],
			['华北', '1', '1', '2'],
			['华东', '1', '1', '2'],
			['总计', '2', '2', '4'],
		]);
		expect(shownOf(gridOf(data, { ...REPORT, values: [{ field: 4, aggregate: 'average' }] }))).toEqual([
			['平均值项:金额', '笔', '纸', '总计'],
			['华北', '10', '15', '12.5'],
			['华东', '20', '20', '20'],
			['总计', '15', '17.5', '16.25'],
		]);
		// Two fields of rows and no field of columns: each field a column of its own, a value named once on the first line of those under it, and a total
		// under every value that has others under it.
		expect(shownOf(gridOf(data, { ...NOTHING, rows: [0, 1], values: [{ field: 4, aggregate: 'sum' }] }))).toEqual([
			['求和项:金额', null, '求和项:金额'],
			['华北', '笔', '10'],
			[null, '纸', '15'],
			['华北 汇总', null, '25'],
			['华东', '笔', '20'],
			[null, '纸', '20'],
			['华东 汇总', null, '40'],
			['总计', null, '65'],
		]);
		// No field of rows: the one field of values names a line of its own under the columns.
		expect(shownOf(gridOf(data, { ...NOTHING, columns: [1], values: [{ field: 4, aggregate: 'sum' }] }))).toEqual([
			[null, '笔', '纸', '总计'],
			['求和项:金额', '30', '35', '65'],
		]);
		// Two fields of values: a line of their names under the columns, and each line of columns as wide.
		expect(shownOf(gridOf(data, { ...REPORT, values: [{ field: 4, aggregate: 'sum' }, { field: 2, aggregate: 'sum' }] }))).toEqual([
			['值', '笔', null, '纸', null, '总计', null],
			[null, '求和项:金额', '求和项:数量', '求和项:金额', '求和项:数量', '求和项:金额', '求和项:数量'],
			['华北', '10', '1', '15', '3', '25', '4'],
			['华东', '20', '2', '20', '4', '40', '6'],
			['总计', '30', '3', '35', '7', '65', '10'],
		]);
		// A number and the text written the same are two values; a blank is a line of its own, after the others.
		const mixed: PivotData = {
			fields: ['项', '值'],
			records: [
				[{ kind: 'number', number: 2 }, { kind: 'number', number: 1 }],
				[{ kind: 'text', text: '2' }, { kind: 'number', number: 10 }],
				[{ kind: 'blank' }, { kind: 'number', number: 100 }],
			],
		};
		expect(shownOf(gridOf(mixed, { ...NOTHING, rows: [0], values: [{ field: 1, aggregate: 'sum' }] }))).toEqual([
			['求和项:值', '求和项:值'],
			['2', '1'],
			['2', '10'],
			['(空白)', '100'],
			['总计', '111'],
		]);
		// Nothing is shown with no field of values, and one cell is taken.
		expect(gridOf(data, { ...NOTHING, rows: [0] })).toMatchObject({ rows: 1, columns: 1, cells: [[null]] });
	});

	it('X05.1 the data a report is made from is checked: every column named with a text unlike the others, a row of data under the names, on a sheet that is there and open to change', async () => {
		const pkg = await sample();
		expect(sourceProblem(pkg, SOURCE)).toBeNull();
		expect(sourceProblem(pkg, { sheet: '不在', area: SOURCE.area })).toBe('工作簿里没有工作表「不在」');
		expect(sourceProblem(pkg, { sheet: DETAIL, area: { first: { column: 1, row: 1 }, last: { column: 5, row: 1 } } })).toBe('数据区域 A1:E1 只有表头，下面没有数据');
		// Rows at the end of the rectangle that hold nothing are not records.
		expect(sourceProblem(pkg, { sheet: DETAIL, area: { first: { column: 1, row: 1 }, last: { column: 5, row: 9 } } })).toBeNull();
		expect(readSource(pkg, { sheet: DETAIL, area: { first: { column: 1, row: 1 }, last: { column: 5, row: 9 } } }).records).toHaveLength(4);
		expect(sourceProblem(pkg, { sheet: DETAIL, area: { first: { column: 1, row: 2 }, last: { column: 5, row: 5 } } })).toBe('表头必须是文字');
		expect(sourceProblem(pkg, { sheet: DETAIL, area: { first: { column: 1, row: 1 }, last: { column: 6, row: 5 } } })).toBe('表头有空格：每一列都要有名字');
		expect(sourceProblem(pkg, { sheet: DETAIL, area: { first: { column: 0, row: 1 }, last: { column: 5, row: 5 } } })).toBe('数据区域无效');
		// A column named as another is refused; the data beside the first stays.
		writeCells(pkg, DETAIL, { column: 2, row: 1 }, [['地区']]);
		expect(sourceProblem(pkg, SOURCE)).toBe('表头有重名：「地区」');
		const locked = await sample();
		locked.setText('xl/worksheets/sheet1.xml', locked.text('xl/worksheets/sheet1.xml').replace('</sheetData>', '</sheetData><sheetProtection sheet="1"/>'));
		expect(sourceProblem(locked, SOURCE)).toBe('工作表「明细」受保护，它的数据不能作透视表');
	});

	it('X05.3 a pivot table is put on a sheet whole: its cache, its definition, the relationships from the sheet to the definition to the cache to the records, the registration in the workbook, the content types and the cells it shows; it is read back as it was written and kept whole by the engine', async () => {
		const pkg = await sample();
		const pivot = made(pkg);
		expect(pivot).toMatchObject({ sheet: SUMMARY, id: TABLE, name: '透视表1', at: AT, source: SOURCE, fields: ['地区', '产品', '数量', '单价', '金额'], layout: REPORT, stale: null });
		expect(pivot.rect).toEqual({ first: { column: 1, row: 5 }, last: { column: 4, row: 8 } });
		// The sheet leads to the definition, the definition to the cache, the cache to the records; the workbook registers the cache.
		expect(flat(pkg, SUMMARY_PART)).toContain('<pivotTableParts count="1"><pivotTablePart r:id="rId1"/></pivotTableParts>');
		expect(flat(pkg, 'xl/worksheets/_rels/sheet2.xml.rels')).toContain(`Type="${REL}/pivotTable" Target="../pivotTables/pivotTable1.xml"`);
		expect(flat(pkg, 'xl/pivotTables/_rels/pivotTable1.xml.rels')).toContain(`Type="${REL}/pivotCacheDefinition" Target="../pivotCache/pivotCacheDefinition1.xml"`);
		expect(flat(pkg, 'xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels')).toContain(`Type="${REL}/pivotCacheRecords" Target="pivotCacheRecords1.xml"`);
		expect(flat(pkg, 'xl/workbook.xml')).toContain('<calcPr calcId="171027"/><pivotCaches count="1"><pivotCache cacheId="1" r:id="rId7"/></pivotCaches>');
		expect(flat(pkg, 'xl/_rels/workbook.xml.rels')).toContain(`Type="${REL}/pivotCacheDefinition" Target="pivotCache/pivotCacheDefinition1.xml"`);
		expect(types(pkg)).toEqual(expect.arrayContaining(['/xl/pivotCache/pivotCacheDefinition1.xml spreadsheetml.pivotCacheDefinition+xml', '/xl/pivotCache/pivotCacheRecords1.xml spreadsheetml.pivotCacheRecords+xml', '/xl/pivotTables/pivotTable1.xml spreadsheetml.pivotTable+xml']));
		// The cache: where the data is, the fields with what they share, and the records by their places among the shared values.
		const cache = flat(pkg, CACHE);
		expect(cache).toContain('<worksheetSource ref="A1:E5" sheet="明细"/>');
		expect(cache).toContain('<cacheField name="地区" numFmtId="0"><sharedItems count="2"><s v="华东"/><s v="华北"/></sharedItems></cacheField>');
		expect(cache).toContain('<cacheField name="金额" numFmtId="0"><sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1" containsInteger="1" minValue="10" maxValue="20"/></cacheField>');
		expect(flat(pkg, RECORDS)).toBe('<pivotCacheRecords xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" count="4"><r><x v="0"/><x v="0"/><n v="2"/><n v="10"/><n v="20"/></r><r><x v="1"/><x v="1"/><n v="3"/><n v="5"/><n v="15"/></r><r><x v="0"/><x v="1"/><n v="4"/><n v="5"/><n v="20"/></r><r><x v="1"/><x v="0"/><n v="1"/><n v="10"/><n v="10"/></r></pivotCacheRecords>');
		expect(asTexts(cacheRecords(pkg, RECORDS, CACHE))).toEqual(asTexts(readSource(pkg, SOURCE).records));
		// The definition: where the report is, each field with its axis and its items, the lines of rows and of columns, and the field of values.
		const table = flat(pkg, TABLE);
		expect(table).toContain('<location ref="A5:D8" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/>');
		expect(table).toContain('<pivotFields count="5"><pivotField axis="axisRow" showAll="0"><items count="3"><item x="0"/><item x="1"/><item t="default"/></items></pivotField><pivotField axis="axisCol" showAll="0"><items count="3"><item x="0"/><item x="1"/><item t="default"/></items></pivotField><pivotField showAll="0"/><pivotField showAll="0"/><pivotField dataField="1" showAll="0"/></pivotFields>');
		expect(table).toContain('<rowFields count="1"><field x="0"/></rowFields><rowItems count="3"><i><x v="1"/></i><i><x v="0"/></i><i t="grand"><x/></i></rowItems><colFields count="1"><field x="1"/></colFields><colItems count="3"><i><x v="0"/></i><i><x v="1"/></i><i t="grand"><x/></i></colItems><dataFields count="1"><dataField name="求和项:金额" fld="4" subtotal="sum" baseField="0" baseItem="0"/></dataFields>');
		// The cells the report shows, where the definition says.
		expect(shown(pkg, SUMMARY, AT, { columns: 4, rows: 4 })).toEqual([
			['求和项:金额', '笔', '纸', '总计'],
			['华北', '10', '15', '25'],
			['华东', '20', '20', '40'],
			['总计', '30', '35', '65'],
		]);
		// Read again from the file, and the same after the engine opened and wrote it.
		const reopened = await DocxPackage.open(new Uint8Array(await pkg.bytes()));
		expect(pivotsOn(reopened, SUMMARY)).toEqual([pivot]);
		expect(staleOf(reopened, firstOn(reopened))).toBeNull();
		expect(pivotAt(reopened, SUMMARY, { column: 2, row: 6 })?.id).toBe(TABLE);
		expect(pivotAt(reopened, SUMMARY, { column: 2, row: 9 })).toBeNull();
		const through = await DocxPackage.open(recalculateWorkbook(new Uint8Array(await pkg.bytes())).bytes);
		for (const part of [CACHE, RECORDS, TABLE, SUMMARY_PART, 'xl/workbook.xml']) expect(flat(through, part)).toBe(flat(pkg, part));
	});

	it('X05.4 the data changes and the table is said stale; refreshed it shows 65, then 85 and 105 as the handbook has it, and rows and columns exchanged give the same figures', async () => {
		const pkg = await sample();
		const pivot = made(pkg);
		expect(staleOf(pkg, pivot)).toBeNull();
		// C2 is made 4 and the formulas computed: E2 is 40.
		writeCells(pkg, DETAIL, { column: 3, row: 2 }, [[4]]);
		expect(staleOf(pkg, pivot)).toBe(PIVOT_STALE);
		const recomputed = await DocxPackage.open(recalculateWorkbook(new Uint8Array(await pkg.bytes())).bytes);
		const { pivot: first, note } = refreshPivot(recomputed, firstOn(recomputed));
		expect([note, first.stale, staleOf(recomputed, first)]).toEqual([null, null, null]);
		expect(shown(recomputed, SUMMARY, AT, { columns: 4, rows: 4 })).toEqual([
			['求和项:金额', '笔', '纸', '总计'],
			['华北', '10', '15', '25'],
			['华东', '40', '20', '60'],
			['总计', '50', '35', '85'],
		]);
		// A row is added — 华南、笔、2、10、20 — and the data grows to A1:E6: 105.
		writeCells(recomputed, DETAIL, { column: 1, row: 6 }, [['华南', '笔', 2, 10]]);
		recomputed.setText('xl/worksheets/sheet1.xml', recomputed.text('xl/worksheets/sheet1.xml').replace(/(<row r="6"[^>]*>)/, '$1<c r="E6"><f>C6*D6</f><v>20</v></c>'));
		const grown = { sheet: DETAIL, area: { first: { column: 1, row: 1 }, last: { column: 5, row: 6 } } };
		const widened = writePivot(recomputed, first, { sheet: SUMMARY, name: first.name, at: AT, source: grown, layout: REPORT }).pivot;
		expect([widened.rect, staleOf(recomputed, widened)]).toEqual([{ first: { column: 1, row: 5 }, last: { column: 4, row: 9 } }, null]);
		expect(shown(recomputed, SUMMARY, AT, { columns: 4, rows: 5 })).toEqual([
			['求和项:金额', '笔', '纸', '总计'],
			['华北', '10', '15', '25'],
			['华东', '40', '20', '60'],
			['华南', '20', null, '20'],
			['总计', '70', '35', '105'],
		]);
		expect(flat(recomputed, CACHE)).toContain('<worksheetSource ref="A1:E6" sheet="明细"/>');
		expect(flat(recomputed, CACHE)).toContain('recordCount="5"');
		expect(flat(recomputed, RECORDS)).toContain('<pivotCacheRecords xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" count="5">');
		// Rows and columns exchanged: the same figures the other way round.
		const exchanged = writePivot(recomputed, widened, { sheet: SUMMARY, name: first.name, at: AT, source: grown, layout: { ...NOTHING, columns: [0], rows: [1], values: [{ field: 4, aggregate: 'sum' }] } }).pivot;
		expect(exchanged.rect).toEqual({ first: { column: 1, row: 5 }, last: { column: 5, row: 8 } });
		expect(shown(recomputed, SUMMARY, AT, { columns: 5, rows: 4 })).toEqual([
			['求和项:金额', '华北', '华东', '华南', '总计'],
			['笔', '10', '40', '20', '70'],
			['纸', '15', '20', null, '35'],
			['总计', '25', '60', '20', '105'],
		]);
		// A field of the data gone: the report goes on without it and says so; a data that cannot be read makes the table stale.
		const renamed = await sample();
		const plain = made(renamed);
		writeCells(renamed, DETAIL, { column: 5, row: 1 }, [['款']]);
		const { pivot: after, note: lost } = refreshPivot(renamed, plain);
		expect([lost, after.layout, shown(renamed, SUMMARY, AT, { columns: 1, rows: 1 })]).toEqual(['数据里没有这些字段了，已从透视表里去掉：金额', { filters: [], columns: [1], rows: [0], values: [] }, [[null]]]);
		renamed.setText('xl/worksheets/sheet1.xml', renamed.text('xl/worksheets/sheet1.xml').replace(/<c r="A1"[^>]*>.*?<\/c>/, ''));
		expect(staleOf(renamed, after)).toBe('透视表的数据读不到了：表头有空格：每一列都要有名字');
	});

	it('X05.2 where a report may go: not over what a sheet holds, a merged cell or another report, and not where it would grow over them; inside a report no rows or columns are put in or taken away', async () => {
		const pkg = await sample();
		// Over the title of the summary sheet, which is merged, and over its formula.
		expect(() => insertPivot(pkg, { sheet: SUMMARY, name: '', at: { column: 1, row: 1 }, source: SOURCE, layout: NOTHING })).toThrow('透视表要放在 A1，那里有合并单元格');
		expect(() => insertPivot(pkg, { sheet: SUMMARY, name: '', at: { column: 2, row: 2 }, source: SOURCE, layout: NOTHING })).toThrow('透视表要放在 B2，那里已经有内容');
		// Nothing of it is left where it was refused.
		expect([pkg.has(TABLE), allPivots(pkg), flat(pkg, 'xl/workbook.xml').includes('pivotCaches')]).toEqual([false, [], false]);
		// A layout that would grow the report over what stands below it is refused, and the report stays as it was.
		const pivot = made(pkg);
		writeCells(pkg, SUMMARY, { column: 1, row: 9 }, [['另有内容']]);
		expect(() => writePivot(pkg, pivot, { sheet: SUMMARY, name: pivot.name, at: AT, source: SOURCE, layout: { ...NOTHING, rows: [0, 1], values: [{ field: 4, aggregate: 'sum' }] } })).toThrow('透视表要放在 A5:C12，那里已经有内容');
		// A field cannot be in two places.
		expect(() => writePivot(pkg, pivot, { sheet: SUMMARY, name: pivot.name, at: AT, source: SOURCE, layout: { ...REPORT, rows: [0, 1] } })).toThrow('透视表的字段放得不对：每个字段只能放在一个位置');
		expect(shown(pkg, SUMMARY, AT, { columns: 4, rows: 4 })[3]).toEqual(['总计', '30', '35', '65']);
		// Another report over this one is refused; one beside it is made.
		expect(() => insertPivot(pkg, { sheet: SUMMARY, name: '', at: { column: 3, row: 6 }, source: SOURCE, layout: NOTHING })).toThrow('透视表要放在 C6，与另一个透视表重叠');
		const beside = insertPivot(pkg, { sheet: SUMMARY, name: '', at: { column: 6, row: 5 }, source: SOURCE, layout: NOTHING });
		expect([beside.id, beside.name]).toEqual(['xl/pivotTables/pivotTable2.xml', '透视表2']);
		expect(flat(pkg, 'xl/workbook.xml')).toContain('<pivotCaches count="2"><pivotCache cacheId="1" r:id="rId7"/><pivotCache cacheId="2" r:id="rId8"/></pivotCaches>');
		expect(() => writePivot(pkg, beside, { sheet: SUMMARY, name: beside.name, at: { column: 2, row: 5 }, source: SOURCE, layout: REPORT })).toThrow('透视表要放在 B5:E8，与另一个透视表重叠');
		// Inside a report nothing is put in or taken away; above it rows only move it.
		expect(shiftProblem(pkg, SUMMARY, { kind: 'rows', at: 6, count: 1 })).toBe('透视表「透视表1」占着 A5:D8：不能在它里面插入或删除行。要改这里的行，先删除透视表');
		expect(shiftProblem(pkg, SUMMARY, { kind: 'rows', at: 5, count: 1 })).toBeNull();
		expect(shiftProblem(pkg, SUMMARY, { kind: 'columns', at: 2, count: -1 })).toBe('透视表「透视表1」占着 A5:D8：不能在它里面插入或删除列。要改这里的列，先删除透视表');
		expect(shiftProblem(pkg, SUMMARY, { kind: 'columns', at: 9, count: -2 })).toBeNull();
		// A data on a sheet the file does not have is refused before anything is written.
		expect(() => insertPivot(pkg, { sheet: SUMMARY, name: '', at: { column: 1, row: 12 }, source: { sheet: '不在', area: SOURCE.area }, layout: NOTHING })).toThrow('工作簿里没有工作表「不在」');
	});

	it('X05.3 a report is taken away whole with its cache once no table goes on with it; a copied sheet gets tables of their own; a deleted sheet takes its tables and what they alone used', async () => {
		const pkg = await sample();
		const first = made(pkg);
		const second = made(pkg, REPORT, { column: 6, row: 5 });
		removePivot(pkg, second);
		expect([pkg.has('xl/pivotTables/pivotTable2.xml'), pkg.has('xl/pivotCache/pivotCacheDefinition2.xml'), pkg.has('xl/pivotTables/_rels/pivotTable2.xml.rels'), flat(pkg, 'xl/workbook.xml').includes('cacheId="2"')]).toEqual([false, false, false, false]);
		expect(shown(pkg, SUMMARY, { column: 6, row: 5 }, { columns: 4, rows: 4 })).toEqual([
			[null, null, null, null],
			[null, null, null, null],
			[null, null, null, null],
			[null, null, null, null],
		]);
		expect(pivotsOn(pkg, SUMMARY).map((one) => one.id)).toEqual([TABLE]);
		removePivot(pkg, first);
		for (const part of [TABLE, 'xl/pivotTables/_rels/pivotTable1.xml.rels', CACHE, RECORDS, 'xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels', 'xl/worksheets/_rels/sheet2.xml.rels']) expect(pkg.has(part)).toBe(false);
		expect([flat(pkg, 'xl/workbook.xml').includes('pivotCaches'), flat(pkg, SUMMARY_PART).includes('pivotTable'), types(pkg).some((one) => /pivot/.test(one)), allPivots(pkg)]).toEqual([false, false, false, []]);
		expect(shown(pkg, SUMMARY, AT, { columns: 4, rows: 4 })[0]).toEqual([null, null, null, null]);
		// The summary sheet is copied: its table is the copy's own, under a name of its own and with a cache of its own.
		const book = await sample();
		made(book);
		copySheet(book, SUMMARY, '汇总 副本', 2);
		adoptCopiedPivots(book, '汇总 副本');
		expect(allPivots(book).map((one) => [one.sheet, one.name, one.id])).toEqual([
			[SUMMARY, '透视表1', TABLE],
			['汇总 副本', '透视表2', 'xl/pivotTables/pivotTable2.xml'],
		]);
		expect(book.relationshipsOfType('xl/pivotTables/pivotTable2.xml', `${REL}/pivotCacheDefinition`).map((one) => one.target)).toEqual(['../pivotCache/pivotCacheDefinition2.xml']);
		expect([flat(book, 'xl/pivotTables/pivotTable2.xml').match(/cacheId="(\d+)"/)?.[1], flat(book, 'xl/workbook.xml').match(/<pivotCaches[^>]*>.*?<\/pivotCaches>/)?.[0]?.match(/cacheId="\d+"/g)]).toEqual(['2', ['cacheId="1"', 'cacheId="2"']]);
		expect(shown(book, '汇总 副本', AT, { columns: 4, rows: 4 })[3]).toEqual(['总计', '30', '35', '65']);
		// The original sheet goes: its table and its cache go with it; the copy keeps its own.
		deleteSheet(book, SUMMARY);
		pruneCaches(book);
		expect([allPivots(book).map((one) => [one.sheet, one.name]), book.has(TABLE), book.has(CACHE), book.has(RECORDS)]).toEqual([[['汇总 副本', '透视表2']], false, false, false]);
		expect([book.has('xl/pivotCache/pivotCacheDefinition2.xml'), flat(book, 'xl/workbook.xml').match(/<pivotCaches[^>]*>.*?<\/pivotCaches>/)?.[0]?.match(/cacheId="\d+"/g), flat(book, 'xl/workbook.xml').match(/<pivotCaches count="\d+"/)?.[0]]).toEqual([true, ['cacheId="2"'], '<pivotCaches count="1"']);
	});

	it('X05.4 the data of the caches moves with rows or columns put in above or at the left of it, as a formula naming the rectangle would; the report moves with rows put in above it', async () => {
		const pkg = await sample();
		const pivot = made(pkg);
		// A row put in above the data: the data is read from A1:E6.
		shiftInWorkbook(pkg, DETAIL, { kind: 'rows', at: 2, count: 1 });
		movePivotSources(pkg, DETAIL, { kind: 'rows', at: 2, count: 1 });
		expect(flat(pkg, CACHE)).toContain('<worksheetSource ref="A1:E6" sheet="明细"/>');
		// Rows put in above the report on its own sheet move it down, and its definition says where it is now.
		shiftInWorkbook(pkg, SUMMARY, { kind: 'rows', at: 4, count: 2 });
		shiftReports(pkg, SUMMARY, { kind: 'rows', at: 4, count: 2 });
		expect(flat(pkg, TABLE)).toContain('<location ref="A7:D10"');
		expect(pivotsOn(pkg, SUMMARY)[0]?.rect).toEqual({ first: { column: 1, row: 7 }, last: { column: 4, row: 10 } });
		expect(shown(pkg, SUMMARY, { column: 1, row: 7 }, { columns: 4, rows: 4 })[3]).toEqual(['总计', '30', '35', '65']);
		expect(pivot.rect).toEqual({ first: { column: 1, row: 5 }, last: { column: 4, row: 8 } });
		// A column taken away at the left of the data: the data is read from A1:D6, one column narrower at its right.
		shiftInWorkbook(pkg, DETAIL, { kind: 'columns', at: 2, count: -1 });
		movePivotSources(pkg, DETAIL, { kind: 'columns', at: 2, count: -1 });
		expect(flat(pkg, CACHE)).toContain('<worksheetSource ref="A1:D6" sheet="明细"/>');
	});

	it('X05.4 a refresh on data that cannot be read writes nothing and says why; where other tables go on with a cache, refreshing one rewrites the cache for them all and says they are to be refreshed each', async () => {
		const pkg = await sample();
		const pivot = made(pkg);
		// The name of the first column is gone: the refresh is refused and the file is as it was — the cells shown, the table and its cache.
		pkg.setText('xl/worksheets/sheet1.xml', pkg.text('xl/worksheets/sheet1.xml').replace(/<c r="A1"[^>]*>.*?<\/c>/, ''));
		const kept = [SUMMARY_PART, TABLE, RECORDS, CACHE].map((one) => flat(pkg, one));
		expect(() => refreshPivot(pkg, pivot)).toThrow('表头有空格');
		expect([SUMMARY_PART, TABLE, RECORDS, CACHE].map((one) => flat(pkg, one))).toEqual(kept);
		expect(shown(pkg, SUMMARY, AT, { columns: 4, rows: 4 })[3]).toEqual(['总计', '30', '35', '65']);
		// Two tables of one cache — as a file made elsewhere may have them: the second's definition is made to lead to the first's cache.
		const linked = await sample();
		made(linked);
		made(linked, REPORT, { column: 7, row: 5 });
		expect(pivotsOn(linked, SUMMARY).map((other) => other.id)).toEqual(['xl/pivotTables/pivotTable1.xml', 'xl/pivotTables/pivotTable2.xml']);
		const rels = 'xl/pivotTables/_rels/pivotTable2.xml.rels';
		linked.setText(rels, linked.text(rels).replace('pivotCacheDefinition2.xml', 'pivotCacheDefinition1.xml'));
		writeCells(linked, DETAIL, { column: 3, row: 2 }, [[4]]);
		const shared = await DocxPackage.open(recalculateWorkbook(new Uint8Array(await linked.bytes())).bytes);
		const one = pivotAt(shared, SUMMARY, { column: 1, row: 5 })!;
		const two = pivotAt(shared, SUMMARY, { column: 7, row: 5 })!;
		expect(allPivots(shared).map((other) => staleOf(shared, other))).toEqual([PIVOT_STALE, PIVOT_STALE]);
		const { note } = refreshPivot(shared, one);
		expect(note).toBe('与它共用数据的 1 个透视表要各自刷新');
		// The cache holds the new records, so neither table is said stale any more; the second's report is the old one until it is refreshed in its turn.
		expect(flat(shared, RECORDS)).toContain('<r><x v="0"/><x v="0"/><n v="4"/><n v="10"/><n v="40"/></r>');
		expect(allPivots(shared).map((other) => staleOf(shared, other))).toEqual([null, null]);
		expect(shown(shared, SUMMARY, { column: 1, row: 5 }, { columns: 4, rows: 4 })[3]).toEqual(['总计', '50', '35', '85']);
		expect(shown(shared, SUMMARY, { column: 7, row: 5 }, { columns: 4, rows: 4 })[3]).toEqual(['总计', '30', '35', '65']);
		expect(refreshPivot(shared, two).note).toBe('与它共用数据的 1 个透视表要各自刷新');
		expect(shown(shared, SUMMARY, { column: 7, row: 5 }, { columns: 4, rows: 4 })[3]).toEqual(['总计', '50', '35', '85']);
		// The second's definition says the cache it goes on with.
		expect(flat(shared, 'xl/pivotTables/pivotTable2.xml')).toContain('cacheId="1"');
	});
});
