import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { beforeAll, describe, expect, it } from 'vitest';
import { DocxPackage } from '../../src/office/docx/package';
import { OfficeHandler } from '../../src/office/legacy-handler';
import { anchorBetween, chartsOn, insertChart, refreshCache, removeChart, seriesFrom, writeChart, type ChartModel } from '../../src/office/xlsx/charts';
import { insertPivot, pivotsOn, refreshPivot, removePivot, writePivot, type PivotLayout } from '../../src/office/xlsx/pivot';
import { recalculateWorkbook, startCore } from '../../src/office/xlsx/recalc';
import { definedNamesOf, freezeOf, mergesOf, sheetsOf } from '../../src/office/xlsx/sheets';
import { compareOoxml, inspectOoxml } from '../../src/office/validate';
import { changedBy, legacyHash, lockStructure, protectLocked, withArrays, withExtension, withLink, withMacro } from '../browser/xlsx-samples';

const DETAIL = '明细';
const SUMMARY = '汇总';
const LOCKED = '锁定';
const NOTES = '说明';
const DETAIL_PART = 'xl/worksheets/sheet1.xml';
const LOCKED_PART = 'xl/worksheets/sheet4.xml';

const fixture = (name: string): Uint8Array => new Uint8Array(readFileSync(join(import.meta.dirname, '../fixtures/source', name)));
const flat = (pkg: DocxPackage, part: string): string => pkg.text(part).replace(/\s*\n\s*/g, '');
/** The workbook as the engine's own core writes it after a recalculation: the path "recalculate all" takes. */
const throughCore = async (bytes: Uint8Array): Promise<DocxPackage> => DocxPackage.open(recalculateWorkbook(bytes).bytes);
const REPORT: PivotLayout = { filters: [], columns: [1], rows: [0], values: [{ field: 4, aggregate: 'sum' }] };
const NOTHING: PivotLayout = { filters: [], columns: [], rows: [], values: [] };
const SOURCE = { sheet: DETAIL, area: { first: { column: 1, row: 1 }, last: { column: 5, row: 5 } } };
const modelOf = (pkg: DocxPackage): ChartModel => ({
	kind: 'bar',
	title: '销量',
	legend: 'r',
	categoryAxis: '地区',
	valueAxis: '',
	series: seriesFrom(pkg, DETAIL, { area: SOURCE.area, headerRow: true, categoryColumn: true }),
});

/** A picture on the sheet, its drawing and the image it shows. */
const pictureParts = (pkg: DocxPackage): string[] => [...pkg.parts.keys()].filter((one) => /drawings\/drawing1\.xml$|media\/image1\.png$/.test(one)).sort();

describe('the whole of the workbook gone over again: saved, read apart, and what is kept or refused (chapter 09, X06)', () => {
	beforeAll(async () => {
		await startCore(readFileSync(join(import.meta.dirname, '../../node_modules/@betteroffice/xlsx/dist/generated/xlsx_wasm_bg.wasm')).buffer);
	});

	it('X06.1 the regression workbook keeps, through the engine\'s core, its sheets by id and in order, the hidden one, the named ranges, the picture, the frozen pane, the merged heading and the formulas; and the protection of a sheet and of the structure as they were', async () => {
		const before = await DocxPackage.open(fixture('回归.xlsx'));
		const after = await throughCore(fixture('回归.xlsx'));
		// Sheets by id, in order, each leading to the part it led to; the last one hidden.
		const told = (pkg: DocxPackage): unknown => sheetsOf(pkg).map((one) => [one.id, one.name, one.state, one.part]);
		expect(told(after)).toEqual(told(before));
		expect(told(after)).toEqual([
			[1, DETAIL, 'visible', DETAIL_PART],
			[2, SUMMARY, 'visible', 'xl/worksheets/sheet2.xml'],
			[3, NOTES, 'visible', 'xl/worksheets/sheet3.xml'],
			[4, LOCKED, 'visible', LOCKED_PART],
			[5, '隐藏', 'hidden', 'xl/worksheets/sheet5.xml'],
		]);
		// The named ranges, what they name, and the picture with its drawing and its relationship from the sheet.
		expect(definedNamesOf(after).map((one) => [one.name, one.refersTo, one.localSheet])).toEqual(definedNamesOf(before).map((one) => [one.name, one.refersTo, one.localSheet]));
		expect(definedNamesOf(after).map((one) => [one.name, one.refersTo])).toEqual([
			['总额', "'汇总'!$B$2"],
			['销量', "'明细'!$A$1:$E$5"],
		]);
		expect(pictureParts(after)).toEqual(pictureParts(before));
		expect(flat(after, 'xl/worksheets/_rels/sheet2.xml.rels')).toBe(flat(before, 'xl/worksheets/_rels/sheet2.xml.rels'));
		expect(flat(after, 'xl/drawings/drawing1.xml')).toContain('<xdr:pic>');
		// The frozen first row and column, the merged heading, the formulas with their results.
		const docOf = (pkg: DocxPackage, part: string): ReturnType<DocxPackage['xml']> => pkg.xml(part);
		expect(freezeOf(docOf(after, DETAIL_PART)!)).toEqual(freezeOf(docOf(before, DETAIL_PART)!));
		expect(freezeOf(docOf(after, DETAIL_PART)!)).toEqual({ columns: 1, rows: 1 });
		expect(mergesOf(docOf(after, 'xl/worksheets/sheet2.xml')!)).toEqual(mergesOf(docOf(before, 'xl/worksheets/sheet2.xml')!));
		expect(mergesOf(docOf(after, 'xl/worksheets/sheet2.xml')!)).toEqual([{ first: { column: 1, row: 1 }, last: { column: 3, row: 1 } }]);
		for (const [part, formula, value] of [
			[DETAIL_PART, 'C2*D2', '20'],
			[DETAIL_PART, 'C5*D5', '10'],
			['xl/worksheets/sheet2.xml', 'SUM(明细!E2:E5)', '65'],
		] as const) {
			expect(flat(after, part)).toContain(`<f>${formula}</f><v>${value}</v>`);
		}
		// A sheet protected with a made-up word, and the one cell on it left open: kept as they were, on every sheet the others have none.
		const protectedBefore = await DocxPackage.open(await changedBy(fixture('回归.xlsx'), protectLocked));
		const protectedAfter = await throughCore(await changedBy(fixture('回归.xlsx'), protectLocked));
		const protection = (pkg: DocxPackage): Array<string | null> => sheetsOf(pkg).map((one) => pkg.text(one.part).match(/<sheetProtection[^>]*>/)?.[0] ?? null);
		expect(protection(protectedAfter)).toEqual(protection(protectedBefore));
		expect(protection(protectedAfter)).toEqual([null, null, null, `<sheetProtection password="${legacyHash(['test', '1234'].join(''))}" sheet="1" objects="1" scenarios="1"/>`, null]);
		// The cell left open keeps its style, the one that says it is not locked.
		const styles = flat(protectedAfter, 'xl/styles.xml');
		const open = flat(protectedAfter, LOCKED_PART).match(/<c r="B2" s="(\d+)"/)?.[1];
		expect(open).toBeDefined();
		expect(styles.match(new RegExp(`<xf [^>]*applyProtection="1"[^>]*>(?:(?!</xf>).)*?<protection locked="0"/>`))).not.toBeNull();
		// The structure locked: kept too.
		const lockedBefore = await DocxPackage.open(await changedBy(fixture('回归.xlsx'), lockStructure));
		const lockedAfter = await throughCore(await changedBy(fixture('回归.xlsx'), lockStructure));
		const structure = (pkg: DocxPackage): string | null | undefined => pkg.text('xl/workbook.xml').match(/<workbookProtection[^>]*>/)?.[0];
		expect(structure(lockedAfter)).toBe(structure(lockedBefore));
		expect(structure(lockedAfter)).toBe(`<workbookProtection workbookPassword="${legacyHash(['test', '1234'].join(''))}" lockStructure="1"/>`);
		expect(structure(protectedAfter)).toBeUndefined();
	});

	it('X06.2 what the workbook has that is not its own or not of its first days is kept through a recalculation: a link to a workbook outside with its parts and the formula that reads it, formulas that fill several cells, and extensions no one here reads', async () => {
		// The link: its two parts, its registration in the workbook, the formula and the result the file stored — the outside workbook is not read.
		const linked = await throughCore(await changedBy(fixture('销量.xlsx'), withLink));
		expect([...linked.parts.keys()].filter((one) => /external/.test(one)).sort()).toEqual(['xl/externalLinks/_rels/externalLink1.xml.rels', 'xl/externalLinks/externalLink1.xml']);
		expect(flat(linked, 'xl/workbook.xml')).toMatch(/<externalReferences><externalReference r:id="rId\d+"\/><\/externalReferences>/);
		expect(flat(linked, 'xl/_rels/workbook.xml.rels')).toContain('relationships/externalLink" Target="externalLinks/externalLink1.xml"');
		expect(flat(linked, 'xl/externalLinks/_rels/externalLink1.xml.rels')).toContain('Target="file:///C:\\data\\outside.xlsx" TargetMode="External"');
		expect(flat(linked, DETAIL_PART)).toContain('<c r="F12"><f>[1]Sheet1!$A$1</f><v>7</v></c>');
		expect(flat(linked, DETAIL_PART)).toContain('<c r="G12"><f>F12*2</f><v>14</v></c>');
		expect(flat(linked, 'xl/externalLinks/externalLink1.xml')).toContain('<cell r="A1"><v>7</v></cell>');
		// Formulas that fill several cells keep what they fill and the formula only in the first cell.
		const arrays = await throughCore(await changedBy(fixture('销量.xlsx'), withArrays));
		const sheet = flat(arrays, DETAIL_PART);
		expect(sheet).toMatch(/<c r="H8"><f t="array" ref="H8">SUM\(IF\(\(A2:A5=&quot;华东&quot;\)\*\(B2:B5=&quot;笔&quot;\),C2:C5\*D2:D5,0\)\)<\/f><v>\d+(\.\d+)?<\/v><\/c>/);
		expect(sheet).toMatch(/<c r="G12" t="str"><f t="array" ref="G12:G13">(_xlfn\._xlws\.)?SORT\(A2:A3\)<\/f><v>[^<]+<\/v><\/c>/);
		// The other cell of the two keeps its value and has no formula of its own — as a stored result or as text written in the cell.
		const second = sheet.match(/<c r="G13"[^>]*>.*?<\/c>/)?.[0] ?? '';
		expect([second.includes('<f'), /^(?:<v>[^<]+<\/v>|<is><t[^>]*>[^<]+<\/t><\/is>)$/.test(second.replace(/^<c r="G13"[^>]*>/, '').replace(/<\/c>$/, ''))]).toEqual([false, true]);
		// The extensions: a conditional format of a newer kind, and a block no one reads on the sheet and one on the workbook.
		const extended = await throughCore(await changedBy(fixture('销量.xlsx'), withExtension));
		for (const kept of ['uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"', '<x14:conditionalFormatting', '<xm:sqref>B2:B5</xm:sqref>', 'uri="{11111111-2222-3333-4444-555555555555}"', 'KEEP-SHEET']) {
			expect(flat(extended, DETAIL_PART)).toContain(kept);
		}
		for (const kept of ['uri="{66666666-7777-8888-9999-000000000000}"', 'KEEP-BOOK']) expect(flat(extended, 'xl/workbook.xml')).toContain(kept);
	});

	it('X06.2 a workbook with a macro in it is told by its container, is not opened for editing or for viewing, and may not be written back over a plain one', async () => {
		const plain = fixture('销量.xlsx');
		const macro = await changedBy(plain, withMacro);
		const plainInfo = await inspectOoxml(plain, 'xlsx');
		const macroInfo = await inspectOoxml(macro, 'xlsx');
		expect([plainInfo.macro, macroInfo.macro, macroInfo.encrypted]).toEqual([false, true, false]);
		expect([...macroInfo.parts.keys()]).toContain('xl/vbaProject.bin');
		expect(compareOoxml(plainInfo, macroInfo).problems).toContain('候选文件已加密或启用宏');
		// Said before anything is opened: the editor is not made for it, and the macro is not run.
		const handler = new OfficeHandler('xlsx');
		const file = { id: 'a', path: 'vault/销量.xlsm', format: 'xlsx', bytes: macro, hash: 'h' } as Parameters<typeof handler.edit>[0];
		const ctx = { host: null, signal: new AbortController().signal, warn: () => undefined } as unknown as Parameters<typeof handler.edit>[1];
		await expect(handler.edit(file, ctx, () => undefined)).rejects.toMatchObject({ code: 'unsupported', message: '宏格式默认不编辑：保存可能丢失宏或触发外部代码' });
		await expect(handler.preview(file, ctx)).rejects.toMatchObject({ code: 'unsupported', message: '宏格式默认不打开，以避免执行宏或丢失代码' });
	});

	it('X06.3 a sheet that is protected is not written to by the operations that change a whole sheet — refreshing, laying out again or taking away a pivot table on it, changing or taking away a chart on it: each is refused before anything is written, and the protection is as it was', async () => {
		// A chart and a pivot table on the sheet while it may still be changed; then it is protected.
		const setup = async (): Promise<Uint8Array> => {
			const pkg = await DocxPackage.open(fixture('回归.xlsx'));
			insertChart(pkg, { sheet: LOCKED, model: modelOf(pkg), anchor: anchorBetween({ column: 7, row: 1 }, { column: 11, row: 9 }) });
			const pivot = insertPivot(pkg, { sheet: LOCKED, name: '', at: { column: 1, row: 5 }, source: SOURCE, layout: NOTHING });
			writePivot(pkg, pivot, { sheet: LOCKED, name: pivot.name, at: { column: 1, row: 5 }, source: SOURCE, layout: REPORT });
			return new Uint8Array(await pkg.bytes());
		};
		const pkg = await DocxPackage.open(await changedBy(await setup(), protectLocked));
		const chart = chartsOn(pkg, LOCKED)[0]!;
		const pivot = pivotsOn(pkg, LOCKED)[0]!;
		expect([chart.model?.kind, pivot.layout]).toEqual(['bar', REPORT]);
		const kept = [...pkg.parts.keys()].sort().map((one) => `${one}\u0000${pkg.text(one)}`).join('\n');
		const refused = (run: () => unknown, why: string): void => expect(run).toThrow(why);
		// Pivot tables.
		refused(() => refreshPivot(pkg, pivot), '受保护');
		refused(() => writePivot(pkg, pivot, { sheet: LOCKED, name: pivot.name, at: pivot.at, source: SOURCE, layout: { ...NOTHING, rows: [0], values: [{ field: 4, aggregate: 'sum' }] } }), '受保护');
		refused(() => removePivot(pkg, pivot), '受保护');
		refused(() => insertPivot(pkg, { sheet: LOCKED, name: '', at: { column: 1, row: 12 }, source: SOURCE, layout: NOTHING }), '受保护');
		// Charts.
		refused(() => writeChart(pkg, LOCKED, chart, { ...chart.model!, title: '改了' }), '受保护');
		refused(() => removeChart(pkg, LOCKED, chart), '受保护');
		refused(() => insertChart(pkg, { sheet: LOCKED, model: chart.model!, anchor: anchorBetween({ column: 1, row: 12 }, { column: 5, row: 20 }) }), '受保护');
		// Nothing was written: every part as it was, the protection with it.
		expect([...pkg.parts.keys()].sort().map((one) => `${one}\u0000${pkg.text(one)}`).join('\n')).toBe(kept);
		expect(flat(pkg, LOCKED_PART)).toContain(`<sheetProtection password="${legacyHash(['test', '1234'].join(''))}" sheet="1" objects="1" scenarios="1"/>`);
		// The cache of a chart follows cells on other sheets: that is no change to the sheet it stands on, and goes on.
		expect(refreshCache(pkg, chart)).toBeNull();
	});
});
