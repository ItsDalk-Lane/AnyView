import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { AppError } from '../../src/core/contracts';
import { DocxPackage, NS, childIn, elementsIn, rootOf, type XmlElement } from '../../src/office/docx/package';
import { ensureParagraphIds } from '../../src/office/docx/normalize';
import { chartsIn, createChart, readChart, removeChart, writeChart, type ChartModel } from '../../src/office/docx/charts';
import { openWorkbook, readCells, type CellValue } from '../../src/office/xlsx/sheet-cells';

const sample = (): Uint8Array => new Uint8Array(readFileSync(join(import.meta.dirname, '../fixtures/source/项目.docx')));
const CHART = 'http://schemas.openxmlformats.org/drawingml/2006/chart';

async function opened(): Promise<DocxPackage> {
	const pkg = await DocxPackage.open(sample());
	ensureParagraphIds(pkg);
	return pkg;
}

/** The numbers the chart part caches for a series. */
const cached = (pkg: DocxPackage, part: string, series: number, local: 'cat' | 'val' | 'tx'): string[] => {
	const element = elementsIn(pkg.xml(part), CHART, 'ser')[series]!;
	const container = childIn(element, CHART, local);
	return elementsIn(container, CHART, 'pt').sort((one, other) => Number(one.getAttribute('idx')) - Number(other.getAttribute('idx'))).map((one) => one.textContent ?? '');
};
const references = (pkg: DocxPackage, part: string): string[] => elementsIn(pkg.xml(part), CHART, 'f').map((one) => one.textContent ?? '');
const workbookCells = async (pkg: DocxPackage, name: string): Promise<CellValue[][]> => readCells(await openWorkbook(pkg.bytesOf(name)!), 'Sheet1', { column: 1, row: 1 }, { columns: 3, rows: 4 });

describe('charts: what a chart shows, the workbook it embeds, and the data written to both (W03)', () => {
	it('reads the sample chart: its kind, title, legend, categories, series, and where its data is kept', async () => {
		const pkg = await opened();
		expect(chartsIn(pkg, 'word/document.xml').map((one) => [one.chartPart, one.docPrId, one.name])).toEqual([['word/charts/chart1.xml', '1001', '图表 1']]);
		const model = readChart(pkg, 'word/charts/chart1.xml');
		expect(model).toEqual({
			kind: 'bar',
			barDirection: 'col',
			title: '季度数量',
			legend: true,
			categories: ['甲', '乙'],
			series: [{ name: '数量', values: [10, 20] }],
			source: { workbook: 'word/embeddings/Microsoft_Excel_Sheet1.xlsx', sheet: 'Sheet1', firstRow: 2, categoriesColumn: 1, headerRow: 1, seriesColumns: [2] },
			readonly: null,
		});
	});

	it('changes a value, and both the cache and the embedded workbook hold it afterwards', async () => {
		const pkg = await opened();
		const model = readChart(pkg, 'word/charts/chart1.xml');
		await writeChart(pkg, 'word/charts/chart1.xml', { ...model, series: [{ name: '数量', values: [10, 35] }] });
		expect(cached(pkg, 'word/charts/chart1.xml', 0, 'val')).toEqual(['10', '35']);
		expect(references(pkg, 'word/charts/chart1.xml')).toEqual(['Sheet1!$B$1', 'Sheet1!$A$2:$A$3', 'Sheet1!$B$2:$B$3']);
		expect(await workbookCells(pkg, 'word/embeddings/Microsoft_Excel_Sheet1.xlsx')).toEqual([
			['类别', '数量', null],
			['甲', 10, null],
			['乙', 35, null],
			[null, null, null],
		]);
		// The title and the legend follow the model.
		await writeChart(pkg, 'word/charts/chart1.xml', { ...model, title: '上半年', legend: false });
		expect(elementsIn(pkg.xml('word/charts/chart1.xml'), 'http://schemas.openxmlformats.org/drawingml/2006/main', 't')[0]!.textContent).toBe('上半年');
		expect(elementsIn(pkg.xml('word/charts/chart1.xml'), CHART, 'legend')).toHaveLength(0);
		expect(elementsIn(pkg.xml('word/charts/chart1.xml'), CHART, 'title')).toHaveLength(1);
		await writeChart(pkg, 'word/charts/chart1.xml', { ...model, title: '' });
		expect(elementsIn(pkg.xml('word/charts/chart1.xml'), CHART, 'title')).toHaveLength(0);
		expect(elementsIn(pkg.xml('word/charts/chart1.xml'), CHART, 'autoTitleDeleted')[0]!.getAttribute('val')).toBe('1');
	});

	it('grows and shrinks the data: references, point counts, and the workbook rows go with the categories', async () => {
		const pkg = await opened();
		const model = readChart(pkg, 'word/charts/chart1.xml');
		await writeChart(pkg, 'word/charts/chart1.xml', { ...model, categories: ['甲', '乙', '丙'], series: [{ name: '数量', values: [10, 20, 30] }] });
		expect(references(pkg, 'word/charts/chart1.xml')).toEqual(['Sheet1!$B$1', 'Sheet1!$A$2:$A$4', 'Sheet1!$B$2:$B$4']);
		expect(cached(pkg, 'word/charts/chart1.xml', 0, 'cat')).toEqual(['甲', '乙', '丙']);
		expect(elementsIn(pkg.xml('word/charts/chart1.xml'), CHART, 'ptCount').map((one) => one.getAttribute('val'))).toEqual(['1', '3', '3']);
		expect((await workbookCells(pkg, 'word/embeddings/Microsoft_Excel_Sheet1.xlsx'))[3]).toEqual(['丙', 30, null]);
		// Shrunk again: the reference ends where the data ends, and the row that went is empty.
		await writeChart(pkg, 'word/charts/chart1.xml', { ...model, categories: ['甲'] });
		expect(references(pkg, 'word/charts/chart1.xml')).toEqual(['Sheet1!$B$1', 'Sheet1!$A$2:$A$2', 'Sheet1!$B$2:$B$2']);
		expect((await workbookCells(pkg, 'word/embeddings/Microsoft_Excel_Sheet1.xlsx'))).toEqual([
			['类别', '数量', null],
			['甲', 10, null],
			[null, null, null],
			[null, null, null],
		]);
	});

	it('adds a series with a reference and a column of its own, and leaves a missing value a gap rather than a zero', async () => {
		const pkg = await opened();
		const model = readChart(pkg, 'word/charts/chart1.xml');
		await writeChart(pkg, 'word/charts/chart1.xml', {
			...model,
			series: [
				{ name: '数量', values: [10, null] },
				{ name: '计划', values: [5, 7] },
			],
		});
		const chart = pkg.xml('word/charts/chart1.xml')!;
		const series = elementsIn(chart, CHART, 'ser');
		expect(series).toHaveLength(2);
		expect(series.map((one) => childIn(one, CHART, 'idx')!.getAttribute('val'))).toEqual(['0', '1']);
		expect(references(pkg, 'word/charts/chart1.xml')).toEqual(['Sheet1!$B$1', 'Sheet1!$A$2:$A$3', 'Sheet1!$B$2:$B$3', 'Sheet1!$C$1', 'Sheet1!$A$2:$A$3', 'Sheet1!$C$2:$C$3']);
		// The first series' second point is missing: no point stands for it, and the cell is empty.
		expect(cached(pkg, 'word/charts/chart1.xml', 0, 'val')).toEqual(['10']);
		expect(cached(pkg, 'word/charts/chart1.xml', 1, 'val')).toEqual(['5', '7']);
		expect(await workbookCells(pkg, 'word/embeddings/Microsoft_Excel_Sheet1.xlsx')).toEqual([
			['类别', '数量', '计划'],
			['甲', 10, 5],
			['乙', null, 7],
			[null, null, null],
		]);
		// Read back, the model says the same.
		const again = readChart(pkg, 'word/charts/chart1.xml');
		expect(again.series).toEqual([
			{ name: '数量', values: [10, null] },
			{ name: '计划', values: [5, 7] },
		]);
		expect(again.source?.seriesColumns).toEqual([2, 3]);
		// A series taken away goes with its points.
		await writeChart(pkg, 'word/charts/chart1.xml', { ...again, series: [again.series[1]!] });
		expect(elementsIn(pkg.xml('word/charts/chart1.xml'), CHART, 'ser')).toHaveLength(1);
		expect(cached(pkg, 'word/charts/chart1.xml', 0, 'val')).toEqual(['5', '7']);
		// A pie chart holds one series.
		await expect(writeChart(pkg, 'word/charts/chart1.xml', { ...again, kind: 'pie' })).rejects.toThrow('饼图只能有一个系列');
	});

	it('makes a new chart of each kind, with a workbook of its own and a paragraph that shows it', async () => {
		const pkg = await opened();
		const doc = pkg.xml('word/document.xml')!;
		const picture = elementsIn(doc, NS.w, 'drawing')[0]!;
		const anchor = { part: 'word/document.xml', paragraph: picture.parentNode!.parentNode as XmlElement };
		const model: ChartModel = { kind: 'line', barDirection: 'col', title: '两条线', legend: true, categories: ['一', '二', '三'], series: [{ name: '甲', values: [1, 2, 3] }, { name: '乙', values: [3, null, 1] }], source: null, readonly: null };
		const created = await createChart(pkg, { ...anchor, model, name: '折线图' });
		expect(created.chartPart).toBe('word/charts/chart2.xml');
		expect(created.docPrId).toBe('2');
		expect(created.paragraph.previousSibling).toBe(anchor.paragraph);
		expect(pkg.has('word/embeddings/Microsoft_Excel_Sheet2.xlsx')).toBe(true);
		expect(pkg.text('word/charts/_rels/chart2.xml.rels')).toContain('../embeddings/Microsoft_Excel_Sheet2.xlsx');
		expect(pkg.relationshipsOfType('word/document.xml', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart').map((one) => one.target)).toEqual(['charts/chart1.xml', 'charts/chart2.xml']);
		expect(pkg.text('[Content_Types].xml')).toContain('/word/charts/chart2.xml');
		const read = readChart(pkg, 'word/charts/chart2.xml');
		expect(read.kind).toBe('line');
		expect(read.series.map((one) => one.name)).toEqual(['甲', '乙']);
		expect(read.categories).toEqual(['一', '二', '三']);
		expect(read.source?.workbook).toBe('word/embeddings/Microsoft_Excel_Sheet2.xlsx');
		const cells = await openWorkbook(pkg.bytesOf('word/embeddings/Microsoft_Excel_Sheet2.xlsx')!);
		expect(readCells(cells, 'Sheet1', { column: 1, row: 1 }, { columns: 3, rows: 4 })).toEqual([
			[null, '甲', '乙'],
			['一', 1, 3],
			['二', 2, null],
			['三', 3, 1],
		]);
		// A pie chart with one series, and never with two.
		const pie = await createChart(pkg, { ...anchor, model: { ...model, kind: 'pie', series: [model.series[0]!] }, name: '饼图' });
		expect(readChart(pkg, pie.chartPart!).kind).toBe('pie');
		expect(elementsIn(pkg.xml(pie.chartPart!), CHART, 'catAx')).toHaveLength(0);
		await expect(createChart(pkg, { ...anchor, model: { ...model, kind: 'pie' }, name: '饼图' })).rejects.toThrow(AppError);
		// Each new chart goes right after the paragraph it was asked for, so the later one comes first.
		expect(chartsIn(pkg, 'word/document.xml').map((one) => one.name)).toEqual(['饼图', '折线图', '图表 1']);
	});

	it('takes a chart away with its part, its workbook and the relationships, when nothing else shows them', async () => {
		const pkg = await opened();
		const doc = pkg.xml('word/document.xml')!;
		const picture = elementsIn(doc, NS.w, 'drawing')[0]!;
		const anchor = { part: 'word/document.xml', paragraph: picture.parentNode!.parentNode as XmlElement };
		const model: ChartModel = { kind: 'line', barDirection: 'col', title: '', legend: true, categories: ['一', '二'], series: [{ name: '甲', values: [1, 2] }], source: null, readonly: null };
		const second = await createChart(pkg, { ...anchor, model, name: '折线图' });
		expect([pkg.has('word/charts/chart2.xml'), pkg.has('word/charts/_rels/chart2.xml.rels'), pkg.has('word/embeddings/Microsoft_Excel_Sheet2.xlsx')]).toEqual([true, true, true]);
		const paragraph = second.paragraph;
		expect(removeChart(pkg, second)).toEqual({ removed: ['word/embeddings/Microsoft_Excel_Sheet2.xlsx', 'word/charts/chart2.xml'] });
		expect([pkg.has('word/charts/chart2.xml'), pkg.has('word/charts/_rels/chart2.xml.rels'), pkg.has('word/embeddings/Microsoft_Excel_Sheet2.xlsx')]).toEqual([false, false, false]);
		expect(pkg.text('[Content_Types].xml')).not.toContain('/word/charts/chart2.xml');
		expect(pkg.relationshipsOfType('word/document.xml', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart').map((one) => one.target)).toEqual(['charts/chart1.xml']);
		// The paragraph the chart was in stays, as an empty one; the chart made first is not touched.
		expect(paragraph.parentNode).not.toBeNull();
		expect(elementsIn(paragraph, NS.w, 'drawing')).toHaveLength(0);
		expect(pkg.has('word/charts/chart1.xml')).toBe(true);
		expect(chartsIn(pkg, 'word/document.xml').map((one) => one.name)).toEqual(['图表 1']);
		expect(removeChart(pkg, chartsIn(pkg, 'word/document.xml')[0]!)).toEqual({ removed: ['word/embeddings/Microsoft_Excel_Sheet1.xlsx', 'word/charts/chart1.xml'] });
		expect([pkg.has('word/charts/chart1.xml'), pkg.has('word/charts/_rels/chart1.xml.rels'), pkg.has('word/embeddings/Microsoft_Excel_Sheet1.xlsx')]).toEqual([false, false, false]);
		expect(chartsIn(pkg, 'word/document.xml')).toEqual([]);
		expect(pkg.relationshipsOfType('word/document.xml', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart')).toEqual([]);
		// The type of the xlsx extension stays for the workbook of a chart that is still in the document: none is, and Word does not miss it.
		expect(pkg.text('[Content_Types].xml')).toContain('Extension="xlsx"');
		// A chart part that another chart still shows is kept: the same part, shown twice.
		const twice = await opened();
		const first = chartsIn(twice, 'word/document.xml')[0]!;
		const copy = first.drawing.parentNode!.parentNode!.cloneNode(true) as XmlElement;
		first.paragraph.parentNode!.insertBefore(copy, first.paragraph.nextSibling);
		const both = chartsIn(twice, 'word/document.xml');
		expect(both.map((one) => one.chartPart)).toEqual(['word/charts/chart1.xml', 'word/charts/chart1.xml']);
		expect(removeChart(twice, both[0]!)).toEqual({ removed: [] });
		expect(twice.has('word/charts/chart1.xml')).toBe(true);
		expect(removeChart(twice, both[1]!).removed).toEqual(['word/embeddings/Microsoft_Excel_Sheet1.xlsx', 'word/charts/chart1.xml']);
	});

	it('says why a chart is shown from its cache only: a workbook that is not embedded, or a reference it cannot read', async () => {
		const pkg = await opened();
		const doc = pkg.xml('word/charts/chart1.xml')!;
		rootOf(doc).removeChild(childIn(rootOf(doc), CHART, 'externalData')!);
		pkg.setXml('word/charts/chart1.xml', doc);
		const outside = readChart(pkg, 'word/charts/chart1.xml');
		expect(outside.source).toBeNull();
		expect(outside.readonly).toContain('外部工作簿');
		// The cache is still what the chart shows.
		expect(outside.series[0]!.values).toEqual([10, 20]);
		const other = await opened();
		const external = other.xml('word/charts/chart1.xml')!;
		for (const formula of elementsIn(external, CHART, 'f')) formula.textContent = `[Book1]${formula.textContent}`;
		other.setXml('word/charts/chart1.xml', external);
		const unreadable = readChart(other, 'word/charts/chart1.xml');
		expect(unreadable.source).toBeNull();
		expect(unreadable.readonly).toContain('无法识别');
	});
});
