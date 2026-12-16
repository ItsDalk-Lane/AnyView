import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { DocxPackage, parseXml } from '../../src/office/docx/package';
import { PALETTES, STALE_REFERENCE, anchorBetween, anchorName, axesPaired, chartById, chartsOn, colored, insertChart, modelProblem, paletteOf, placeChart, readChart, refreshCache, removeChart, seriesFrom, writeChart, type ChartModel } from '../../src/office/xlsx/charts';
import { writeCells } from '../../src/office/xlsx/sheet-cells';

const DETAIL = '明细';
const WHOLE = { first: { column: 1, row: 1 }, last: { column: 5, row: 5 } };
const PLACE = anchorBetween({ column: 7, row: 2 }, { column: 11, row: 10 });

async function sample(): Promise<DocxPackage> {
	return DocxPackage.open(new Uint8Array(readFileSync(join(import.meta.dirname, '../fixtures/source/销量.xlsx'))));
}
const partOf = (pkg: DocxPackage, sheet: string): string => (sheet === DETAIL ? 'xl/worksheets/sheet1.xml' : 'xl/worksheets/sheet2.xml');
const textOf = (pkg: DocxPackage, part: string): string => pkg.text(part);
const flat = (pkg: DocxPackage, part: string): string => textOf(pkg, part).replace(/\n/g, '');
const numbers = (part: string): Array<string | null> => [...part.matchAll(/<c:pt idx="(\d+)"[^>]*><c:v>([^<]*)<\/c:v><\/c:pt>/g)].map((one) => one[2] ?? null);
const types = (pkg: DocxPackage): string[] => [...textOf(pkg, '[Content_Types].xml').matchAll(/PartName="([^"]+)"[^>]*ContentType="([^"]+)"/g)].map((one) => `${one[1]} ${one[2]?.replace('application/vnd.openxmlformats-officedocument.', '')}`);

/** A column chart of the three columns of numbers against the regions, as the dialog makes one. */
const modelOf = (pkg: DocxPackage, kind: ChartModel['kind'] = 'bar'): ChartModel => ({
	kind,
	title: '销量',
	legend: 'r',
	categoryAxis: '地区',
	valueAxis: '',
	series: seriesFrom(pkg, DETAIL, { area: WHOLE, headerRow: true, categoryColumn: true }),
});

describe('charts made, changed and taken away in the file (chapter 09, X04)', () => {
	it('X04.1 a column chart is made from the columns of numbers of a rectangle, against its first column, with its axes paired, and read back as it was written', async () => {
		const pkg = await sample();
		// The column of products is text and makes no series.
		expect(seriesFrom(pkg, DETAIL, { area: WHOLE, headerRow: true, categoryColumn: true })).toEqual([
			{ name: '明细!$C$1', categories: '明细!$A$2:$A$5', values: '明细!$C$2:$C$5', color: null },
			{ name: '明细!$D$1', categories: '明细!$A$2:$A$5', values: '明细!$D$2:$D$5', color: null },
			{ name: '明细!$E$1', categories: '明细!$A$2:$A$5', values: '明细!$E$2:$E$5', color: null },
		]);
		const made = insertChart(pkg, { sheet: DETAIL, model: modelOf(pkg), anchor: PLACE });
		expect(made).toMatchObject({ id: 'xl/drawings/drawing1.xml#0', index: 0, drawing: 'xl/drawings/drawing1.xml', part: 'xl/charts/chart1.xml', name: '图表 1', objectId: 2, stale: null });
		expect(made.anchor).toEqual(PLACE);
		// The sheet leads to the drawing, the drawing to the chart, and each part is of a declared type.
		const leading = flat(pkg, partOf(pkg, DETAIL)).match(/<drawing r:id="([^"]+)"\/>/)?.[1] ?? '';
		expect(leading).not.toBe('');
		expect(textOf(pkg, 'xl/worksheets/_rels/sheet1.xml.rels')).toContain(`Id="${leading}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"`);
		expect(textOf(pkg, 'xl/drawings/_rels/drawing1.xml.rels')).toContain('relationships/chart" Target="../charts/chart1.xml"');
		expect(types(pkg)).toEqual(
			expect.arrayContaining(['/xl/drawings/drawing1.xml drawing+xml', '/xl/charts/chart1.xml drawingml.chart+xml']),
		);
		// The anchor pins the chart from G2 to K10; the frame has an id no other object of the drawing has, and leads to the chart part.
		const drawing = flat(pkg, 'xl/drawings/drawing1.xml');
		expect(drawing).toContain('<xdr:from><xdr:col>6</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>10</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>9</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>');
		expect(drawing).toContain('<xdr:cNvPr id="2" name="图表 1"/>');
		expect(drawing).toContain('<c:chart r:id="rId1"/>');
		// The chart: a column chart whose series refer to the sheet, each with a cache of what the cells hold; two axes that cross each other.
		const chart = flat(pkg, 'xl/charts/chart1.xml');
		expect(chart).toContain('<c:title>');
		expect(chart).toContain('<a:t>销量</a:t>');
		expect(chart).toContain('<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>');
		expect(chart).toContain('<c:f>明细!$E$2:$E$5</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="4"/><c:pt idx="0"><c:v>20</c:v></c:pt><c:pt idx="1"><c:v>15</c:v></c:pt><c:pt idx="2"><c:v>20</c:v></c:pt><c:pt idx="3"><c:v>10</c:v></c:pt></c:numCache>');
		expect(chart).toContain('<c:f>明细!$A$2:$A$5</c:f><c:strCache><c:ptCount val="4"/><c:pt idx="0"><c:v>华东</c:v></c:pt><c:pt idx="1"><c:v>华北</c:v></c:pt>');
		expect(chart).toContain('<c:f>明细!$E$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>金额</c:v></c:pt>');
		expect(chart).toContain('<c:legend><c:legendPos val="r"/>');
		expect(chart).toContain('<a:t>地区</a:t>');
		expect(axesPaired(parseXml(textOf(pkg, 'xl/charts/chart1.xml'), 'chart'))).toBe(true);
		const ids = [...chart.matchAll(/<c:axId val="(\d+)"\/>/g)].map((one) => one[1]);
		expect(ids).toEqual(['111111111', '222222222', '111111111', '222222222']);
		expect([...chart.matchAll(/<c:crossAx val="(\d+)"\/>/g)].map((one) => one[1])).toEqual(['222222222', '111111111']);
		// Read from the file again, the chart is what was written.
		const reopened = await DocxPackage.open(await pkg.bytes());
		const read = chartsOn(reopened, DETAIL);
		expect(read).toHaveLength(1);
		expect(read[0]?.model).toEqual(modelOf(pkg));
		expect(read[0]).toMatchObject({ id: 'xl/drawings/drawing1.xml#0', name: '图表 1', objectId: 2, stale: null, part: 'xl/charts/chart1.xml' });
		expect(read[0]?.anchor).toEqual(PLACE);
		expect(anchorName(PLACE)).toBe('G2:K10');
	});

	it('X04.1 a line chart and a pie chart: the line marks its points, the pie has one series and no axes; a pie of two series is refused before anything is written', async () => {
		const pkg = await sample();
		const line = insertChart(pkg, { sheet: DETAIL, model: modelOf(pkg, 'line'), anchor: PLACE });
		expect(flat(pkg, line.part)).toContain('<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>');
		expect(flat(pkg, line.part)).toContain('<c:marker><c:symbol val="circle"/><c:size val="5"/></c:marker>');
		expect(axesPaired(parseXml(textOf(pkg, line.part), 'chart'))).toBe(true);
		expect(modelProblem(modelOf(pkg, 'pie'))).toBe('饼图只能有一个系列');
		expect(modelProblem({ ...modelOf(pkg), series: [] })).toBe('图表至少要有一个系列');
		expect(modelProblem({ ...modelOf(pkg), series: [{ name: null, categories: null, values: 'E2:E5', color: null }] })).toBe('系列的数值要写成带工作表名的区域，如 明细!$E$2:$E$5');
		expect(chartsOn(pkg, DETAIL)).toHaveLength(1);
		const one = modelOf(pkg, 'pie');
		const pie = insertChart(pkg, { sheet: DETAIL, model: { ...one, series: [one.series[2]!], legend: null, categoryAxis: '', valueAxis: '' }, anchor: anchorBetween({ column: 7, row: 12 }, { column: 11, row: 20 }) });
		const chart = flat(pkg, pie.part);
		expect(chart).toContain('<c:pieChart><c:varyColors val="1"/>');
		expect(chart).not.toContain('<c:catAx');
		expect(chart).not.toContain('Ax');
		expect(chart).not.toContain('<c:legend>');
		expect(chart).toContain('<c:autoTitleDeleted val="0"/>');
		expect(axesPaired(parseXml(textOf(pkg, pie.part), 'chart'))).toBe(true);
		// Both are in the one drawing, each with its own part and relationship, told apart by the place of their anchors.
		expect(chartsOn(pkg, DETAIL).map((one) => [one.id, one.part, one.name, one.objectId, one.model?.kind])).toEqual([
			['xl/drawings/drawing1.xml#0', 'xl/charts/chart1.xml', '图表 1', 2, 'line'],
			['xl/drawings/drawing1.xml#1', 'xl/charts/chart2.xml', '图表 2', 3, 'pie'],
		]);
		expect(textOf(pkg, 'xl/drawings/_rels/drawing1.xml.rels')).toContain('Target="../charts/chart2.xml"');
	});

	it('X04.1 what a chart shows is changed — its kind, title, legend, the titles of its axes, its colours and its data — and what else its part has is kept', async () => {
		const pkg = await sample();
		const made = insertChart(pkg, { sheet: DETAIL, model: modelOf(pkg), anchor: PLACE });
		// What Excel made besides what is changed here stays.
		pkg.setText(made.part, textOf(pkg, made.part).replace('</c:chart>', '<c:dispBlanksAs val="gap"/></c:chart>').replace('<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/><c:dispBlanksAs val="gap"/>', '<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/>').replace('</c:chartSpace>', '<c:printSettings/></c:chartSpace>'));
		const read = chartById(pkg, DETAIL, made.id)!;
		const shown = colored({ ...modelOf(pkg, 'line'), title: '各列对比', legend: 'b', categoryAxis: '区域', valueAxis: '数值', series: modelOf(pkg).series.slice(1) }, 'office');
		const changed = writeChart(pkg, DETAIL, read, shown);
		expect(changed.id).toBe(made.id);
		const chart = flat(pkg, changed.part);
		expect(chart).toContain('<c:lineChart>');
		expect(chart).not.toContain('<c:barChart>');
		expect(chart).toContain('<a:t>各列对比</a:t>');
		expect(chart).toContain('<c:legend><c:legendPos val="b"/>');
		expect(chart).toContain('<a:t>区域</a:t>');
		expect(chart).toContain('<a:t>数值</a:t>');
		expect(chart).toContain('<a:solidFill><a:srgbClr val="4472C4"/></a:solidFill>');
		expect(chart).toContain('<a:srgbClr val="ED7D31"/>');
		expect(chart).toContain('<c:printSettings/>');
		// The series stand together, before what the kind says of them all; and nothing declares a vocabulary twice.
		expect(chart.indexOf('<c:ser>')).toBeLessThan(chart.indexOf('<c:ser><c:idx val="1"/>'));
		expect(chart.indexOf('</c:ser>', chart.indexOf('<c:ser><c:idx val="1"/>'))).toBeLessThan(chart.indexOf('<c:marker val="1"/>'));
		expect(chart).not.toContain('<c:ser xmlns');
		expect(chart).not.toContain('<c:title xmlns');
		expect(chart).not.toContain('<a:solidFill xmlns');
		expect(axesPaired(parseXml(textOf(pkg, changed.part), 'chart'))).toBe(true);
		expect(changed.model).toEqual(shown);
		expect(paletteOf(changed.model!)).toBe('office');
		expect(paletteOf(modelOf(pkg))).toBe('default');
		// Taken back to a column chart with no legend and no colours, its series are the same again.
		const back = writeChart(pkg, DETAIL, changed, { ...modelOf(pkg), legend: null, title: '' });
		expect(flat(pkg, back.part)).toContain('<c:barChart>');
		expect(flat(pkg, back.part)).not.toContain('<c:marker><c:symbol');
		expect(flat(pkg, back.part)).not.toContain('<c:legend>');
		expect(flat(pkg, back.part)).toContain('<c:autoTitleDeleted val="1"/>');
		expect(flat(pkg, back.part)).not.toContain('srgbClr');
		expect(back.model).toEqual({ ...modelOf(pkg), legend: null, title: '' });
		expect(back.stale).toBeNull();
	});

	it('X04.3 the cache follows the cells when it is read again; a reference that names no cells of this workbook keeps its cache and is said to be stale', async () => {
		const pkg = await sample();
		const made = insertChart(pkg, { sheet: DETAIL, model: modelOf(pkg), anchor: PLACE });
		// E2 becomes 40.
		writeCells(pkg, DETAIL, { column: 5, row: 2 }, [[40]]);
		expect(numbers(flat(pkg, made.part))).toContain('20');
		expect(refreshCache(pkg, chartById(pkg, DETAIL, made.id)!)).toBeNull();
		const chart = flat(pkg, made.part);
		expect(chart).toContain("<c:f>明细!$E$2:$E$5</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val=\"4\"/><c:pt idx=\"0\"><c:v>40</c:v></c:pt>");
		// A cell that holds text leaves a gap in its series, not a zero.
		writeCells(pkg, DETAIL, { column: 5, row: 3 }, [['无']]);
		expect(refreshCache(pkg, chartById(pkg, DETAIL, made.id)!)).toBeNull();
		expect(flat(pkg, made.part)).toContain('<c:pt idx="0"><c:v>40</c:v></c:pt><c:pt idx="2"><c:v>20</c:v></c:pt>');
		// A reference into a sheet that is not there: the chart says so, and caches nothing of a reference that is new to its series.
		const away = chartById(pkg, DETAIL, made.id)!;
		const moved = writeChart(pkg, DETAIL, away, { ...away.model!, series: [{ ...away.model!.series[2]!, values: 'Nope!$E$2:$E$5' }] });
		expect(moved.stale).toBe(STALE_REFERENCE);
		expect(readChart(pkg, moved.part)?.stale).toBe(STALE_REFERENCE);
		expect(flat(pkg, moved.part)).toContain('<c:f>Nope!$E$2:$E$5</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="0"/></c:numCache>');
		// What a file cached under such a reference — 7 and 8 — is kept through a change to the chart and through reading its cells again.
		const empty = '<c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="0"/></c:numCache>';
		pkg.setText(moved.part, textOf(pkg, moved.part).replace(empty, '<c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="2"/><c:pt idx="0"><c:v>7</c:v></c:pt><c:pt idx="1"><c:v>8</c:v></c:pt></c:numCache>'));
		const titled = writeChart(pkg, DETAIL, moved, { ...moved.model!, title: '别处' });
		expect(refreshCache(pkg, titled)).toBe(STALE_REFERENCE);
		expect(flat(pkg, titled.part)).toContain('<c:f>Nope!$E$2:$E$5</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="2"/><c:pt idx="0"><c:v>7</c:v></c:pt><c:pt idx="1"><c:v>8</c:v></c:pt>');
		expect(flat(pkg, titled.part)).toContain('<a:t>别处</a:t>');
		const reopened = await DocxPackage.open(await pkg.bytes());
		expect(chartsOn(reopened, DETAIL)[0]?.stale).toBe(STALE_REFERENCE);
	});

	it('X04.1 a chart is moved to other cells, and taken away with its part, its relationship, its content type and, when it was the last, the drawing of the sheet', async () => {
		const pkg = await sample();
		const first = insertChart(pkg, { sheet: DETAIL, model: modelOf(pkg), anchor: PLACE });
		const second = insertChart(pkg, { sheet: DETAIL, model: { ...modelOf(pkg, 'pie'), series: [modelOf(pkg).series[2]!] }, anchor: anchorBetween({ column: 1, row: 12 }, { column: 5, row: 20 }) });
		placeChart(pkg, second, anchorBetween({ column: 7, row: 12 }, { column: 11, row: 20 }));
		expect(chartById(pkg, DETAIL, second.id)?.anchor).toEqual(anchorBetween({ column: 7, row: 12 }, { column: 11, row: 20 }));
		expect(flat(pkg, second.drawing)).toContain('<xdr:from><xdr:col>6</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>11</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>');
		// The first goes; the second stays with the drawing.
		removeChart(pkg, DETAIL, first);
		expect([...pkg.parts.keys()].filter((one) => /drawing|chart/.test(one)).sort()).toEqual(['xl/charts/chart2.xml', 'xl/drawings/_rels/drawing1.xml.rels', 'xl/drawings/drawing1.xml']);
		expect(types(pkg)).not.toContain('/xl/charts/chart1.xml drawingml.chart+xml');
		expect(textOf(pkg, 'xl/drawings/_rels/drawing1.xml.rels')).not.toContain('chart1.xml');
		expect(chartsOn(pkg, DETAIL).map((one) => one.id)).toEqual(['xl/drawings/drawing1.xml#0']);
		// The second goes too: nothing of a drawing is left on the sheet.
		removeChart(pkg, DETAIL, chartsOn(pkg, DETAIL)[0]!);
		expect([...pkg.parts.keys()].filter((one) => /drawing|chart/.test(one))).toEqual([]);
		expect(types(pkg)).not.toContain('/xl/drawings/drawing1.xml drawing+xml');
		expect(flat(pkg, partOf(pkg, DETAIL))).not.toContain('<drawing');
		expect(pkg.relationships(partOf(pkg, DETAIL)).documentElement?.childNodes.length ?? 0).toBe(0);
		// The sheet is as it was, but for what the workbook always writes again.
		const reopened = await DocxPackage.open(await pkg.bytes());
		expect(chartsOn(reopened, DETAIL)).toEqual([]);
		expect(flat(reopened, partOf(reopened, DETAIL))).toContain('<pageMargins left="0.7"');
	});

	it('X04.2 a chart the sample brings is read as it is, kept through a change to its cells, and not moved by rows put in above it', async () => {
		const pkg = await sample();
		const types = pkg.xml('[Content_Types].xml')!;
		for (const [name, type] of [
			['/xl/drawings/drawing1.xml', 'application/vnd.openxmlformats-officedocument.drawing+xml'],
			['/xl/charts/chart1.xml', 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml'],
		] as const) {
			const entry = types.createElementNS('http://schemas.openxmlformats.org/package/2006/content-types', 'Override');
			entry.setAttribute('PartName', name);
			entry.setAttribute('ContentType', type);
			types.documentElement?.appendChild(entry);
		}
		pkg.setText('xl/drawings/drawing1.xml', `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><xdr:twoCellAnchor><xdr:from><xdr:col>9</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>13</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>9</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>`);
		pkg.setText('xl/drawings/_rels/drawing1.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/></Relationships>');
		pkg.setText(
			'xl/charts/chart1.xml',
			'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:title><c:tx><c:rich><a:p><a:r><a:t>金额</a:t></a:r></a:p></c:rich></c:tx></c:title><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/><c:spPr><a:ln w="19050"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln></c:spPr><c:cat><c:strRef><c:f>明细!$A$2:$A$5</c:f><c:strCache><c:ptCount val="4"/><c:pt idx="0"><c:v>华东</c:v></c:pt></c:strCache></c:strRef></c:cat><c:val><c:numRef><c:f>明细!$E$2:$E$5</c:f><c:numCache><c:ptCount val="4"/><c:pt idx="0"><c:v>20</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart></c:chartSpace>',
		);
		pkg.addRelationship('xl/worksheets/sheet1.xml', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing', '../drawings/drawing1.xml');
		pkg.setText('xl/worksheets/sheet1.xml', textOf(pkg, 'xl/worksheets/sheet1.xml').replace('</worksheet>', '<drawing r:id="rId1"/></worksheet>'));
		const read = chartsOn(pkg, DETAIL);
		expect(read).toHaveLength(1);
		expect(read[0]).toMatchObject({ id: 'xl/drawings/drawing1.xml#0', part: 'xl/charts/chart1.xml', name: 'Chart 1', objectId: 2, stale: null });
		expect(read[0]?.anchor).toEqual(anchorBetween({ column: 10, row: 2 }, { column: 14, row: 10 }));
		expect(read[0]?.model).toEqual({
			kind: 'bar',
			title: '金额',
			legend: null,
			categoryAxis: '',
			valueAxis: '',
			series: [{ name: null, categories: '明细!$A$2:$A$5', values: '明细!$E$2:$E$5', color: null }],
		});
		// Its one series is given a name and a colour; its line stays.
		const changed = writeChart(pkg, DETAIL, read[0]!, { ...read[0]!.model!, series: [{ ...read[0]!.model!.series[0]!, name: '明细!$E$1', color: '#4472c4' }] });
		expect(flat(pkg, changed.part)).toContain('<a:ln w="19050"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln>');
		expect(flat(pkg, changed.part)).toContain('<a:solidFill><a:srgbClr val="4472C4"/></a:solidFill><a:ln w="19050">');
		expect(flat(pkg, changed.part)).toContain('<c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/>');
	});

	it('X04.1 a chart is not put on a sheet that is protected, nor without a series of values; the sheet is left as it was', async () => {
		const pkg = await sample();
		pkg.setText('xl/worksheets/sheet1.xml', textOf(pkg, 'xl/worksheets/sheet1.xml').replace('<sheetFormatPr', '<sheetProtection sheet="1" objects="1" scenarios="1"/><sheetFormatPr'));
		expect(() => insertChart(pkg, { sheet: DETAIL, model: modelOf(pkg), anchor: PLACE })).toThrow('受保护');
		expect([...pkg.parts.keys()].filter((one) => /drawing|chart/.test(one))).toEqual([]);
		const other = await sample();
		expect(() => insertChart(other, { sheet: DETAIL, model: { ...modelOf(other), series: [] }, anchor: PLACE })).toThrow('至少要有一个系列');
		expect(() => insertChart(other, { sheet: '没有的表', model: modelOf(other), anchor: PLACE })).toThrow('没有工作表');
		expect(PALETTES.map((one) => one.id)).toEqual(['default', 'office', 'vivid', 'grey']);
	});
});
