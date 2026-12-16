/**
 * Charts as the plugin's own operations change them. The engine shows a
 * chart and has no command for its data, so the data is changed in the
 * package, as Word's "Edit Data" would: the numbers go into the workbook
 * embedded with the chart, and the chart part keeps its references into that
 * workbook and its cache of the same numbers. A chart without an embedded
 * workbook shows what its cache holds and is not edited here.
 */
import { AppError } from '../../core/contracts';
import { CONTENT_TYPE, NS, REL, attr, childIn, childrenIn, elementsIn, isXmlPart, joinPart, parseXml, relativePart, relationshipsTo, rootOf, unusedNumber, usesOf, type DocxPackage, type XmlElement, type XmlDocument } from './package';
import { clearCells, emptyWorkbook, openWorkbook, parseReference, readCells, referenceOf, writeCells } from '../xlsx/sheet-cells';

export type ChartKind = 'bar' | 'line' | 'pie';

export type ChartSeries = { name: string; values: Array<number | null> };

/** Where a chart's data is kept in its workbook: the sheet, the row the categories start in, their column, the row of the series names, and each series' column. */
export type ChartSource = { workbook: string; sheet: string; firstRow: number; categoriesColumn: number; headerRow: number; seriesColumns: number[] };

export type ChartModel = {
	kind: ChartKind;
	barDirection: 'col' | 'row';
	title: string;
	legend: boolean;
	categories: string[];
	series: ChartSeries[];
	/** Null when the data is not in an embedded workbook the references name; the chart then shows its cache only. */
	source: ChartSource | null;
	/** Why the data cannot be edited, when it cannot. */
	readonly: string | null;
};

/** A chart shown in a part: the drawing, its id, and the chart part it shows. */
export type ChartRef = { part: string; drawing: XmlElement; paragraph: XmlElement; docPrId: string; name: string; chartPart: string | null; relationship: string };

export const CHART = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
export const DRAWING = 'http://schemas.openxmlformats.org/drawingml/2006/main';

/** The orders the schema lists children in, where an operation puts one. */
export const CHART_ORDER = ['title', 'autoTitleDeleted', 'pivotFmts', 'view3D', 'floor', 'sideWall', 'backWall', 'plotArea', 'legend', 'plotVisOnly', 'dispBlanksAs', 'showDLblsOverMax', 'extLst'];
export const SERIES_ORDER: Record<ChartKind, string[]> = {
	bar: ['idx', 'order', 'tx', 'spPr', 'invertIfNegative', 'pictureOptions', 'dPt', 'dLbls', 'trendline', 'errBars', 'cat', 'val', 'shape', 'extLst'],
	line: ['idx', 'order', 'tx', 'spPr', 'marker', 'dPt', 'dLbls', 'trendline', 'errBars', 'cat', 'val', 'smooth', 'extLst'],
	pie: ['idx', 'order', 'tx', 'spPr', 'explosion', 'dPt', 'dLbls', 'cat', 'val', 'extLst'],
};

/** Every chart a part shows, in document order. */
export function chartsIn(pkg: DocxPackage, part: string): ChartRef[] {
	const doc = pkg.xml(part);
	if (!doc) return [];
	const out: ChartRef[] = [];
	for (const chart of elementsIn(doc, CHART, 'chart')) {
		let drawing: XmlElement | null = chart;
		while (drawing && drawing.localName !== 'drawing') drawing = drawing.parentNode as XmlElement | null;
		if (!drawing) continue;
		const properties = elementsIn(drawing, NS.wp, 'docPr')[0];
		let paragraph: XmlElement | null = drawing;
		while (paragraph && paragraph.localName !== 'p') paragraph = paragraph.parentNode as XmlElement | null;
		const relationship = chart.getAttributeNS(NS.r, 'id') || chart.getAttribute('r:id') || '';
		out.push({ part, drawing, paragraph: paragraph ?? drawing, docPrId: properties?.getAttribute('id') ?? '', name: properties?.getAttribute('name') ?? '', chartPart: relationship ? pkg.targetOf(part, relationship) : null, relationship });
	}
	return out;
}

/** The element of a chart part that carries its series, with the kind of chart it makes. */
function plotOf(doc: XmlDocument): { element: XmlElement; kind: ChartKind } | null {
	const plot = childIn(childIn(rootOf(doc), CHART, 'chart'), CHART, 'plotArea');
	for (const [local, kind] of [
		['barChart', 'bar'],
		['lineChart', 'line'],
		['pieChart', 'pie'],
	] as const) {
		const found = childIn(plot, CHART, local);
		if (found) return { element: found, kind };
	}
	return null;
}

/** The title as Word writes it: a paragraph of runs, or a reference with its cache. */
function titleOf(chart: XmlElement): string {
	const title = childIn(chart, CHART, 'title');
	if (!title) return '';
	const rich = elementsIn(childIn(childIn(title, CHART, 'tx'), CHART, 'rich'), DRAWING, 't');
	if (rich.length > 0) return rich.map((one) => one.textContent ?? '').join('');
	return elementsIn(title, CHART, 'v').map((one) => one.textContent ?? '').join('');
}

/** The points of a cache or of literal values, by index; a missing point is a missing value, not a zero. */
function pointsOf(container: XmlElement | null): string[] {
	const out: string[] = [];
	for (const point of elementsIn(container, CHART, 'pt')) out[Number(point.getAttribute('idx') ?? '0')] = elementsIn(point, CHART, 'v').map((one) => one.textContent ?? '').join('');
	return out;
}

/** The numbers a series holds, one per point its cache counts: a point that is not there is a missing value, at the end as well as in the middle. */
function valuesOf(holder: XmlElement | null): Array<number | null> {
	const points = pointsOf(holder);
	const out = points.map((value) => (value === undefined || value === '' ? null : Number(value)));
	while (out.length < Number(elementsIn(holder, CHART, 'ptCount')[0]?.getAttribute('val') ?? points.length)) out.push(null);
	return out;
}

/** The reference a container of data names, or an empty string when it names none. */
const referenceIn = (container: XmlElement | null): string => elementsIn(container, CHART, 'f')[0]?.textContent ?? '';

/** The children of an element in the chart's vocabulary, in order. */
function chartChildren(parent: XmlElement | null): XmlElement[] {
	const out: XmlElement[] = [];
	for (let index = 0; parent && index < parent.childNodes.length; index++) {
		const one = parent.childNodes.item(index);
		if (one && one.nodeType === 1 && (one as XmlElement).namespaceURI === CHART) out.push(one as XmlElement);
	}
	return out;
}

/** The child of an element in the chart's vocabulary, put where the schema lists it and made when missing. */
export function chartChild(parent: XmlElement, order: readonly string[], local: string): XmlElement {
	const existing = childIn(parent, CHART, local);
	if (existing) return existing;
	const created = (parent.ownerDocument as unknown as XmlDocument).createElementNS(CHART, `c:${local}`);
	const rank = order.indexOf(local);
	parent.insertBefore(created, chartChildren(parent).find((one) => order.indexOf(one.localName ?? '') > rank) ?? null);
	return created;
}

/** Another child of a kind that may repeat, after the ones there are. */
export function chartAppend(parent: XmlElement, order: readonly string[], local: string): XmlElement {
	const created = (parent.ownerDocument as unknown as XmlDocument).createElementNS(CHART, `c:${local}`);
	const rank = order.indexOf(local);
	parent.insertBefore(created, chartChildren(parent).find((one) => order.indexOf(one.localName ?? '') > rank) ?? null);
	return created;
}

/** Writes a reference with its cache of text into a container of data. */
export function writeTexts(doc: XmlDocument, holder: XmlElement, reference: string, values: string[]): void {
	let ref = childIn(holder, CHART, 'strRef');
	if (!ref) {
		ref = doc.createElementNS(CHART, 'c:strRef');
		for (const one of chartChildren(holder)) holder.removeChild(one);
		holder.appendChild(ref);
	}
	chartChild(ref, ['f', 'strCache', 'extLst'], 'f').textContent = reference;
	const cache = chartChild(ref, ['f', 'strCache', 'extLst'], 'strCache');
	for (const one of chartChildren(cache)) cache.removeChild(one);
	chartChild(cache, ['ptCount', 'pt', 'extLst'], 'ptCount').setAttribute('val', String(values.length));
	values.forEach((value, index) => {
		const point = chartAppend(cache, ['ptCount', 'pt', 'extLst'], 'pt');
		point.setAttribute('idx', String(index));
		chartChild(point, ['v'], 'v').textContent = value;
	});
}

/** Writes a reference with its cache of numbers into a container of data; a missing value has no point, as Word leaves a gap. */
export function writeNumbers(doc: XmlDocument, holder: XmlElement, reference: string, values: Array<number | null>): void {
	let ref = childIn(holder, CHART, 'numRef');
	if (!ref) {
		ref = doc.createElementNS(CHART, 'c:numRef');
		for (const one of chartChildren(holder)) holder.removeChild(one);
		holder.appendChild(ref);
	}
	chartChild(ref, ['f', 'numCache', 'extLst'], 'f').textContent = reference;
	const cache = chartChild(ref, ['f', 'numCache', 'extLst'], 'numCache');
	const format = childIn(cache, CHART, 'formatCode');
	for (const one of chartChildren(cache)) cache.removeChild(one);
	if (format) cache.appendChild(format);
	else chartChild(cache, ['formatCode', 'ptCount', 'pt', 'extLst'], 'formatCode').textContent = 'General';
	chartChild(cache, ['formatCode', 'ptCount', 'pt', 'extLst'], 'ptCount').setAttribute('val', String(values.length));
	values.forEach((value, index) => {
		if (value === null) return;
		const point = chartAppend(cache, ['formatCode', 'ptCount', 'pt', 'extLst'], 'pt');
		point.setAttribute('idx', String(index));
		chartChild(point, ['v'], 'v').textContent = String(value);
	});
}

/** The chart part of a new chart, with one empty series of its kind, for `writeChart` to fill and multiply. */
function chartSpace(kind: ChartKind): string {
	const series = {
		bar: '<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:strRef><c:f/><c:strCache><c:ptCount val="0"/></c:strCache></c:strRef></c:tx><c:invertIfNegative val="0"/><c:cat><c:strRef><c:f/><c:strCache><c:ptCount val="0"/></c:strCache></c:strRef></c:cat><c:val><c:numRef><c:f/><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="0"/></c:numCache></c:numRef></c:val></c:ser>',
		line: '<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:strRef><c:f/><c:strCache><c:ptCount val="0"/></c:strCache></c:strRef></c:tx><c:marker><c:symbol val="circle"/></c:marker><c:cat><c:strRef><c:f/><c:strCache><c:ptCount val="0"/></c:strCache></c:strRef></c:cat><c:val><c:numRef><c:f/><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="0"/></c:numCache></c:numRef></c:val><c:smooth val="0"/></c:ser>',
		pie: '<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:strRef><c:f/><c:strCache><c:ptCount val="0"/></c:strCache></c:strRef></c:tx><c:cat><c:strRef><c:f/><c:strCache><c:ptCount val="0"/></c:strCache></c:strRef></c:cat><c:val><c:numRef><c:f/><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="0"/></c:numCache></c:numRef></c:val></c:ser>',
	}[kind];
	const axes =
		'<c:catAx><c:axId val="111111111"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="222222222"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>' +
		'<c:valAx><c:axId val="222222222"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="111111111"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>';
	const plot = {
		bar: `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>${series}<c:gapWidth val="150"/><c:axId val="111111111"/><c:axId val="222222222"/></c:barChart>${axes}`,
		line: `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${series}<c:marker val="1"/><c:axId val="111111111"/><c:axId val="222222222"/></c:lineChart>${axes}`,
		pie: `<c:pieChart><c:varyColors val="1"/>${series}<c:firstSliceAng val="0"/></c:pieChart>`,
	}[kind];
	return (
		`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
		`<c:chartSpace xmlns:c="${CHART}" xmlns:a="${DRAWING}" xmlns:r="${NS.r}"><c:chart><c:autoTitleDeleted val="0"/>` +
		`<c:plotArea><c:layout/>${plot}<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:plotArea>` +
		`<c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend><c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>` +
		`<c:externalData r:id="rId1"><c:autoUpdate val="0"/></c:externalData></c:chartSpace>`
	);
}

/** Writes the title as Word writes it, or takes it away; the chart says whether it has one. */
export function writeTitle(doc: XmlDocument, chart: XmlElement, text: string): void {
	childIn(chart, CHART, 'title')?.parentNode?.removeChild(childIn(chart, CHART, 'title')!);
	chartChild(chart, CHART_ORDER, 'autoTitleDeleted').setAttribute('val', text ? '0' : '1');
	if (!text) return;
	const title = parseXml(
		`<c:title xmlns:c="${CHART}" xmlns:a="${DRAWING}"><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1400" b="1"/></a:pPr><a:r><a:rPr lang="zh-CN" sz="1400" b="1"/><a:t></a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>`,
		'title',
	);
	elementsIn(title, DRAWING, 't')[0]!.textContent = text;
	chart.insertBefore(doc.importNode(rootOf(title), true), chartChildren(chart).find((one) => CHART_ORDER.indexOf(one.localName ?? '') > CHART_ORDER.indexOf('title')) ?? null);
}

/** Reads the model of a chart part: what it shows and where its data is. */
export function readChart(pkg: DocxPackage, part: string): ChartModel {
	const doc = pkg.xml(part);
	if (!doc) throw new AppError('unsupported', '找不到图表部件');
	const chart = childIn(rootOf(doc), CHART, 'chart');
	if (!chart) throw new AppError('unsupported', '图表部件没有图表');
	const plot = plotOf(doc);
	if (!plot) throw new AppError('unsupported', '这是这里不支持的图表类型');
	const series: ChartSeries[] = [];
	const references: string[] = [];
	for (const one of childrenIn(plot.element, CHART, 'ser')) {
		const tx = childIn(one, CHART, 'tx');
		series.push({
			name: elementsIn(childIn(tx, CHART, 'strRef'), CHART, 'v')[0]?.textContent ?? elementsIn(tx, CHART, 'v')[0]?.textContent ?? '',
			values: valuesOf(childIn(one, CHART, 'val')),
		});
		references.push(referenceIn(tx), referenceIn(childIn(one, CHART, 'cat')), referenceIn(childIn(one, CHART, 'val')));
	}
	const external = childIn(rootOf(doc), CHART, 'externalData');
	const embedded = external?.getAttributeNS(NS.r, 'id') ?? external?.getAttribute('r:id') ?? null;
	const workbook = embedded ? pkg.targetOf(part, embedded) : null;
	const categories = pointsOf(childIn(childrenIn(plot.element, CHART, 'ser')[0] ?? null, CHART, 'cat'));
	const parsed = references.filter((one) => one !== '').map(parseReference);
	const sheets = new Set(parsed.flatMap((one) => (one ? [one.sheet] : [])));
	const categoryRef = parseReference(references[1] ?? '');
	const headerRef = parseReference(references[0] ?? '');
	const seriesColumns = series.map((_, index) => parseReference(references[3 * index + 2] ?? '')?.from.column ?? 2 + index);
	let readonly: string | null = null;
	if (!workbook || !pkg.has(workbook)) readonly = '这个图表的数据在外部工作簿里，没有随文档保存；这里只显示图表缓存的数值，不联网读取。';
	else if (parsed.some((one) => one === null)) readonly = '这个图表的数据引用无法识别；这里只显示图表缓存的数值。';
	else if (sheets.size > 1) readonly = '这个图表的系列引用了不同的工作表；这里只显示图表缓存的数值。';
	const source = !readonly && categoryRef && headerRef && workbook ? { workbook, sheet: categoryRef.sheet, firstRow: categoryRef.from.row, categoriesColumn: categoryRef.from.column, headerRow: headerRef.from.row, seriesColumns } : null;
	// A series has a value, or a missing one, for every category.
	for (const one of series) while (one.values.length < categories.length) one.values.push(null);
	return {
		kind: plot.kind,
		barDirection: (attr(childIn(plot.element, CHART, 'barDir'), 'val') as 'col' | 'row' | null) ?? 'col',
		title: attr(childIn(chart, CHART, 'autoTitleDeleted'), 'val') === '1' ? '' : titleOf(chart),
		legend: childIn(chart, CHART, 'legend') !== null,
		categories: categories.length > 0 ? categories : (series[0]?.values.map((_, index) => String(index + 1)) ?? []),
		series,
		source,
		readonly,
	};
}

/** What a model must hold to be written: at least a category and a series, and one series for a pie chart. */
function assertModel(model: ChartModel): void {
	if (model.series.length === 0) throw new AppError('unsupported', '图表至少要有一个系列');
	if (model.categories.length === 0) throw new AppError('unsupported', '图表至少要有一个分类');
	if (model.kind === 'pie' && model.series.length > 1) throw new AppError('unsupported', '饼图只能有一个系列');
}

/**
 * Writes the data of a chart: the series, their references into the embedded
 * workbook and their caches, the title and the legend in the chart part; and
 * the same table into the workbook, where Word's "Edit Data" reads it.
 */
export async function writeChart(pkg: DocxPackage, part: string, model: ChartModel): Promise<void> {
	assertModel(model);
	const before = readChart(pkg, part);
	const doc = pkg.xml(part);
	if (!doc) throw new AppError('unsupported', '找不到图表部件');
	const chart = childIn(rootOf(doc), CHART, 'chart');
	const plot = plotOf(doc);
	if (!chart || !plot) throw new AppError('unsupported', '图表部件无法读取');
	const source = model.source;
	const sheet = source?.sheet ?? '';
	const firstRow = source?.firstRow ?? 2;
	const headerRow = source?.headerRow ?? 1;
	const categoriesColumn = source?.categoriesColumn ?? 1;
	const columns = source?.seriesColumns ?? model.series.map((_, index) => 2 + index);
	const count = model.categories.length;
	const lastRow = firstRow + count - 1;
	// As many series as the model has: the first one is the pattern of the others.
	const existing = childrenIn(plot.element, CHART, 'ser');
	const pattern = existing[0];
	if (!pattern) throw new AppError('unsupported', '图表部件里没有系列');
	for (let index = existing.length; index > model.series.length; index--) childrenIn(plot.element, CHART, 'ser')[index - 1]?.parentNode?.removeChild(childrenIn(plot.element, CHART, 'ser')[index - 1]!);
	for (let index = existing.length; index < model.series.length; index++) plot.element.insertBefore(pattern.cloneNode(true), pattern.nextSibling);
	const order = SERIES_ORDER[plot.kind];
	model.series.forEach((one, index) => {
		const column = columns[index] ?? 2 + index;
		const element = childrenIn(plot.element, CHART, 'ser')[index]!;
		chartChild(element, order, 'idx').setAttribute('val', String(index));
		chartChild(element, order, 'order').setAttribute('val', String(index));
		writeTexts(doc, chartChild(element, order, 'tx'), referenceOf(sheet, { column, row: headerRow }), [one.name]);
		writeTexts(doc, chartChild(element, order, 'cat'), referenceOf(sheet, { column: categoriesColumn, row: firstRow }, { column: categoriesColumn, row: lastRow }), model.categories);
		writeNumbers(doc, chartChild(element, order, 'val'), referenceOf(sheet, { column, row: firstRow }, { column, row: lastRow }), one.values.slice(0, count));
	});
	writeTitle(doc, chart, model.title);
	const legend = childIn(chart, CHART, 'legend');
	if (model.legend) chartChild(chartChild(chart, CHART_ORDER, 'legend'), ['legendPos', 'legendEntry', 'layout', 'overlay', 'spPr', 'txPr', 'extLst'], 'legendPos').setAttribute('val', 'b');
	else legend?.parentNode?.removeChild(legend);
	pkg.setXml(part, doc);
	// The workbook embedded with the chart holds the same table, from its header row down; what stood there goes first.
	if (source && pkg.has(source.workbook)) {
		const book = await openWorkbook(pkg.bytesOf(source.workbook)!);
		// The heading over the categories stays as it was; everything else of the old table goes.
		const heading = readCells(book, sheet, { column: categoriesColumn, row: headerRow }, { columns: 1, rows: 1 })[0]?.[0] ?? null;
		clearCells(book, sheet, { column: categoriesColumn, row: headerRow }, { columns: 1 + Math.max(columns.length, before.series.length, 1), rows: 1 + Math.max(count, before.categories.length) });
		writeCells(book, sheet, { column: categoriesColumn, row: headerRow }, [[heading, ...model.series.map((one) => one.name)]]);
		writeCells(book, sheet, { column: categoriesColumn, row: firstRow }, model.categories.map((category, row) => [category, ...model.series.map((one) => one.values[row] ?? null)]));
		pkg.remove(source.workbook);
		pkg.add(source.workbook, await book.bytes());
	}
}

/**
 * Takes a chart out of its paragraph. When nothing shows its chart part any
 * more, the part goes with the workbook it embeds, the relationships between
 * them and the type that named the part, and the relationships of the
 * document that led to it; a chart part another chart still shows stays.
 * Says which parts went.
 */
export function removeChart(pkg: DocxPackage, ref: ChartRef): { removed: string[] } {
	let run: XmlElement | null = ref.drawing;
	while (run && run.localName !== 'r') run = run.parentNode as XmlElement | null;
	if (run) run.parentNode?.removeChild(run);
	const chartPart = ref.chartPart;
	if (!chartPart || usesOf(pkg, chartPart) > 0) return { removed: [] };
	const linked = pkg.relationshipsOfType(chartPart, '');
	for (const one of linked) pkg.removeRelationship(chartPart, one.id);
	const removed: string[] = [];
	for (const target of linked.map((one) => joinPart(chartPart, one.target))) {
		if (pkg.has(target) && [...pkg.parts.keys()].every((part) => relationshipsTo(pkg, part, target).length === 0)) {
			pkg.remove(target);
			removed.push(target);
		}
	}
	pkg.remove(chartPart);
	removed.push(chartPart);
	pkg.undeclareContentType(chartPart);
	for (const part of [...pkg.parts.keys()]) {
		if (!isXmlPart(part)) continue;
		for (const one of relationshipsTo(pkg, part, chartPart)) pkg.removeRelationship(part, one);
	}
	return { removed };
}

/** A paragraph that shows a chart in a line of text, as Word writes one; every vocabulary is declared where it is used. */
function chartParagraph(doc: XmlDocument, id: number, relationship: string, name: string): XmlElement {
	const paragraph = parseXml(
		`<w:p xmlns:w="${NS.w}"><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:drawing xmlns:wp="${NS.wp}" xmlns:a="${DRAWING}" xmlns:c="${CHART}">` +
			`<wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="5486400" cy="3200400"/><wp:effectExtent t="0" r="0" b="0" l="0"/><wp:docPr id="${id}" name="${name.replace(/[<>&"]/g, '')}"/>` +
			`<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>` +
			`<a:graphic><a:graphicData uri="${DRAWING}/chart"><c:chart r:id="${relationship}"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`,
		'chart paragraph',
	);
	return doc.importNode(rootOf(paragraph), true);
}

/** An id no drawing of the document has. */
function unusedChartDrawingId(pkg: DocxPackage): number {
	const taken = new Set<number>();
	for (const part of [...pkg.parts.keys()].filter((name) => /\.xml$/.test(name))) {
		for (const properties of elementsIn(pkg.xml(part), NS.wp, 'docPr')) taken.add(Number(properties.getAttribute('id') ?? 0));
	}
	return unusedNumber(taken);
}

/** A part name with a number nothing of its kind has. */
function unusedPart(pkg: DocxPackage, pattern: RegExp, make: (number: number) => string): string {
	const taken = new Set([...pkg.parts.keys()].flatMap((name) => name.match(pattern)?.[1] ?? []).map(Number));
	return make(unusedNumber(taken));
}

/**
 * Puts a new chart after a paragraph: a chart part of the kind asked for, a
 * workbook of one sheet with its data, the relationships between them and
 * the document, and a paragraph that shows it. The model is written into
 * both as it is.
 */
export async function createChart(pkg: DocxPackage, options: { part: string; paragraph: XmlElement; model: ChartModel; name: string }): Promise<ChartRef> {
	assertModel(options.model);
	const doc = pkg.xml(options.part);
	if (!doc) throw new AppError('unsupported', '找不到放置图表的位置');
	const chartPart = unusedPart(pkg, /^word\/charts\/chart(\d+)\.xml$/, (number) => `word/charts/chart${number}.xml`);
	const workbookPart = unusedPart(pkg, /^word\/embeddings\/Microsoft_Excel_Sheet(\d+)\.xlsx$/, (number) => `word/embeddings/Microsoft_Excel_Sheet${number}.xlsx`);
	const sheet = 'Sheet1';
	pkg.add(workbookPart, await emptyWorkbook(sheet));
	pkg.add(chartPart, new TextEncoder().encode(chartSpace(options.model.kind)));
	pkg.addRelationship(chartPart, REL.package, relativePart(chartPart, workbookPart));
	pkg.declareContentType({ partName: chartPart, contentType: CONTENT_TYPE.chart });
	pkg.declareContentType({ extension: 'xlsx', contentType: CONTENT_TYPE.workbook });
	const relationship = pkg.addRelationship(options.part, REL.chart, relativePart(options.part, chartPart));
	options.paragraph.parentNode?.insertBefore(chartParagraph(doc, unusedChartDrawingId(pkg), relationship, options.name), options.paragraph.nextSibling);
	pkg.setXml(options.part, doc);
	await writeChart(pkg, chartPart, {
		...options.model,
		source: { workbook: workbookPart, sheet, firstRow: 2, categoriesColumn: 1, headerRow: 1, seriesColumns: options.model.series.map((_, index) => 2 + index) },
	});
	const created = chartsIn(pkg, options.part).find((one) => one.chartPart === chartPart);
	if (!created) throw new AppError('export-failed', '图表没有写进文档');
	return created;
}
