/**
 * Charts on a sheet, as the plugin's own operations make and change them. The
 * editor draws a chart that is in the file — its title, its legend, the colours
 * of its series and what their references name — moves and resizes it by its
 * handles, and draws it again from the cells when they change; but it has no
 * command to make a chart, to take one away or to change what it shows. Those
 * are done here, in the package: a chart part is written as Excel writes it,
 * with each series' references into a sheet and a cache of the same values;
 * the drawing part pins it to cells, and the sheet leads to the drawing by a
 * relationship. The workbook is then opened in the editor again.
 *
 * A chart is told by its drawing part and by the place of its anchor among all
 * the drawing's anchors, which is how the editor names the one selected.
 */
import { AppError } from '../../core/contracts';
import { CHART, CHART_ORDER, DRAWING, SERIES_ORDER, chartChild, writeNumbers, writeTexts } from '../docx/charts';
import { DocxPackage, childIn, childrenIn, elementsIn, joinPart, parseXml, relationshipsTo, relativePart, rootOf, unusedNumber, usesOf, type XmlElement, type XmlDocument } from '../docx/package';
import { parseReference, a1Of, sheetPartOf } from './sheet-cells';
import { quotedWhenNeeded } from './formula';
import { sheetLocked } from './structure';
import { DRAWING_RELATIONSHIP, relatedParts, sheetDoc, sheetsOf, worksheetElement, type Area } from './sheets';
import { valuesOf, type SortValue } from './sort';

export type ChartKind = 'bar' | 'line' | 'pie';
/** Where a chart's legend stands: below, above, at the left, at the right or at the top right of the plot. */
export type LegendPlace = 'b' | 't' | 'l' | 'r' | 'tr';
/** A corner of a chart's frame: the column and the row it is in and how far into them, as a drawing counts them — from 0, in EMU. */
export type AnchorPoint = { column: number; row: number; columnOffset: number; rowOffset: number };
/** Where a chart's frame stands, from its top left corner to its bottom right one; the latter null where the drawing does not say. */
export type ChartAnchor = { from: AnchorPoint; to: AnchorPoint | null };
/** One series of a chart: what it is called and what it plots, as references into a sheet (`明细!$E$2:$E$5`), and the colour it is drawn in (`#rrggbb`); the name, the categories and the colour may be absent. */
export type ChartSeries = { name: string | null; categories: string | null; values: string; color: string | null };
/** What a chart shows: its kind, its title (empty for none), where its legend stands (null for none), the titles of its two axes (a pie has none) and its series. */
export type ChartModel = { kind: ChartKind; title: string; legend: LegendPlace | null; categoryAxis: string; valueAxis: string; series: ChartSeries[] };
/** A chart on a sheet. */
export type SheetChart = {
	/** The drawing part and the place of the chart's anchor in it, as the editor names the chart selected: `xl/drawings/drawing1.xml#1`. */
	id: string;
	/** The place of the chart's anchor among all the anchors of its drawing, from 0. */
	index: number;
	drawing: string;
	part: string;
	name: string;
	/** The id the drawing gives the chart, unique among the objects of the drawing. */
	objectId: number;
	anchor: ChartAnchor;
	/** What the chart shows and where its data is; null for a chart part of a kind not read here. */
	model: ChartModel | null;
	/** Why its data cannot be read again from the cells — a reference that names no sheet or cells of this workbook, or a chart that cannot be read; null when all of it can. */
	stale: string | null;
};
/** What a rectangle of cells gives a chart: the rectangle, whether its first row names the series, and whether its first column holds the categories. */
export type ChartSource = { area: Area; headerRow: boolean; categoryColumn: boolean };

const M = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const XDR = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const CHART_RELATIONSHIP = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart';
const DRAWING_TYPE = 'application/vnd.openxmlformats-officedocument.drawing+xml';
const CHART_TYPE = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml';
const ANCHOR_KINDS = ['twoCellAnchor', 'oneCellAnchor', 'absoluteAnchor'];
const PLOTS = ['barChart', 'lineChart', 'pieChart', 'areaChart', 'scatterChart', 'doughnutChart', 'radarChart', 'bubbleChart', 'stockChart', 'surfaceChart'];
const AXES = ['catAx', 'valAx', 'dateAx', 'serAx'];
const PLOT_ORDER = ['layout', ...PLOTS, ...AXES, 'dTable', 'spPr', 'extLst'];
/** The two axes a chart of columns or of lines has, told apart by ids nothing else in a chart uses. */
const CATEGORY_AXIS = 111111111;
const VALUE_AXIS = 222222222;
const AXIS_ORDER: Record<'catAx' | 'valAx', string[]> = {
	catAx: ['axId', 'scaling', 'delete', 'axPos', 'majorGridlines', 'minorGridlines', 'title', 'numFmt', 'majorTickMark', 'minorTickMark', 'tickLblPos', 'spPr', 'txPr', 'crossAx', 'crosses', 'crossesAt', 'auto', 'lblAlgn', 'lblOffset', 'tickLblSkip', 'tickMarkSkip', 'noMultiLvlLbl', 'extLst'],
	valAx: ['axId', 'scaling', 'delete', 'axPos', 'majorGridlines', 'minorGridlines', 'title', 'numFmt', 'majorTickMark', 'minorTickMark', 'tickLblPos', 'spPr', 'txPr', 'crossAx', 'crosses', 'crossesAt', 'crossBetween', 'majorUnit', 'minorUnit', 'dispUnits', 'extLst'],
};
const FILLS = ['noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'grpFill'];
const LEGEND_PLACES: LegendPlace[] = ['b', 't', 'l', 'r', 'tr'];
/** The order the schema lists the children of each kind of plot in; the series repeat in their place. */
const BLOCK_ORDER: Record<ChartKind, string[]> = {
	bar: ['barDir', 'grouping', 'varyColors', 'ser', 'overlap', 'gapWidth', 'serLines', 'axId'],
	line: ['grouping', 'varyColors', 'ser', 'dLbls', 'dropLines', 'hiLowLines', 'upDownBars', 'marker', 'smooth', 'axId'],
	pie: ['varyColors', 'ser', 'dLbls', 'firstSliceAng'],
};

/** Sets of colours a chart's series are drawn in, one a series; the first is the editor's own, which writes no colour. */
export const PALETTES: Array<{ id: string; label: string; colors: string[] }> = [
	{ id: 'default', label: '默认', colors: [] },
	{ id: 'office', label: '蓝、橙、灰、黄', colors: ['4472c4', 'ed7d31', 'a5a5a5', 'ffc000', '5b9bd5', '70ad47', '264478', '9e480e'] },
	{ id: 'vivid', label: '红、橙、黄、绿', colors: ['e15759', 'f28e2b', 'edc948', '59a14f', '76b7b2', 'b07aa1', 'ff9da7', '9c755f'] },
	{ id: 'grey', label: '灰阶', colors: ['404040', '595959', '7f7f7f', 'a6a6a6', 'bfbfbf', 'd0cece', 'd9d9d9', 'e7e6e6'] },
];

export const STALE_REFERENCE = '有引用指向这个工作簿以外的地方或读不出来的位置，显示和保存的是文件里原有的数值';
const UNREADABLE = '这是这里不支持显示的图表类型，它保持原样';

/** What a cell shows, as the grid shows it; an error or nothing shows nothing. */
const shown = (value: SortValue | undefined): string => (value === undefined || value.kind === 'blank' || value.kind === 'error' ? '' : value.kind === 'number' ? String(value.number) : value.kind === 'boolean' ? (value.value ? 'TRUE' : 'FALSE') : value.text);
const numberOf = (value: SortValue | undefined): number | null => (value?.kind === 'number' ? value.number : null);

/** The cells a reference into cells names, or null when it names none of this workbook: another workbook, a name, or text that is not a reference. */
function cellsOf(pkg: DocxPackage, reference: string): NonNullable<ReturnType<typeof parseReference>> | null {
	const parsed = parseReference(reference);
	return parsed && sheetPartOf(pkg, parsed.sheet) ? parsed : null;
}

/** What the cells a reference names hold, one after another along the rows; null when the reference names none. */
function valuesIn(pkg: DocxPackage, reference: string | null): SortValue[] | null {
	const cells = reference === null ? null : cellsOf(pkg, reference);
	return cells ? valuesOf(pkg, cells.sheet, { first: cells.from, last: cells.to }).flat() : null;
}

/** Whether a reference names cells of this workbook; a missing reference names none and is not wrong. */
const readable = (pkg: DocxPackage, reference: string | null): boolean => reference === null || cellsOf(pkg, reference) !== null;

/** The drawing part a sheet draws with, or null when it has none. */
export function drawingOf(pkg: DocxPackage, sheet: string): string | null {
	const part = sheetPartOf(pkg, sheet);
	return part ? (relatedParts(pkg, part, DRAWING_RELATIONSHIP)[0] ?? null) : null;
}

/** The anchors of a drawing in its order, each with the frame of a chart where it has one. */
function anchorsIn(doc: XmlDocument): Array<{ element: XmlElement; frame: XmlElement | null }> {
	const out: Array<{ element: XmlElement; frame: XmlElement | null }> = [];
	for (let index = 0; index < rootOf(doc).childNodes.length; index++) {
		const one = rootOf(doc).childNodes.item(index);
		if (one?.nodeType !== 1) continue;
		const element = one as XmlElement;
		if (element.namespaceURI === XDR && ANCHOR_KINDS.includes(element.localName ?? '')) out.push({ element, frame: childIn(element, XDR, 'graphicFrame') });
	}
	return out;
}

/** The chart part a frame shows, or null where it shows none. */
function chartIn(pkg: DocxPackage, drawing: string, frame: XmlElement | null): string | null {
	const id = childIn(childIn(childIn(frame, A, 'graphic'), A, 'graphicData'), CHART, 'chart')?.getAttributeNS(R, 'id');
	return id ? pkg.targetOf(drawing, id) : null;
}

/** A corner of a chart's frame as the drawing writes it; null where the drawing does not say. */
function pointOf(anchor: XmlElement, end: 'from' | 'to'): AnchorPoint | null {
	const one = childIn(anchor, XDR, end);
	if (!one) return null;
	return {
		column: Number(childIn(one, XDR, 'col')?.textContent ?? '0'),
		row: Number(childIn(one, XDR, 'row')?.textContent ?? '0'),
		columnOffset: Number(childIn(one, XDR, 'colOff')?.textContent ?? '0'),
		rowOffset: Number(childIn(one, XDR, 'rowOff')?.textContent ?? '0'),
	};
}

/** Every chart a sheet shows, in the order of its drawing's anchors; pictures and other objects among them take a place of the order but are not charts. */
export function chartsOn(pkg: DocxPackage, sheet: string): SheetChart[] {
	const drawing = drawingOf(pkg, sheet);
	const doc = drawing ? pkg.xml(drawing) : null;
	if (!drawing || !doc) return [];
	const out: SheetChart[] = [];
	anchorsIn(doc).forEach((anchor, index) => {
		const part = chartIn(pkg, drawing, anchor.frame);
		if (!part || !anchor.frame) return;
		const properties = childIn(childIn(anchor.frame, XDR, 'nvGraphicFramePr'), XDR, 'cNvPr');
		const read = readChart(pkg, part);
		out.push({
			id: `${drawing}#${index}`,
			index,
			drawing,
			part,
			name: properties?.getAttribute('name') ?? '',
			objectId: Number(properties?.getAttribute('id') ?? '0'),
			anchor: { from: pointOf(anchor.element, 'from') ?? { column: 0, row: 0, columnOffset: 0, rowOffset: 0 }, to: pointOf(anchor.element, 'to') },
			model: read?.model ?? null,
			stale: read === null ? UNREADABLE : read.stale,
		});
	});
	return out;
}

/** The chart of a sheet the editor names, by its drawing part and the place of its anchor in it; null when there is none of that name. */
export function chartById(pkg: DocxPackage, sheet: string, id: string): SheetChart | null {
	return chartsOn(pkg, sheet).find((one) => one.id === id) ?? null;
}

/** The element of a chart part that carries the series, with the kind of chart it makes; null for a kind not read here. */
function plotOf(doc: XmlDocument): { element: XmlElement; kind: ChartKind } | null {
	const plot = childIn(childIn(rootOf(doc), CHART, 'chart'), CHART, 'plotArea');
	if (!plot) return null;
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

/** The title as it is written: a paragraph of runs, or a reference with its cache; empty where there is none. */
function titleOf(holder: XmlElement | null): string {
	const title = childIn(holder, CHART, 'title');
	if (!title) return '';
	const rich = elementsIn(childIn(childIn(title, CHART, 'tx'), CHART, 'rich'), DRAWING, 't');
	if (rich.length > 0) return rich.map((one) => one.textContent ?? '').join('');
	return elementsIn(title, CHART, 'v').map((one) => one.textContent ?? '').join('');
}

/** The reference a container of data names, or null when it names none. */
const referenceIn = (holder: XmlElement | null): string | null => elementsIn(holder, CHART, 'f')[0]?.textContent || null;

/** The colour a series is drawn in, as `#rrggbb`; null where the chart does not say, or says in a way not read here. */
function colorOf(series: XmlElement): string | null {
	const value = childIn(childIn(childIn(series, CHART, 'spPr'), A, 'solidFill'), A, 'srgbClr')?.getAttribute('val') ?? '';
	return /^[0-9a-f]{6}$/i.test(value) ? `#${value.toLowerCase()}` : null;
}

/** Reads what a chart part shows and where its data is; null for a kind not read here. */
export function readChart(pkg: DocxPackage, part: string): { model: ChartModel; stale: string | null } | null {
	const doc = pkg.xml(part);
	if (!doc) return null;
	const plot = plotOf(doc);
	if (!plot) return null;
	const chart = childIn(rootOf(doc), CHART, 'chart');
	const plotArea = childIn(chart, CHART, 'plotArea');
	const series = childrenIn(plot.element, CHART, 'ser').map((one): ChartSeries => {
		const tx = childIn(one, CHART, 'tx');
		return { name: referenceIn(tx) ?? (elementsIn(tx, CHART, 'v')[0]?.textContent || null), categories: referenceIn(childIn(one, CHART, 'cat')), values: referenceIn(childIn(one, CHART, 'val')) ?? '', color: colorOf(one) };
	});
	const legend = childIn(chart, CHART, 'legend');
	const place = childIn(legend, CHART, 'legendPos')?.getAttribute('val') ?? 'r';
	return {
		model: {
			kind: plot.kind,
			title: childIn(chart, CHART, 'autoTitleDeleted')?.getAttribute('val') === '1' ? '' : titleOf(chart),
			legend: legend ? ((LEGEND_PLACES.includes(place as LegendPlace) ? place : 'r') as LegendPlace) : null,
			categoryAxis: titleOf(childIn(plotArea, CHART, 'catAx')),
			valueAxis: titleOf(childIn(plotArea, CHART, 'valAx')),
			series,
		},
		stale: series.some((one) => !readable(pkg, one.name) || !readable(pkg, one.categories) || !readable(pkg, one.values)) ? STALE_REFERENCE : null,
	};
}

/** One empty series of a kind, for the series of a chart to be made from. */
function seriesXml(kind: ChartKind): string {
	const refs = '<c:tx><c:strRef><c:f/><c:strCache><c:ptCount val="0"/></c:strCache></c:strRef></c:tx><c:cat><c:strRef><c:f/><c:strCache><c:ptCount val="0"/></c:strCache></c:strRef></c:cat><c:val><c:numRef><c:f/><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="0"/></c:numCache></c:numRef></c:val>';
	const start = '<c:idx val="0"/><c:order val="0"/>';
	return {
		bar: `<c:ser>${start}${refs}<c:invertIfNegative val="0"/></c:ser>`,
		line: `<c:ser>${start}<c:tx><c:strRef><c:f/><c:strCache><c:ptCount val="0"/></c:strCache></c:strRef></c:tx><c:marker><c:symbol val="circle"/><c:size val="5"/></c:marker><c:cat><c:strRef><c:f/><c:strCache><c:ptCount val="0"/></c:strCache></c:strRef></c:cat><c:val><c:numRef><c:f/><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="0"/></c:numCache></c:numRef></c:val><c:smooth val="0"/></c:ser>`,
		pie: `<c:ser>${start}${refs}</c:ser>`,
	}[kind];
}

/** What a plot area holds — the block of the kind with its axes where it has them — as Excel writes it, the axes paired and each crossing the other. */
function plotXml(kind: ChartKind): string {
	const scaling = '<c:scaling><c:orientation val="minMax"/></c:scaling>';
	const ticks = '<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>';
	const axes =
		`<c:catAx><c:axId val="${CATEGORY_AXIS}"/>${scaling}<c:delete val="0"/><c:axPos val="b"/>${ticks}<c:crossAx val="${VALUE_AXIS}"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>` +
		`<c:valAx><c:axId val="${VALUE_AXIS}"/>${scaling}<c:delete val="0"/><c:axPos val="l"/>${ticks}<c:crossAx val="${CATEGORY_AXIS}"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>`;
	return {
		bar: `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>${seriesXml(kind)}<c:gapWidth val="150"/><c:overlap val="-27"/><c:axId val="${CATEGORY_AXIS}"/><c:axId val="${VALUE_AXIS}"/></c:barChart>${axes}`,
		line: `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${seriesXml(kind)}<c:marker val="1"/><c:axId val="${CATEGORY_AXIS}"/><c:axId val="${VALUE_AXIS}"/></c:lineChart>${axes}`,
		pie: `<c:pieChart><c:varyColors val="1"/>${seriesXml(kind)}<c:firstSliceAng val="0"/></c:pieChart>`,
	}[kind];
}

/** The chart part of a new chart of a kind, with one empty series. */
function chartSpace(kind: ChartKind): string {
	return (
		`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
		`<c:chartSpace xmlns:c="${CHART}" xmlns:a="${A}" xmlns:r="${R}"><c:date1904 val="0"/><c:lang val="zh-CN"/><c:roundedCorners val="0"/>` +
		`<c:chart><c:autoTitleDeleted val="1"/><c:plotArea><c:layout/>${plotXml(kind)}</c:plotArea><c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>` +
		`</c:chartSpace>`
	);
}

/** The children of an element in the chart's vocabulary. */
function chartChildren(parent: XmlElement): XmlElement[] {
	const out: XmlElement[] = [];
	for (let index = 0; index < parent.childNodes.length; index++) {
		const one = parent.childNodes.item(index);
		if (one?.nodeType === 1 && (one as XmlElement).namespaceURI === CHART) out.push(one as XmlElement);
	}
	return out;
}

/** A reference into cells as a chart writes it: `明细!$E$2:$E$5`, the sheet's name in quotes only where it needs them. */
const referenceOf = (sheet: string, from: { column: number; row: number }, to?: { column: number; row: number }): string =>
	`${quotedWhenNeeded(sheet)}!${a1Of(from.column, from.row, true)}${to ? `:${a1Of(to.column, to.row, true)}` : ''}`;

/** An element made apart, brought into a document; the declarations of the vocabularies it and its children carried are left out, as the part's root has them. */
function adopt(doc: XmlDocument, made: XmlElement): XmlElement {
	const node = doc.importNode(made, true);
	const undeclare = (one: XmlElement): void => {
		const names: string[] = [];
		for (let index = 0; index < one.attributes.length; index++) {
			const name = one.attributes.item(index)?.nodeName ?? '';
			if (name.startsWith('xmlns')) names.push(name);
		}
		for (const name of names) one.removeAttribute(name);
		for (let index = 0; index < one.childNodes.length; index++) {
			const child = one.childNodes.item(index);
			if (child?.nodeType === 1) undeclare(child as XmlElement);
		}
	};
	undeclare(node);
	return node;
}

/** An element of the chart's vocabulary, put where the schema lists it among the children of its parent. */
function insertOrdered(doc: XmlDocument, parent: XmlElement, order: readonly string[], made: XmlElement): void {
	const rank = order.indexOf(made.localName ?? '');
	parent.insertBefore(adopt(doc, made), chartChildren(parent).find((one) => order.indexOf(one.localName ?? '') > rank) ?? null);
}

/** Puts the chart of a kind in place of the one in a plot area: the kind's block with one empty series, and its axes where it has them; the blocks of the old kind and its axes go. */
function replacePlot(doc: XmlDocument, plotArea: XmlElement, kind: ChartKind): XmlElement {
	for (const one of [...PLOTS, ...AXES]) for (const found of childrenIn(plotArea, CHART, one)) found.parentNode?.removeChild(found);
	const made = parseXml(`<c:plotArea xmlns:c="${CHART}" xmlns:a="${A}">${plotXml(kind)}</c:plotArea>`, 'plot area');
	for (const one of chartChildren(rootOf(made))) insertOrdered(doc, plotArea, PLOT_ORDER, one);
	const block = childIn(plotArea, CHART, `${kind}Chart`);
	if (!block) throw new AppError('export-failed', '图表的绘制区没有写出来');
	return block;
}

/** Whether the axes of a chart are as Excel needs them: each chart of columns or of lines names two axes by id; each axis is named by one chart and points, as the one it crosses, at the other. A pie has none, which is right. */
export function axesPaired(doc: XmlDocument): boolean {
	const plot = childIn(childIn(rootOf(doc), CHART, 'chart'), CHART, 'plotArea');
	if (!plot) return false;
	const named = new Set<string>();
	let withAxes = false;
	for (const one of PLOTS) {
		for (const block of childrenIn(plot, CHART, one)) {
			if (one !== 'pieChart') withAxes = true;
			for (const id of childrenIn(block, CHART, 'axId')) named.add(id.getAttribute('val') ?? '');
		}
	}
	const axes = AXES.flatMap((one) => childrenIn(plot, CHART, one));
	if (!withAxes) return axes.length === 0;
	if (named.size !== 2 || axes.length !== 2) return false;
	const ids = axes.map((one) => childIn(one, CHART, 'axId')?.getAttribute('val') ?? '');
	if (!ids.every((one) => named.has(one)) || new Set(ids).size !== 2) return false;
	return axes.every((one) => {
		const crosses = childIn(one, CHART, 'crossAx')?.getAttribute('val');
		return crosses !== undefined && crosses !== null && named.has(crosses) && crosses !== childIn(one, CHART, 'axId')?.getAttribute('val');
	});
}

/** The title of a chart or of an axis, as Excel writes one, or none; what was there goes first. */
function setTitle(doc: XmlDocument, holder: XmlElement, order: readonly string[], text: string, size: number): void {
	for (const one of childrenIn(holder, CHART, 'title')) one.parentNode?.removeChild(one);
	if (!text) return;
	const made = parseXml(
		`<c:title xmlns:c="${CHART}" xmlns:a="${A}"><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${size}"/></a:pPr><a:r><a:rPr lang="zh-CN" sz="${size}"/><a:t></a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>`,
		'title',
	);
	elementsIn(made, A, 't')[0]!.textContent = text;
	insertOrdered(doc, holder, order, rootOf(made));
}

/** Gives a series its colour, or takes the colour away where the chart says none; the rest of how it looks stays. */
function setColor(doc: XmlDocument, series: XmlElement, order: readonly string[], color: string | null): void {
	let properties = childIn(series, CHART, 'spPr');
	if (color === null) {
		if (!properties) return;
		for (const fill of FILLS.flatMap((one) => childrenIn(properties, A, one))) fill.parentNode?.removeChild(fill);
		if (properties.childNodes.length === 0) properties.parentNode?.removeChild(properties);
		return;
	}
	properties ??= chartChild(series, order, 'spPr');
	for (const fill of FILLS.flatMap((one) => childrenIn(properties, A, one))) fill.parentNode?.removeChild(fill);
	const made = parseXml(`<a:solidFill xmlns:a="${A}"><a:srgbClr val="000000"/></a:solidFill>`, 'fill');
	elementsIn(made, A, 'srgbClr')[0]!.setAttribute('val', color.replace('#', '').toUpperCase());
	// A fill comes after the shape's geometry and before its line.
	const line = childIn(properties, A, 'ln');
	const geometry = childIn(properties, A, 'prstGeom') ?? childIn(properties, A, 'custGeom') ?? null;
	properties.insertBefore(adopt(doc, rootOf(made)), line ?? (geometry ? geometry.nextSibling : properties.firstChild));
}

/** Whether a container of data holds a reference and a cache under it: the cache then belongs to that reference and no other. */
function cachesReference(holder: XmlElement, reference: string, numbers: boolean): boolean {
	const ref = childIn(holder, CHART, numbers ? 'numRef' : 'strRef');
	return ref !== null && childIn(ref, CHART, 'f')?.textContent === reference && (childIn(ref, CHART, 'strCache') !== null || childIn(ref, CHART, 'numCache') !== null);
}

/**
 * Points a container of data at a reference and writes what the cells hold into its cache. Where the reference names no cells of this workbook and the
 * container already cached that same reference, what it cached is kept, as Excel keeps it; a reference that is new to the container caches nothing.
 */
function pointTo(pkg: DocxPackage, doc: XmlDocument, holder: XmlElement, reference: string, numbers: boolean): void {
	const values = valuesIn(pkg, reference);
	if (values === null && cachesReference(holder, reference, numbers)) return;
	if (numbers) writeNumbers(doc, holder, reference, values === null ? [] : values.map(numberOf));
	else writeTexts(doc, holder, reference, values === null ? [] : values.map(shown));
}

/** Writes one series: its place, its name, its colour, its categories and its values, each reference with a cache of what the cells hold now. */
function writeSeries(pkg: DocxPackage, doc: XmlDocument, kind: ChartKind, series: XmlElement, index: number, one: ChartSeries): void {
	const order = SERIES_ORDER[kind];
	chartChild(series, order, 'idx').setAttribute('val', String(index));
	chartChild(series, order, 'order').setAttribute('val', String(index));
	const name = childIn(series, CHART, 'tx');
	if (one.name === null) name?.parentNode?.removeChild(name);
	else {
		const values = valuesIn(pkg, one.name);
		const holder = chartChild(series, order, 'tx');
		if (values !== null) writeTexts(doc, holder, one.name, [shown(values[0]) || one.name]);
		// A name that cannot be read is kept where its reference was cached, and shown as the reference itself where it was not.
		else if (!cachesReference(holder, one.name, false)) writeTexts(doc, holder, one.name, [one.name]);
	}
	setColor(doc, series, order, one.color);
	if (kind === 'line') {
		const marker = chartChild(series, order, 'marker');
		chartChild(marker, ['symbol', 'size', 'spPr'], 'symbol').setAttribute('val', 'circle');
		chartChild(marker, ['symbol', 'size', 'spPr'], 'size').setAttribute('val', '5');
		chartChild(series, order, 'smooth').setAttribute('val', '0');
	}
	const categories = childIn(series, CHART, 'cat');
	if (one.categories === null) categories?.parentNode?.removeChild(categories);
	else pointTo(pkg, doc, chartChild(series, order, 'cat'), one.categories, false);
	pointTo(pkg, doc, chartChild(series, order, 'val'), one.values, true);
}

/** Why a model cannot be written, or null when it can: at least one series, each with values to plot, and one series alone for a pie chart. */
export function modelProblem(model: ChartModel): string | null {
	if (model.series.length === 0) return '图表至少要有一个系列';
	if (model.series.some((one) => one.values === '')) return '每个系列都要指向一列或一行数据';
	if (model.series.some((one) => one.values !== '' && !one.values.includes('!'))) return '系列的数值要写成带工作表名的区域，如 明细!$E$2:$E$5';
	return model.kind === 'pie' && model.series.length > 1 ? '饼图只能有一个系列' : null;
}

/** Reads the cells each reference of a model names, and writes what they hold into the caches of the chart's series. */
function writeModel(pkg: DocxPackage, part: string, model: ChartModel): void {
	const problem = modelProblem(model);
	if (problem) throw new AppError('unsupported', problem);
	const doc = pkg.xml(part);
	if (!doc) throw new AppError('unsupported', '找不到图表部件');
	const chart = childIn(rootOf(doc), CHART, 'chart');
	const plotArea = childIn(chart, CHART, 'plotArea');
	if (!chart || !plotArea) throw new AppError('unsupported', '图表部件无法读取');
	const current = plotOf(doc);
	const plot = current && current.kind === model.kind ? current.element : replacePlot(doc, plotArea, model.kind);
	const existing = childrenIn(plot, CHART, 'ser');
	for (let index = existing.length; index > model.series.length; index--) existing[index - 1]?.parentNode?.removeChild(existing[index - 1]!);
	const pattern = parseXml(`<c:ser xmlns:c="${CHART}" xmlns:a="${A}">${seriesXml(model.kind).replace(/^<c:ser>|<\/c:ser>$/g, '')}</c:ser>`, 'series');
	// A series stands with the others, before what the kind says of them all — the gap between columns, the axes' ids.
	const afterSeries = chartChildren(plot).find((one) => BLOCK_ORDER[model.kind].indexOf(one.localName ?? '') > BLOCK_ORDER[model.kind].indexOf('ser')) ?? null;
	for (let index = existing.length; index < model.series.length; index++) plot.insertBefore(adopt(doc, rootOf(pattern)), afterSeries);
	model.series.forEach((one, index) => writeSeries(pkg, doc, model.kind, childrenIn(plot, CHART, 'ser')[index]!, index, one));
	setTitle(doc, chart, CHART_ORDER, model.title, 1400);
	// The chart says whether it has a title of its own: Excel shows none where it says the title was deleted.
	chartChild(chart, CHART_ORDER, 'autoTitleDeleted').setAttribute('val', model.title ? '0' : '1');
	const legend = childIn(chart, CHART, 'legend');
	if (model.legend === null) legend?.parentNode?.removeChild(legend);
	else chartChild(chartChild(chart, CHART_ORDER, 'legend'), ['legendPos', 'legendEntry', 'layout', 'overlay', 'spPr', 'txPr', 'extLst'], 'legendPos').setAttribute('val', model.legend);
	if (model.kind !== 'pie') {
		for (const local of ['catAx', 'valAx'] as const) {
			for (const axis of childrenIn(plotArea, CHART, local)) setTitle(doc, axis, AXIS_ORDER[local], local === 'catAx' ? model.categoryAxis : model.valueAxis, 1000);
		}
	}
	if (!axesPaired(doc)) throw new AppError('export-failed', '图表的两个轴没有成对写出，没有修改这个图表');
	pkg.setXml(part, doc);
}

/** What of a model's data cannot be read again from the cells. */
const staleOf = (pkg: DocxPackage, model: ChartModel): string | null => (model.series.some((one) => !readable(pkg, one.name) || !readable(pkg, one.categories) || !readable(pkg, one.values)) ? STALE_REFERENCE : null);

/**
 * Changes what a chart shows — its kind, its title, its legend, the titles of its axes, its series with their references and colours — and
 * writes each reference's cache of what the cells hold now. What else the part has is kept. The chart as it is now is given back.
 */
export function writeChart(pkg: DocxPackage, sheet: string, chart: SheetChart, model: ChartModel): SheetChart {
	if (chart.model === null) throw new AppError('unsupported', UNREADABLE);
	sheetOpenToCharts(pkg, sheet);
	writeModel(pkg, chart.part, model);
	const after = chartById(pkg, sheet, chart.id);
	if (!after) throw new AppError('export-failed', '图表改过之后在绘图里找不到了');
	return after;
}

/** Reads the cells each series refers to again and writes what they hold into the chart's caches; why some of it could not be read, or null. */
export function refreshCache(pkg: DocxPackage, chart: SheetChart): string | null {
	if (chart.model === null) return UNREADABLE;
	writeModel(pkg, chart.part, chart.model);
	return staleOf(pkg, chart.model);
}

/** The series a rectangle of cells makes: a column each that holds numbers, named by its first row where that is a heading, against its first column where that holds the categories. A column of text or of nothing makes no series. */
export function seriesFrom(pkg: DocxPackage, sheet: string, source: ChartSource): ChartSeries[] {
	const part = sheetPartOf(pkg, sheet);
	if (!part) throw new AppError('unsupported', `工作簿里没有工作表「${sheet}」`);
	const { area } = source;
	const first = area.first.row + (source.headerRow ? 1 : 0);
	if (first > area.last.row) return [];
	const categories = source.categoryColumn ? referenceOf(sheet, { column: area.first.column, row: first }, { column: area.first.column, row: area.last.row }) : null;
	const values = valuesOf(pkg, sheet, { first: { column: area.first.column, row: first }, last: area.last });
	const out: ChartSeries[] = [];
	for (let column = area.first.column; column <= area.last.column; column++) {
		if (source.categoryColumn && column === area.first.column) continue;
		const at = column - area.first.column;
		if (!values.some((line) => line[at]?.kind === 'number')) continue;
		out.push({
			name: source.headerRow ? referenceOf(sheet, { column, row: area.first.row }) : null,
			categories,
			values: referenceOf(sheet, { column, row: first }, { column, row: area.last.row }),
			color: null,
		});
	}
	return out;
}

/** The series of a model in the colours of a palette, one a series; the default palette writes none. */
export function colored(model: ChartModel, palette: string): ChartModel {
	const colors = PALETTES.find((one) => one.id === palette)?.colors ?? [];
	return { ...model, series: model.series.map((one, index) => ({ ...one, color: colors[index % colors.length] ? `#${colors[index % colors.length]}` : null })) };
}

/** Which of the palettes a chart's series are drawn in: the one whose first colours they have, or the default where they have none. */
export function paletteOf(model: ChartModel): string {
	const colors = model.series.map((one) => one.color?.replace('#', '') ?? null);
	if (colors.every((one) => one === null)) return 'default';
	return PALETTES.find((one) => colors.every((color, index) => color === null || one.colors[index] === color))?.id ?? 'default';
}

/** An anchor of a chart from one corner of cells to another, the cells counted from 1. */
export const anchorBetween = (from: { column: number; row: number }, to: { column: number; row: number }): ChartAnchor => ({
	from: { column: from.column - 1, row: from.row - 1, columnOffset: 0, rowOffset: 0 },
	to: { column: to.column - 1, row: to.row - 1, columnOffset: 0, rowOffset: 0 },
});

/** A reference of the cell a chart's frame starts at, as `G2`; empty where the drawing does not say. */
export const anchorName = (anchor: ChartAnchor): string => (anchor.to ? `${a1(anchor.from)}:${a1(anchor.to)}` : a1(anchor.from));

const a1 = (point: AnchorPoint): string => {
	let letters = '';
	for (let rest = point.column + 1; rest > 0; rest = Math.floor((rest - 1) / 26)) letters = String.fromCharCode(64 + ((rest - 1) % 26) + 1) + letters;
	return `${letters}${point.row + 1}`;
};

/** Writes where a chart's frame stands into its anchor. */
function writeAnchor(doc: XmlDocument, anchor: XmlElement, place: ChartAnchor): void {
	for (const end of ['from', 'to'] as const) {
		const point = place[end];
		if (!point) continue;
		let one = childIn(anchor, XDR, end);
		if (!one) {
			one = doc.createElementNS(XDR, `xdr:${end}`);
			anchor.insertBefore(one, anchor.firstChild ?? null);
		}
		for (const [local, value] of [
			['col', point.column],
			['colOff', point.columnOffset],
			['row', point.row],
			['rowOff', point.rowOffset],
		] as const) {
			let found = childIn(one, XDR, local);
			if (!found) {
				found = doc.createElementNS(XDR, `xdr:${local}`);
				one.appendChild(found);
			}
			found.textContent = String(value);
		}
	}
}

/** The id no object of a drawing has; from 2, as a drawing that Excel made begins above 1. */
const unusedObjectId = (doc: XmlDocument): number => unusedNumber(elementsIn(doc, XDR, 'cNvPr').map((one) => Number(one.getAttribute('id') ?? '0')), 2);

/** The anchor of a new chart in a drawing, as Excel writes one: from one corner of cells to another, with the frame of a chart that leads, by a relationship, to its part. */
function anchorXml(doc: XmlDocument, objectId: number, name: string, relationship: string, place: ChartAnchor): XmlElement {
	const made = parseXml(
		`<xdr:twoCellAnchor xmlns:xdr="${XDR}" xmlns:a="${A}" xmlns:r="${R}" editAs="twoCell"><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>` +
			`<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${objectId}" name="${name.replace(/[<>&"]/g, '')}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>` +
			`<a:graphic><a:graphicData uri="${CHART}"><c:chart xmlns:c="${CHART}" r:id="${relationship}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`,
		'chart anchor',
	);
	const anchor = adopt(doc, rootOf(made));
	writeAnchor(doc, anchor, place);
	return anchor;
}

/** A drawing part for a sheet that has none, with the relationship of the sheet to it and the element of the sheet that names it. */
function makeDrawing(pkg: DocxPackage, part: string): string {
	const drawing = pkg.unusedName('xl/drawings', 'drawing', 'xml');
	pkg.add(drawing, new TextEncoder().encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr xmlns:xdr="${XDR}" xmlns:a="${A}" xmlns:r="${R}" xmlns:c="${CHART}"/>`));
	pkg.declareContentType({ partName: drawing, contentType: DRAWING_TYPE });
	const doc = sheetDoc(pkg, part);
	worksheetElement(doc, 'drawing').setAttributeNS(R, 'r:id', pkg.addRelationship(part, DRAWING_RELATIONSHIP, relativePart(part, drawing)));
	pkg.setXml(part, doc);
	return drawing;
}

/**
 * Puts a new chart on a sheet: a chart part written as the model says; a drawing part for the sheet where it has none, or its drawing; the
 * relationships between the sheet, the drawing and the chart; and an anchor that pins the chart to the cells named. The chart is given back.
 */
/**
 * The part of the sheet a chart stands on or is to stand on, when that sheet may be changed; else why it may not. Asked before anything is
 * written: a sheet that is protected is not written to by way of its charts either, and the protection is never taken off to make it so.
 */
function sheetOpenToCharts(pkg: DocxPackage, sheet: string): string {
	const part = sheetPartOf(pkg, sheet);
	if (!part) throw new AppError('unsupported', `工作簿里没有工作表「${sheet}」`);
	if (sheetLocked(sheetDoc(pkg, part))) throw new AppError('permission', `工作表「${sheet}」受保护，不能改动它上面的图表；请先撤销工作表保护`);
	return part;
}

export function insertChart(pkg: DocxPackage, options: { sheet: string; model: ChartModel; anchor: ChartAnchor }): SheetChart {
	const problem = modelProblem(options.model);
	if (problem) throw new AppError('unsupported', problem);
	const part = sheetOpenToCharts(pkg, options.sheet);
	const chartPart = pkg.unusedName('xl/charts', 'chart', 'xml');
	pkg.add(chartPart, new TextEncoder().encode(chartSpace(options.model.kind)));
	pkg.declareContentType({ partName: chartPart, contentType: CHART_TYPE });
	const drawing = drawingOf(pkg, options.sheet) ?? makeDrawing(pkg, part);
	const doc = pkg.xml(drawing);
	if (!doc) throw new AppError('unsupported', `绘图部件 ${drawing} 无法读取`);
	const before = chartsOn(pkg, options.sheet).length;
	// The drawing declares the chart's vocabulary on its root, as the anchors brought in say nothing of it.
	if (!rootOf(doc).getAttribute('xmlns:c')) rootOf(doc).setAttribute('xmlns:c', CHART);
	rootOf(doc).appendChild(anchorXml(doc, unusedObjectId(doc), `图表 ${before + 1}`, pkg.addRelationship(drawing, CHART_RELATIONSHIP, relativePart(drawing, chartPart)), options.anchor));
	pkg.setXml(drawing, doc);
	writeModel(pkg, chartPart, options.model);
	const made = chartsOn(pkg, options.sheet).find((one) => one.part === chartPart);
	if (!made) throw new AppError('export-failed', '图表没有放到工作表上');
	return made;
}

/** Moves a chart's frame to other cells. */
export function placeChart(pkg: DocxPackage, chart: SheetChart, place: ChartAnchor): void {
	const doc = pkg.xml(chart.drawing);
	if (!doc) throw new AppError('unsupported', `绘图部件 ${chart.drawing} 无法读取`);
	const anchor = anchorsIn(doc)[chart.index];
	if (!anchor) throw new AppError('unsupported', '找不到这个图表在绘图里的位置');
	writeAnchor(doc, anchor.element, place);
	pkg.setXml(chart.drawing, doc);
}

/**
 * Takes a chart off its sheet. Its chart part goes, with what it led to and its content type, when nothing shows it any more; the drawing
 * goes, with the relationship and the element of the sheet that named it, when it holds nothing else.
 */
export function removeChart(pkg: DocxPackage, sheet: string, chart: SheetChart): void {
	sheetOpenToCharts(pkg, sheet);
	const doc = pkg.xml(chart.drawing);
	if (!doc) throw new AppError('unsupported', `绘图部件 ${chart.drawing} 无法读取`);
	const anchor = anchorsIn(doc)[chart.index];
	if (!anchor) throw new AppError('unsupported', '找不到这个图表在绘图里的位置');
	const relationship = childIn(childIn(childIn(anchor.frame, A, 'graphic'), A, 'graphicData'), CHART, 'chart')?.getAttributeNS(R, 'id');
	anchor.element.parentNode?.removeChild(anchor.element);
	pkg.setXml(chart.drawing, doc);
	if (relationship) pkg.removeRelationship(chart.drawing, relationship);
	if (usesOf(pkg, chart.part) === 0) {
		const linked = pkg.relationshipsOfType(chart.part, '').map((one) => joinPart(chart.part, one.target));
		for (const one of pkg.relationshipsOfType(chart.part, '')) pkg.removeRelationship(chart.part, one.id);
		for (const target of linked) {
			if (pkg.has(target) && [...pkg.parts.keys()].every((other) => relationshipsTo(pkg, other, target).length === 0)) {
				pkg.remove(target);
				pkg.undeclareContentType(target);
			}
		}
		pkg.remove(chart.part);
		pkg.undeclareContentType(chart.part);
	}
	if (anchorsIn(doc).length === 0) removeDrawing(pkg, chart.drawing);
}

/** Takes a drawing that holds nothing off its sheet, with the relationship and the element of the sheet that named it. */
function removeDrawing(pkg: DocxPackage, drawing: string): void {
	for (const sheet of sheetsOf(pkg)) {
		const leading = relationshipsTo(pkg, sheet.part, drawing);
		if (leading.length === 0) continue;
		const doc = sheetDoc(pkg, sheet.part);
		for (const one of childrenIn(rootOf(doc), M, 'drawing')) one.parentNode?.removeChild(one);
		for (const one of leading) pkg.removeRelationship(sheet.part, one);
		pkg.setXml(sheet.part, doc);
	}
	for (const one of pkg.relationshipsOfType(drawing, '')) pkg.removeRelationship(drawing, one.id);
	pkg.remove(drawing);
	pkg.undeclareContentType(drawing);
}
