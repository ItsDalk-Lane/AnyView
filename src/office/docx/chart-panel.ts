/**
 * The data panel of a chart: its categories, its series with their values,
 * its title and its legend, and beside them what the chart will show, drawn
 * from the same series. The panel edits a draft; the document writes the
 * model the draft becomes into the chart part and the workbook it embeds.
 *
 * A value left empty is a missing value: nothing stands for it in the
 * drawing, as Word leaves a gap. A zero is a zero: it takes its place.
 */
import { AppError } from '../../core/contracts';
import { endOnEscape, endWithHost } from '../../core/dialog';
import { clear, element, isElement, setText } from '../../core/dom';
import type { ChartKind, ChartModel } from './charts';

/** What the panel edits: the model with its values as the user typed them. */
export type ChartDraft = {
	kind: ChartKind;
	barDirection: 'col' | 'row';
	title: string;
	legend: boolean;
	categories: string[];
	series: Array<{ name: string; values: string[] }>;
	readonly: string | null;
};

/** The kinds a chart can be made in: the value the panel knows them by, their name, and the kind and direction they are written as. */
export const CHART_KINDS: ReadonlyArray<[string, string, ChartKind, 'col' | 'row']> = [
	['column', '柱状图', 'bar', 'col'],
	['bar', '条形图', 'bar', 'row'],
	['line', '折线图', 'line', 'col'],
	['pie', '饼图', 'pie', 'col'],
];

const kindOf = (draft: Pick<ChartDraft, 'kind' | 'barDirection'>): string => (draft.kind === 'bar' ? (draft.barDirection === 'row' ? 'bar' : 'column') : draft.kind);

/** A draft of a chart as it is, with every value as text; a missing value is an empty text. */
export function draftOf(model: ChartModel): ChartDraft {
	return {
		kind: model.kind,
		barDirection: model.barDirection,
		title: model.title,
		legend: model.legend,
		categories: [...model.categories],
		series: model.series.map((one) => ({ name: one.name, values: model.categories.map((_, index) => (one.values[index] === undefined || one.values[index] === null ? '' : String(one.values[index]))) })),
		readonly: model.readonly,
	};
}

/** A draft to make a chart from: three categories and one series, as a new chart of Word starts. */
export function newDraft(): ChartDraft {
	return { kind: 'bar', barDirection: 'col', title: '图表标题', legend: true, categories: ['一类', '二类', '三类'], series: [{ name: '系列 1', values: ['', '', ''] }], readonly: null };
}

/**
 * Reads a draft as the model the document writes. Each category and each
 * series has a name; a value is a number or empty; a pie chart has one
 * series and nothing below zero. What does not stand it refuses, with the
 * reason to show.
 */
export function modelOf(draft: ChartDraft): ChartModel {
	if (draft.series.length === 0) throw new AppError('unsupported', '图表至少要有一个系列');
	if (draft.categories.length === 0) throw new AppError('unsupported', '图表至少要有一个分类');
	if (draft.kind === 'pie' && draft.series.length > 1) throw new AppError('unsupported', '饼图只能有一个系列');
	draft.categories.forEach((one, index) => {
		if (one.trim() === '') throw new AppError('unsupported', `第 ${index + 1} 行的分类没有名字`);
	});
	const series = draft.series.map((one, index) => {
		const name = one.name.trim();
		if (name === '') throw new AppError('unsupported', `第 ${index + 1} 个系列没有名字`);
		const values = draft.categories.map((category, at) => {
			const text = (one.values[at] ?? '').trim();
			if (text === '') return null;
			const value = Number(text);
			if (!Number.isFinite(value)) throw new AppError('unsupported', `「${category.trim()}」在「${name}」里的值不是数字：${text}`);
			if (draft.kind === 'pie' && value < 0) throw new AppError('unsupported', `饼图不能画负数：「${category.trim()}」在「${name}」里是 ${text}`);
			return value;
		});
		return { name, values };
	});
	return { kind: draft.kind, barDirection: draft.barDirection, title: draft.title.trim(), legend: draft.legend, categories: draft.categories.map((one) => one.trim()), series, source: null, readonly: null };
}

/** Where the preview is drawn, in its own units: the whole box, and the place the plot leaves for what is written around it. */
export const PREVIEW_BOX = { width: 100, height: 64, left: 13, top: 4, right: 97, bottom: 53 } as const;

export type ChartGeometry = {
	/** From the lowest to the highest value shown, with zero in it, and the ticks between. */
	range: { low: number; high: number };
	ticks: number[];
	/** Of a bar chart: a rectangle per value; a missing value has none, a zero one of no length. */
	bars: Array<{ series: number; point: number; x: number; y: number; width: number; height: number }>;
	/** Of a line chart: a path per series, broken where a value is missing; a series with no value has none. */
	lines: Array<{ series: number; d: string }>;
	/** Of a line chart: a dot per value, so that one alone in a gap is seen. */
	dots: Array<{ series: number; x: number; y: number }>;
	/** Of a pie chart: a path per value from the centre; missing values and zeros have none. */
	slices: Array<{ point: number; d: string }>;
	/** Where zero lies: the height of its line, or for bars across the page the position of its upright. */
	zero: number;
	/** The names of the categories and the numbers of the ticks, placed. */
	labels: Array<{ x: number; y: number; text: string; anchor: 'start' | 'middle' | 'end' }>;
};

/** A step between ticks that is 1, 2 or 5 of a power of ten, so that the ticks are round numbers. */
function niceStep(raw: number): number {
	if (!(raw > 0)) return 1;
	const power = 10 ** Math.floor(Math.log10(raw));
	const fraction = raw / power;
	return (fraction <= 1 ? 1 : fraction <= 2 ? 2 : fraction <= 5 ? 5 : 10) * power;
}

const round = (value: number): number => Math.round(value * 100) / 100;
const short = (text: string): string => (text.length > 5 ? `${text.slice(0, 4)}…` : text);

/**
 * What a chart shows, from its series, in the units of the preview box. The
 * drawing is a plain one: bars side by side, a line per series, a slice per
 * value. A missing value leaves its place empty, a zero takes it with no
 * length: that is the difference between them.
 */
export function chartGeometry(model: Pick<ChartModel, 'kind' | 'barDirection' | 'categories' | 'series'>): ChartGeometry {
	const { left, top, right, bottom } = PREVIEW_BOX;
	const count = model.categories.length;
	const values = model.series.flatMap((one) => one.values.filter((value): value is number => value !== null && value !== undefined));
	if (model.kind === 'pie') {
		const cx = (left + right) / 2;
		const cy = (top + bottom) / 2;
		const radius = Math.min(right - left, bottom - top) / 2 - 9;
		const numbers = model.series[0]?.values.slice(0, count).map((value) => (value !== null && value !== undefined && value > 0 ? value : null)) ?? [];
		const total = numbers.reduce<number>((sum, value) => sum + (value ?? 0), 0);
		const point = (angle: number): { x: number; y: number } => ({ x: round(cx + radius * Math.cos(angle)), y: round(cy + radius * Math.sin(angle)) });
		const slices: ChartGeometry['slices'] = [];
		const labels: ChartGeometry['labels'] = [];
		let before = 0;
		numbers.forEach((value, index) => {
			if (value === null || total <= 0) return;
			const share = value / total;
			const from = -Math.PI / 2 + (2 * Math.PI * before) / total;
			const to = from + 2 * Math.PI * share;
			before += value;
			// One value alone is the whole circle, drawn as two halves: an arc from a point to itself draws nothing.
			const d =
				share >= 0.9999
					? `M ${round(cx - radius)} ${round(cy)} a ${round(radius)} ${round(radius)} 0 1 1 ${round(2 * radius)} 0 a ${round(radius)} ${round(radius)} 0 1 1 ${round(-2 * radius)} 0 Z`
					: `M ${round(cx)} ${round(cy)} L ${point(from).x} ${point(from).y} A ${round(radius)} ${round(radius)} 0 ${to - from > Math.PI ? 1 : 0} 1 ${point(to).x} ${point(to).y} Z`;
			slices.push({ point: index, d });
			const middle = (from + to) / 2;
			const at = { x: cx + (radius + 2) * Math.cos(middle), y: cy + (radius + 2) * Math.sin(middle) };
			labels.push({ x: round(at.x), y: round(at.y + 1.5), text: short(model.categories[index] ?? ''), anchor: Math.cos(middle) > 0.3 ? 'start' : Math.cos(middle) < -0.3 ? 'end' : 'middle' });
		});
		return { range: { low: 0, high: total }, ticks: [], bars: [], lines: [], dots: [], slices, zero: cy, labels };
	}
	const low = Math.min(0, ...values);
	const high = Math.max(0, ...values) || low + 1;
	const step = niceStep((high - low) / 4);
	// The scale runs between round numbers that hold every value: whole steps below the lowest and above the highest.
	const ticks: number[] = [];
	for (let tick = Math.floor(low / step + 1e-9) * step; tick <= Math.ceil(high / step - 1e-9) * step + step / 2; tick += step) ticks.push(round(tick));
	const topValue = ticks[ticks.length - 1] ?? high;
	const bottomValue = ticks[0] ?? low;
	const yOf = (value: number): number => top + ((bottom - top) * (topValue - value)) / (topValue - bottomValue || 1);
	const xOf = (value: number): number => left + ((right - left) * (value - bottomValue)) / (topValue - bottomValue || 1);
	const geometry: ChartGeometry = { range: { low: bottomValue, high: topValue }, ticks, bars: [], lines: [], dots: [], slices: [], zero: 0, labels: [] };
	if (model.kind === 'bar' && model.barDirection === 'row') {
		const band = (bottom - top) / count;
		const thick = (band * 0.7) / Math.max(1, model.series.length);
		model.series.forEach((one, series) => {
			one.values.slice(0, count).forEach((value, index) => {
				if (value === null || value === undefined) return;
				const at = round(xOf(value));
				const from = round(xOf(0));
				geometry.bars.push({ series, point: index, x: Math.min(at, from), y: round(top + band * index + band * 0.15 + thick * series), width: Math.abs(at - from), height: round(thick) });
			});
		});
		geometry.zero = round(xOf(0));
		model.categories.forEach((name, index) => geometry.labels.push({ x: round(left - 2), y: round(top + band * (index + 0.5) + 1.5), text: short(name), anchor: 'end' }));
		ticks.forEach((tick) => geometry.labels.push({ x: round(xOf(tick)), y: round(bottom + 7), text: String(tick), anchor: 'middle' }));
		return geometry;
	}
	const band = (right - left) / count;
	if (model.kind === 'bar') {
		const wide = (band * 0.7) / Math.max(1, model.series.length);
		model.series.forEach((one, series) => {
			one.values.slice(0, count).forEach((value, index) => {
				if (value === null || value === undefined) return;
				const at = yOf(value);
				const from = yOf(0);
				geometry.bars.push({ series, point: index, x: round(left + band * index + band * 0.15 + wide * series), y: round(Math.min(at, from)), width: round(wide), height: round(Math.abs(at - from)) });
			});
		});
	} else {
		model.series.forEach((one, series) => {
			let d = '';
			// How many stretches of line the series has: a value alone has a dot and no line.
			let stretches = 0;
			let open = false;
			one.values.slice(0, count).forEach((value, index) => {
				const x = round(left + band * (index + 0.5));
				if (value === null || value === undefined) {
					open = false;
					return;
				}
				const y = round(yOf(value));
				geometry.dots.push({ series, x, y });
				if (open) stretches += 1;
				d += `${open ? ' L' : ' M'} ${x} ${y}`;
				open = true;
			});
			if (stretches > 0) geometry.lines.push({ series, d });
		});
	}
	geometry.zero = round(yOf(0));
	model.categories.forEach((name, index) => geometry.labels.push({ x: round(left + band * (index + 0.5)), y: round(bottom + 7), text: short(name), anchor: 'middle' }));
	ticks.forEach((tick) => geometry.labels.push({ x: round(left - 2), y: round(yOf(tick) + 1.5), text: String(tick), anchor: 'end' }));
	return geometry;
}

const SVG = 'http://www.w3.org/2000/svg';

function svgElement(doc: Document, tag: string, attributes: Record<string, string | number>, parent?: Element): SVGElement {
	const node = doc.createElementNS(SVG, tag);
	for (const [name, value] of Object.entries(attributes)) node.setAttribute(name, String(value));
	parent?.appendChild(node);
	return node;
}

/** Draws what a chart shows into its preview element, from the series as they stand; a text that is not a number is left out, as a missing value is. */
function drawPreviewChart(doc: Document, into: HTMLElement, draft: ChartDraft): void {
	clear(into);
	const model = {
		kind: draft.kind,
		barDirection: draft.barDirection,
		categories: draft.categories,
		series: draft.series.map((one) => ({ name: one.name, values: one.values.map((text) => (text.trim() !== '' && Number.isFinite(Number(text)) ? Number(text) : null)) })),
	};
	const geometry = chartGeometry(model);
	const svg = svgElement(doc, 'svg', { class: 'anyview-chart-preview', viewBox: `0 0 ${PREVIEW_BOX.width} ${PREVIEW_BOX.height}`, role: 'img', 'aria-label': '图表预览' }, into);
	const { left, top, right, bottom } = PREVIEW_BOX;
	svgElement(doc, 'rect', { x: left, y: top, width: right - left, height: bottom - top, class: 'anyview-chart-frame' }, svg);
	// The line the values are measured from.
	if (model.kind === 'bar' && model.barDirection === 'row') svgElement(doc, 'line', { x1: geometry.zero, y1: top, x2: geometry.zero, y2: bottom, class: 'anyview-chart-axis' }, svg);
	else svgElement(doc, 'line', { x1: left, y1: geometry.zero, x2: right, y2: geometry.zero, class: 'anyview-chart-axis' }, svg);
	for (const bar of geometry.bars) svgElement(doc, 'rect', { x: bar.x, y: bar.y, width: Math.max(0.3, bar.width), height: Math.max(0.3, bar.height), class: `anyview-chart-bar anyview-chart-s${bar.series % 6}` }, svg);
	for (const line of geometry.lines) svgElement(doc, 'path', { d: line.d, class: `anyview-chart-line anyview-chart-s${line.series % 6}` }, svg);
	for (const dot of geometry.dots) svgElement(doc, 'circle', { cx: dot.x, cy: dot.y, r: 0.9, class: `anyview-chart-dot anyview-chart-s${dot.series % 6}` }, svg);
	for (const slice of geometry.slices) svgElement(doc, 'path', { d: slice.d, class: `anyview-chart-slice anyview-chart-s${slice.point % 6}` }, svg);
	for (const label of geometry.labels) svgElement(doc, 'text', { x: label.x, y: label.y, 'text-anchor': label.anchor, class: 'anyview-chart-label' }, svg).textContent = label.text;
}

/**
 * Shows the panel for a chart's data. Resolves with the model to write, or
 * with null when it is closed without writing. A chart whose data cannot be
 * edited says why, and is shown as it is.
 */
export function showChartPanel(host: HTMLElement, options: { draft: ChartDraft; creating?: boolean; signal?: AbortSignal }): Promise<ChartModel | null> {
	const doc = host.ownerDocument;
	const draft: ChartDraft = {
		...options.draft,
		categories: [...options.draft.categories],
		series: options.draft.series.map((one) => ({ name: one.name, values: [...one.values] })),
	};
	const readonly = draft.readonly !== null;
	const creating = options.creating === true;
	const layer = element(doc, 'div', { cls: 'anyview-dialog-layer', parent: doc.body });
	layer.addEventListener('pointerdown', (event) => event.stopPropagation());
	const card = element(doc, 'div', { cls: 'anyview-dialog anyview-chart-panel', attr: { role: 'dialog', 'aria-modal': 'true', 'aria-label': creating ? '插入图表' : '图表数据' }, parent: layer });
	setText(element(doc, 'h3', { cls: 'anyview-dialog-title', parent: card }), creating ? '插入图表' : '图表数据');
	if (readonly) setText(element(doc, 'p', { cls: 'anyview-dialog-message', parent: card }), draft.readonly ?? '');
	const form = element(doc, 'form', { cls: 'anyview-dialog-body anyview-chart-body', parent: card });
	/** A question with its control, as the other dialogs have them. */
	const field = (label: string, control: HTMLElement): HTMLElement => {
		const wrap = element(doc, 'label', { cls: 'anyview-dialog-field' });
		wrap.appendChild(element(doc, 'span', { cls: 'anyview-dialog-label', text: label }));
		wrap.appendChild(control);
		return wrap;
	};
	const tableWrap = element(doc, 'div', { cls: 'anyview-chart-data-wrap' });
	const table = element(doc, 'table', { cls: 'anyview-chart-data', attr: { 'aria-label': '图表数据' }, parent: tableWrap });
	const head = element(doc, 'thead', { parent: table });
	const body = element(doc, 'tbody', { parent: table });
	const changes = element(doc, 'div', { cls: 'anyview-chart-changes' });
	const previewTitle = element(doc, 'p', { cls: 'anyview-chart-preview-title' });
	const preview = element(doc, 'div', { cls: 'anyview-chart-preview-box' });
	const legendLine = element(doc, 'ul', { cls: 'anyview-chart-legend' });
	const errorLine = element(doc, 'p', { cls: 'anyview-dialog-message anyview-chart-error', attr: { role: 'alert' }, parent: card });
	errorLine.hidden = true;
	if (!readonly) setText(element(doc, 'p', { cls: 'anyview-dialog-message', parent: card }), '留空的格子是缺失值，图中留出空档；填 0 是零，图中是零长度的柱子。');

	const title = element(doc, 'input', { cls: 'anyview-dialog-input', attr: { name: 'title', type: 'text', 'aria-label': '标题', placeholder: '无标题' } });
	title.value = draft.title;
	title.disabled = readonly;
	const legend = element(doc, 'input', { attr: { name: 'legend', type: 'checkbox' } });
	legend.checked = draft.legend;
	legend.disabled = readonly;
	const top: HTMLElement[] = [];
	// The kind goes first when a chart is made; a chart that is in the document keeps its kind.
	if (creating) {
		const select = element(doc, 'select', { cls: 'anyview-dialog-input', attr: { name: 'kind', 'aria-label': '图表类型' } });
		for (const [value, name] of CHART_KINDS) element(doc, 'option', { text: name, attr: { value }, parent: select });
		select.value = kindOf(draft);
		select.addEventListener('change', () => {
			read();
			const chosen = CHART_KINDS.find((one) => one[0] === select.value) ?? CHART_KINDS[0]!;
			draft.kind = chosen[2];
			draft.barDirection = chosen[3];
			// A pie chart has one series: the first stays.
			if (draft.kind === 'pie') draft.series = draft.series.slice(0, 1);
			rebuild();
			refresh();
		});
		top.push(field('图表类型', select));
	}
	top.push(field('标题', title), field('显示图例', legend));
	form.append(...top, tableWrap, changes, previewTitle, preview, legendLine);

	/** Takes what was typed as the draft. */
	const read = (): void => {
		draft.title = title.value;
		draft.legend = legend.checked;
		for (const input of Array.from(table.querySelectorAll<HTMLInputElement>('input[data-series]'))) draft.series[Number(input.dataset.series)]!.name = input.value;
		for (const input of Array.from(table.querySelectorAll<HTMLInputElement>('input[data-row]'))) {
			const row = Number(input.dataset.row);
			const column = Number(input.dataset.col);
			if (column === 0) draft.categories[row] = input.value;
			else draft.series[column - 1]!.values[row] = input.value;
		}
	};
	/** Puts the draft into the table: a column for the categories, one for each series, and one for taking a category away. What was typed is read before, by whoever changes the draft. */
	const rebuild = (): void => {
		clear(head);
		clear(body);
		const headRow = element(doc, 'tr', { parent: head });
		setText(element(doc, 'th', { parent: headRow, attr: { scope: 'col' } }), '分类');
		draft.series.forEach((one, index) => {
			const cell = element(doc, 'th', { parent: headRow, attr: { scope: 'col' } });
			const input = element(doc, 'input', { cls: 'anyview-dialog-input anyview-chart-name', attr: { type: 'text', 'aria-label': `系列 ${index + 1} 的名字`, 'data-series': index }, parent: cell });
			input.value = one.name;
			input.disabled = readonly;
			cell.appendChild(element(doc, 'span', { cls: `anyview-chart-swatch anyview-chart-s${index % 6}`, attr: { 'aria-hidden': 'true' } }));
		});
		element(doc, 'th', { parent: headRow, attr: { scope: 'col' } });
		draft.categories.forEach((category, row) => {
			const line = element(doc, 'tr', { parent: body });
			const name = element(doc, 'input', { cls: 'anyview-dialog-input', attr: { type: 'text', 'aria-label': `第 ${row + 1} 行的分类`, 'data-row': row, 'data-col': 0 }, parent: element(doc, 'td', { parent: line }) });
			name.value = category;
			name.disabled = readonly;
			draft.series.forEach((one, index) => {
				const value = element(doc, 'input', { cls: 'anyview-dialog-input anyview-chart-value', attr: { type: 'text', inputmode: 'decimal', 'aria-label': `第 ${row + 1} 行 ${one.name}`, 'data-row': row, 'data-col': index + 1 }, parent: element(doc, 'td', { parent: line }) });
				value.value = one.values[row] ?? '';
				value.disabled = readonly;
			});
			const last = element(doc, 'td', { parent: line });
			if (readonly) return;
			const remove = element(doc, 'button', { text: '删', cls: 'anyview-button', attr: { type: 'button', 'aria-label': `删去第 ${row + 1} 行`, 'data-remove': row }, parent: last });
			remove.disabled = draft.categories.length <= 1;
		});
	};
	/** Draws the preview and the legend from the draft, and shows what can be changed. */
	const refresh = (): void => {
		drawPreviewChart(doc, preview, draft);
		setText(previewTitle, draft.title.trim() === '' ? '（无标题）' : draft.title);
		clear(legendLine);
		if (draft.legend) {
			draft.series.forEach((one, index) => {
				const item = element(doc, 'li', { cls: 'anyview-chart-legend-item', parent: legendLine });
				item.appendChild(element(doc, 'span', { cls: `anyview-chart-swatch anyview-chart-s${index % 6}`, attr: { 'aria-hidden': 'true' } }));
				item.appendChild(element(doc, 'span', { text: one.name }));
			});
		}
		// A pie chart has one series; one series is the least.
		if (addSeries) addSeries.hidden = draft.kind === 'pie';
		if (dropSeries) dropSeries.hidden = draft.kind === 'pie' || draft.series.length <= 1;
	};
	let addSeries: HTMLButtonElement | null = null;
	let dropSeries: HTMLButtonElement | null = null;
	if (!readonly) {
		const addRow = element(doc, 'button', { text: '＋分类', cls: 'anyview-button', attr: { type: 'button' }, parent: changes });
		addRow.addEventListener('click', () => {
			read();
			draft.categories.push('');
			for (const one of draft.series) one.values.push('');
			rebuild();
			refresh();
			body.querySelector<HTMLInputElement>(`input[data-row="${draft.categories.length - 1}"][data-col="0"]`)?.focus();
		});
		addSeries = element(doc, 'button', { text: '＋系列', cls: 'anyview-button', attr: { type: 'button' }, parent: changes });
		addSeries.addEventListener('click', () => {
			read();
			draft.series.push({ name: `系列 ${draft.series.length + 1}`, values: draft.categories.map(() => '') });
			rebuild();
			refresh();
		});
		dropSeries = element(doc, 'button', { text: '－系列', cls: 'anyview-button', attr: { type: 'button' }, parent: changes });
		dropSeries.addEventListener('click', () => {
			read();
			draft.series.pop();
			rebuild();
			refresh();
		});
	}
	table.addEventListener('click', (event) => {
		const target = isElement(event.target) ? event.target.closest<HTMLButtonElement>('button[data-remove]') : null;
		if (!target || target.disabled) return;
		read();
		const row = Number(target.dataset.remove);
		draft.categories.splice(row, 1);
		for (const one of draft.series) one.values.splice(row, 1);
		rebuild();
		refresh();
	});
	table.addEventListener('input', () => {
		read();
		refresh();
	});
	const actions = element(doc, 'div', { cls: 'anyview-dialog-actions', parent: form });
	rebuild();
	refresh();
	return new Promise((resolve) => {
		let done = false;
		let withHost = (): void => {};
		let withEscape = (): void => {};
		const finish = (model: ChartModel | null): void => {
			if (done) return;
			done = true;
			options.signal?.removeEventListener('abort', cancel);
			withEscape();
			withHost();
			layer.remove();
			resolve(model);
		};
		const cancel = (): void => finish(null);
		const submit = (): void => {
			read();
			errorLine.hidden = true;
			try {
				finish(modelOf(draft));
			} catch (error) {
				// Said in the panel, which stays: the numbers can be put right.
				setText(errorLine, error instanceof Error ? error.message : String(error));
				errorLine.hidden = false;
			}
		};
		element(doc, 'button', { text: readonly ? '关闭' : '取消', cls: 'anyview-button', attr: { type: 'button' }, parent: actions }).addEventListener('click', cancel);
		if (!readonly) element(doc, 'button', { text: '确定', cls: 'anyview-button mod-cta', attr: { type: 'submit' }, parent: actions });
		form.addEventListener('submit', (event) => {
			event.preventDefault();
			submit();
		});
		options.signal?.addEventListener('abort', cancel, { once: true });
		withHost = endWithHost(doc, host, cancel);
		withEscape = endOnEscape(doc, layer, cancel);
		window.setTimeout(() => table.querySelector<HTMLInputElement>('input')?.focus(), 0);
	});
}
