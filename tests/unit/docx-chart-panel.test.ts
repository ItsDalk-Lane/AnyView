import { describe, expect, it } from 'vitest';
import { draftOf, chartGeometry, modelOf, newDraft, PREVIEW_BOX } from '../../src/office/docx/chart-panel';
import type { ChartModel } from '../../src/office/docx/charts';

const model = (overrides: Partial<ChartModel>): ChartModel => ({ kind: 'bar', barDirection: 'col', title: '', legend: true, categories: ['一', '二'], series: [{ name: '甲', values: [1, 2] }], source: null, readonly: null, ...overrides });

describe('the chart data panel: what it reads, what it refuses, and what it draws from the series (W03)', () => {
	it('reads a draft as a model: an empty cell is a missing value, a zero is a zero, and what is not a number is refused with its place', () => {
		const made = modelOf({ kind: 'line', barDirection: 'col', title: ' 两条线 ', legend: false, categories: [' 一 ', '二', '三'], series: [{ name: ' 甲 ', values: ['1', '', '0'] }, { name: '乙', values: ['-2.5', '3', '2e1'] }], readonly: null });
		expect(made.title).toBe('两条线');
		expect(made.legend).toBe(false);
		expect(made.categories).toEqual(['一', '二', '三']);
		expect(made.series[0]).toEqual({ name: '甲', values: [1, null, 0] });
		expect(made.series[1]!.values).toEqual([-2.5, 3, 20]);
		expect(made.readonly).toBeNull();
		expect(made.source).toBeNull();
		expect(() => modelOf({ kind: 'line', barDirection: 'col', title: '', legend: true, categories: ['一'], series: [{ name: '乙', values: ['x'] }], readonly: null })).toThrow('「一」在「乙」里的值不是数字：x');
		expect(() => modelOf({ kind: 'pie', barDirection: 'col', title: '', legend: true, categories: ['一'], series: [{ name: '甲', values: ['1'] }, { name: '乙', values: ['2'] }], readonly: null })).toThrow('饼图只能有一个系列');
		expect(() => modelOf({ kind: 'pie', barDirection: 'col', title: '', legend: true, categories: ['一'], series: [{ name: '甲', values: ['-1'] }], readonly: null })).toThrow('饼图不能画负数');
		expect(() => modelOf({ kind: 'bar', barDirection: 'col', title: '', legend: true, categories: ['一', ' '], series: [{ name: '甲', values: ['1', '2'] }], readonly: null })).toThrow('第 2 行的分类没有名字');
		expect(() => modelOf({ kind: 'bar', barDirection: 'col', title: '', legend: true, categories: ['一'], series: [{ name: '', values: ['1'] }], readonly: null })).toThrow('第 1 个系列没有名字');
		expect(() => modelOf({ kind: 'bar', barDirection: 'col', title: '', legend: true, categories: [], series: [{ name: '甲', values: [] }], readonly: null })).toThrow('至少要有一个分类');
		expect(() => modelOf({ kind: 'bar', barDirection: 'col', title: '', legend: true, categories: ['一'], series: [], readonly: null })).toThrow('至少要有一个系列');
		// A series with fewer values than there are categories: the rest are missing.
		expect(modelOf({ kind: 'bar', barDirection: 'col', title: '', legend: true, categories: ['一', '二', '三'], series: [{ name: '甲', values: ['4'] }], readonly: null }).series[0]!.values).toEqual([4, null, null]);
	});

	it('makes a draft of a model as it is, with a missing value as an empty cell, and a draft for a chart that is made', () => {
		const draft = draftOf(model({ categories: ['一', '二', '三'], series: [{ name: '甲', values: [1, null, 0] }, { name: '乙', values: [null, 2] }], readonly: '外部工作簿' }));
		expect(draft).toEqual({ kind: 'bar', barDirection: 'col', title: '', legend: true, categories: ['一', '二', '三'], series: [{ name: '甲', values: ['1', '', '0'] }, { name: '乙', values: ['', '2', ''] }], readonly: '外部工作簿' });
		// What was read is written back as it was.
		const again = modelOf({ ...draft, readonly: null });
		expect(again.series.map((one) => one.values)).toEqual([[1, null, 0], [null, 2, null]]);
		const fresh = newDraft();
		expect(modelOf(fresh).series[0]!.values).toEqual([null, null, null]);
		expect(fresh.categories).toHaveLength(3);
	});

	it('draws bars from the values: a missing value has no bar, a zero has one of no height, and the scale holds every value with zero', () => {
		const drawn = chartGeometry(model({ categories: ['一', '二', '三', '四'], series: [{ name: '甲', values: [10, null, 0, 5] }, { name: '乙', values: [null, 20, -10, 5] }] }));
		expect(drawn.bars.map((one) => [one.series, one.point])).toEqual([[0, 0], [0, 2], [0, 3], [1, 1], [1, 2], [1, 3]]);
		// The scale runs from the lowest value to a round number above the highest, by ticks of 10, with zero in it.
		expect(drawn.range).toEqual({ low: -10, high: 20 });
		expect(drawn.ticks).toEqual([-10, 0, 10, 20]);
		const span = PREVIEW_BOX.bottom - PREVIEW_BOX.top;
		const yOf = (value: number): number => PREVIEW_BOX.top + (span * (20 - value)) / 30;
		expect(drawn.zero).toBeCloseTo(yOf(0), 1);
		const of = (series: number, point: number) => drawn.bars.find((one) => one.series === series && one.point === point)!;
		// 10 reaches from zero a third of the way up; -10 as far down from zero; 0 has no height at all.
		expect(of(0, 0).y).toBeCloseTo(yOf(10), 1);
		expect(of(0, 0).y + of(0, 0).height).toBeCloseTo(yOf(0), 1);
		expect(of(1, 2).y).toBeCloseTo(yOf(0), 1);
		expect(of(1, 2).y + of(1, 2).height).toBeCloseTo(PREVIEW_BOX.bottom, 1);
		expect(of(0, 2).height).toBe(0);
		// The bars of a category stand side by side inside its band, the first series on the left.
		expect(of(0, 3).x).toBeLessThan(of(1, 3).x);
		expect(of(1, 3).x).toBe(of(0, 3).x + of(0, 3).width);
		expect(drawn.labels.map((one) => one.text)).toEqual(['一', '二', '三', '四', '-10', '0', '10', '20']);
		// A tick above the highest value and below the lowest, when a round step puts them there.
		expect(chartGeometry(model({ categories: ['一'], series: [{ name: '甲', values: [20] }] })).ticks).toEqual([0, 5, 10, 15, 20]);
		// Bars across the page: the same numbers along the upright, each starting from zero.
		const across = chartGeometry(model({ barDirection: 'row', categories: ['一', '二'], series: [{ name: '甲', values: [3, -3] }] }));
		expect(across.range).toEqual({ low: -4, high: 4 });
		expect(across.ticks).toEqual([-4, -2, 0, 2, 4]);
		const zero = PREVIEW_BOX.left + ((PREVIEW_BOX.right - PREVIEW_BOX.left) * 4) / 8;
		expect(across.zero).toBeCloseTo(zero, 1);
		expect(across.bars[0]!.x).toBeCloseTo(zero, 1);
		expect(across.bars[0]!.x + across.bars[0]!.width).toBeCloseTo(PREVIEW_BOX.left + ((PREVIEW_BOX.right - PREVIEW_BOX.left) * 7) / 8, 1);
		expect(across.bars[0]!.width).toBe(across.bars[1]!.width);
		expect(across.bars[1]!.x + across.bars[1]!.width).toBeCloseTo(zero, 1);
		// Every value above zero, and all the same: the scale still has room above them, to the next round number.
		const flat = chartGeometry(model({ categories: ['一'], series: [{ name: '甲', values: [7, 7] }] }));
		expect(flat.range).toEqual({ low: 0, high: 8 });
		expect(flat.ticks).toEqual([0, 2, 4, 6, 8]);
	});

	it('draws a line per series, broken where a value is missing, and a slice per value of a pie', () => {
		const lines = chartGeometry(model({ kind: 'line', categories: ['一', '二', '三', '四', '五'], series: [{ name: '甲', values: [1, null, 3, 4, null] }, { name: '乙', values: [null, null, null, null, 5] }, { name: '丙', values: [null, null, null, null, null] }] }));
		// Two stretches for the first series: 一 alone, and 三 to 四; nothing joins across the gap.
		expect(lines.lines.map((one) => one.series)).toEqual([0]);
		expect(lines.lines[0]!.d.match(/ M/g)).toHaveLength(2);
		expect(lines.lines[0]!.d.match(/ L/g)).toHaveLength(1);
		// The second series has one value alone: no line, but its dot where the fifth category stands; the third has nothing at all.
		expect(lines.dots.map((one) => one.series)).toEqual([0, 0, 0, 1]);
		expect(lines.dots[3]!.x).toBeCloseTo(PREVIEW_BOX.left + ((PREVIEW_BOX.right - PREVIEW_BOX.left) / 5) * 4.5, 1);
		const pie = chartGeometry(model({ kind: 'pie', categories: ['一', '二', '三'], series: [{ name: '甲', values: [1, 3, null] }] }));
		expect(pie.slices.map((one) => one.point)).toEqual([0, 1]);
		expect(pie.slices[0]!.d).toContain(' A ');
		expect(pie.slices[1]!.d).toContain(' 0 1 1 ');
		expect(pie.labels.map((one) => one.text)).toEqual(['一', '二']);
		// One value alone is the whole circle.
		const whole = chartGeometry(model({ kind: 'pie', categories: ['一', '二'], series: [{ name: '甲', values: [0, 4] }] }));
		expect(whole.slices.map((one) => one.point)).toEqual([1]);
		expect(whole.slices[0]!.d.startsWith('M ')).toBe(true);
		expect(whole.slices[0]!.d).not.toContain(' L ');
		// Nothing to draw: no slices, and no division by zero.
		expect(chartGeometry(model({ kind: 'pie', categories: ['一'], series: [{ name: '甲', values: [null] }] })).slices).toEqual([]);
	});
});
