/**
 * Conditional formats as the file keeps them: rules that give cells a look
 * when what they hold compares to values a certain way. The engine reads them
 * and paints them, but has no way to add one; so a rule is added here, in the
 * file, and the workbook is opened again.
 *
 * What a file already holds is left as it is. A rule that is not understood is
 * kept where it was, with the place in the order of the rules it had.
 */
import { AppError } from '../../core/contracts';
import { childIn, childrenIn, elementsIn, rootOf, type XmlElement, type XmlDocument } from '../docx/package';
import { DocxPackage } from '../docx/package';
import { a1Of, refToA1 } from './sheet-cells';
import { areaOf, sheetsOf, sheetDoc, type Area } from './sheets';

const M = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

/** How a cell's value is compared: with one value, or with the two ends of a range. */
export const COMPARISONS = {
	greaterThan: { label: '大于', values: 1 },
	lessThan: { label: '小于', values: 1 },
	equal: { label: '等于', values: 1 },
	greaterThanOrEqual: { label: '大于或等于', values: 1 },
	lessThanOrEqual: { label: '小于或等于', values: 1 },
	between: { label: '介于', values: 2 },
	notBetween: { label: '不介于', values: 2 },
} as const;
export type Comparison = keyof typeof COMPARISONS;

/** A rule to add: how the cells are compared, with which numbers, and the colour they are filled with. */
export type Rule = { comparison: Comparison; values: number[]; fill: string };

/** A rule as the file keeps it: `dxf` is the place of what it changes in a cell's look, among the differential formats; `fill` the colour it fills the cell with. */
export type KeptRule = { sqref: string; kind: string; operator: string | null; formulas: string[]; priority: number; dxf: string | null; fill: string | null };

const ref = (area: Area): string => a1Of(area.first.column, area.first.row) + (area.first.column === area.last.column && area.first.row === area.last.row ? '' : `:${a1Of(area.last.column, area.last.row)}`);

/** The conditional rules of a worksheet, in the order the file lists them. */
export function rulesOf(doc: XmlDocument): KeptRule[] {
	const out: KeptRule[] = [];
	for (const holder of childrenIn(rootOf(doc), M, 'conditionalFormatting')) {
		for (const rule of childrenIn(holder, M, 'cfRule')) {
			out.push({
				sqref: holder.getAttribute('sqref') ?? '',
				kind: rule.getAttribute('type') ?? '',
				operator: rule.getAttribute('operator'),
				formulas: childrenIn(rule, M, 'formula').map((one) => one.textContent ?? ''),
				priority: Number(rule.getAttribute('priority') ?? '0'),
				dxf: rule.getAttribute('dxfId'),
				fill: null,
			});
		}
	}
	return out;
}

/** The element holding the differential formats of the style sheet — each is what a conditional rule changes in a cell's look — made where the style sheet's order puts it when there is none: after the cell styles, before the table styles. */
function formatsOf(pkg: DocxPackage): XmlElement {
	const doc = pkg.xml('xl/styles.xml');
	if (!doc) throw new AppError('format-mismatch', '包缺少样式部件');
	const root = rootOf(doc);
	const existing = childIn(root, M, 'dxfs');
	if (existing) return existing;
	const created = doc.createElementNS(M, 'dxfs');
	root.insertBefore(created, ['tableStyles', 'colors', 'extLst'].map((name) => childIn(root, M, name)).find((one) => one !== null) ?? null);
	return created;
}

/** The colour a differential format fills a cell with, as `#rrggbb`; null when it fills none that is said by its own colour. */
function fillOf(dxf: XmlElement | undefined): string | null {
	const pattern = childIn(childIn(dxf ?? null, M, 'fill'), M, 'patternFill');
	if (!pattern || pattern.getAttribute('patternType') === 'none') return null;
	for (const name of ['bgColor', 'fgColor']) {
		const rgb = childIn(pattern, M, name)?.getAttribute('rgb') ?? '';
		if (/^[0-9a-f]{8}$/i.test(rgb)) return `#${rgb.slice(2).toLowerCase()}`;
	}
	return null;
}

/** The place a colour has among the differential formats, with the fill it gives; made when there is none like it. */
function formatWithFill(pkg: DocxPackage, fill: string): number {
	const doc = pkg.xml('xl/styles.xml');
	if (!doc) throw new AppError('format-mismatch', '包缺少样式部件');
	const holder = formatsOf(pkg);
	const dxfs = childrenIn(holder, M, 'dxf');
	const existing = dxfs.find((one) => fillOf(one) === fill.toLowerCase());
	if (existing) return dxfs.indexOf(existing);
	// A fill is written as a style sheet writes one, within the element that says it is a fill.
	const dxf = doc.createElementNS(M, 'dxf');
	const container = doc.createElementNS(M, 'fill');
	const pattern = doc.createElementNS(M, 'patternFill');
	const background = doc.createElementNS(M, 'bgColor');
	background.setAttribute('rgb', `FF${fill.replace('#', '').toUpperCase()}`);
	pattern.appendChild(background);
	container.appendChild(pattern);
	dxf.appendChild(container);
	holder.appendChild(dxf);
	holder.setAttribute('count', String(dxfs.length + 1));
	return dxfs.length;
}

/** The place in the order of the rules that the next one takes: after every rule the workbook has. */
function nextPriority(pkg: DocxPackage): number {
	let largest = 0;
	for (const one of sheetsOf(pkg)) {
		for (const rule of elementsIn(pkg.xml(one.part)?.documentElement ?? null, M, 'cfRule')) largest = Math.max(largest, Number(rule.getAttribute('priority') ?? '0'));
	}
	return largest + 1;
}

/** Gives a rectangle of a sheet a rule: cells whose value compares to numbers as said are filled with a colour. A rule for the same rectangle and the same comparison is replaced. */
export function addRule(pkg: DocxPackage, doc: XmlDocument, area: Area, rule: Rule): void {
	const comparison = COMPARISONS[rule.comparison];
	if (!comparison || rule.values.length !== comparison.values || rule.values.some((one) => !Number.isFinite(one))) throw new AppError('unsupported', '条件格式的比较方式或数值不对');
	if (!/^#[0-9a-f]{6}$/i.test(rule.fill)) throw new AppError('unsupported', '条件格式的颜色不对');
	const priority = nextPriority(pkg);
	const dxf = formatWithFill(pkg, rule.fill);
	const sqref = ref(area);
	const root = rootOf(doc);
	// The rectangle's rules are kept together: one of the same kind gives way to the new one.
	const same = childrenIn(root, M, 'conditionalFormatting').find((one) => (one.getAttribute('sqref') ?? '').split(/\s+/).includes(sqref)) ?? null;
	if (same) {
		for (const one of childrenIn(same, M, 'cfRule')) {
			if (one.getAttribute('type') === 'cellIs' && one.getAttribute('operator') === rule.comparison) one.parentNode?.removeChild(one);
		}
		if (childrenIn(same, M, 'cfRule').length === 0) same.parentNode?.removeChild(same);
	}
	const holder = (same?.parentNode ? same : null) ?? doc.createElementNS(M, 'conditionalFormatting');
	const element = doc.createElementNS(M, 'cfRule');
	element.setAttribute('type', 'cellIs');
	element.setAttribute('dxfId', String(dxf));
	element.setAttribute('priority', String(priority));
	element.setAttribute('operator', rule.comparison);
	for (const value of rule.values) {
		const formula = doc.createElementNS(M, 'formula');
		formula.textContent = String(value);
		element.appendChild(formula);
	}
	holder.appendChild(element);
	if (holder !== same) {
		holder.setAttribute('sqref', sqref);
		// Where the worksheet's order puts it: after the merged cells, before the validations.
		const anchor = ['dataValidations', 'hyperlinks', 'printOptions', 'pageMargins', 'pageSetup', 'headerFooter', 'rowBreaks', 'colBreaks', 'drawing', 'tableParts', 'extLst']
			.map((name) => childIn(root, M, name))
			.find((one) => one !== null) ?? null;
		const last = childrenIn(root, M, 'conditionalFormatting').pop() ?? null;
		if (last) root.insertBefore(holder, last.nextSibling);
		else root.insertBefore(holder, anchor);
	}
}

/** Takes away every rule that names cells of a rectangle; says how many rectangles of rules went. */
export function removeRules(doc: XmlDocument, area: Area): number {
	const root = rootOf(doc);
	const within = (reference: string): boolean => {
		const [first, second] = reference.split(':');
		const from = refToA1(first ?? 'A1');
		const to = refToA1(second ?? first ?? 'A1');
		return from.column >= area.first.column && to.column <= area.last.column && from.row >= area.first.row && to.row <= area.last.row;
	};
	let removed = 0;
	for (const holder of childrenIn(root, M, 'conditionalFormatting')) {
		const references = (holder.getAttribute('sqref') ?? '').split(/\s+/).filter((one) => one !== '');
		const kept = references.filter((one) => !within(one));
		removed += references.length - kept.length;
		if (kept.length === 0) holder.parentNode?.removeChild(holder);
		else holder.setAttribute('sqref', kept.join(' '));
	}
	return removed;
}

/** The rules of a sheet of the workbook, as the file keeps them, with the colour each fills its cells with. */
export function rulesIn(pkg: DocxPackage, sheet: string): KeptRule[] {
	const part = sheetsOf(pkg).find((one) => one.name === sheet)?.part;
	if (!part) return [];
	const dxfs = childrenIn(formatsOf(pkg), M, 'dxf');
	return rulesOf(sheetDoc(pkg, part)).map((rule) => {
		const at = Number(rule.dxf ?? -1);
		return { ...rule, fill: Number.isInteger(at) && at >= 0 ? fillOf(dxfs[at]) : null };
	});
}

export { areaOf };
