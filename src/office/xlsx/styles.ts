/**
 * How cells are formatted, as the file keeps them: the number format, the
 * font, the fill, the borders and the alignment of each style a cell points
 * at, and the cells of a rectangle with the style of each. The engine edits
 * cells and their formats but does not say what a cell looks like; a copy
 * made here needs that, to give the cells it is pasted into the same look.
 */
import type { RangeStylePatch, XlsxCellValue, XlsxErrorValue } from '@betteroffice/xlsx';
import { AppError } from '../../core/contracts';
import { DocxPackage, childIn, childrenIn, elementsIn, rootOf, type XmlElement } from '../docx/package';
import { SHEET_NS, a1Of, refToA1 } from './sheet-cells';
import { copiedFormula } from './formula';
import { sheetsOf } from './sheets';

const M = SHEET_NS.main;
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';

/** What one style says: the number format as a pattern (`null` for General), and what of it the engine can set again. */
export type CellFormats = { numberFormat: string | null; patch: RangeStylePatch };

type Styles = { patterns: Map<number, string>; fonts: XmlElement[]; fills: XmlElement[]; borders: XmlElement[]; cells: XmlElement[]; theme: string[] | null };

/** A cell of the file: what it holds and the number of its style. */
export type FiledCell = { style: number; value: XlsxCellValue; formula: string | null };

/** The number formats Excel has built in, as patterns; a file names them by number. */
const BUILT_IN: Record<number, string> = {
	1: '0', 2: '0.00', 3: '#,##0', 4: '#,##0.00', 9: '0%', 10: '0.00%', 11: '0.00E+00', 12: '# ?/?', 13: '# ??/??',
	14: 'mm-dd-yy', 15: 'd-mmm-yy', 16: 'd-mmm', 17: 'mmm-yy', 18: 'h:mm AM/PM', 19: 'h:mm:ss AM/PM', 20: 'h:mm', 21: 'h:mm:ss',
	22: 'm/d/yy h:mm', 37: '#,##0 ;(#,##0)', 38: '#,##0 ;[Red](#,##0)', 39: '#,##0.00;(#,##0.00)', 40: '#,##0.00;[Red](#,##0.00)',
	45: 'mm:ss', 46: '[h]:mm:ss', 47: 'mmmm-00-00', 48: '##0.0E+0', 49: '@',
};

const ERRORS: ReadonlySet<string> = new Set(['#DIV/0!', '#N/A', '#NAME?', '#NULL!', '#NUM!', '#REF!', '#VALUE!', '#SPILL!', '#CALC!']);

/** The colours a file names by number, as Excel's palette has them. */
const PALETTE: Record<number, string> = {
	8: '000000', 9: 'ffffff', 10: 'ff0000', 11: '00ff00', 12: '0000ff', 13: 'ffff00', 14: 'ff00ff', 15: '00ffff',
	16: '000000', 17: 'ffffff', 18: 'ff0000', 19: '00ff00', 20: '0000ff', 21: 'ffff00', 22: 'ff00ff', 23: '00ffff',
	24: '800000', 25: '008000', 26: '000080', 27: '808000', 28: '800080', 29: '008080', 30: 'c0c0c0', 31: '808080',
	32: '9999ff', 33: '993366', 34: 'ffffcc', 35: 'ccffff', 36: '660066', 37: 'ff8080', 38: '0066cc', 39: 'ccccff',
	40: '000080', 41: 'ff00ff', 42: 'ffff00', 43: '00ffff', 44: '800080', 45: '800000', 46: '008080', 47: '0000ff',
	48: '00ccff', 49: 'ccffff', 50: 'ccffcc', 51: 'ffff99', 52: '99ccff', 53: 'ff99cc', 54: 'cc99ff', 55: 'ffcc99',
	56: '3366ff', 57: '33cccc', 58: '99cc00', 59: 'ffcc00', 60: 'ff9900', 61: 'ff6600', 62: '666699', 63: '969696',
	64: '003366', 65: '339966', 66: '003300', 67: '333300', 68: '993300', 69: '993366', 70: '333399', 71: '333333',
};

/** A colour from its hue (a share of a turn), saturation and lightness, as six hex digits. */
function hsl(hue: number, saturation: number, light: number): string {
	const channel = (offset: number): number => {
		const k = (offset + hue * 12) % 12;
		const value = light - saturation * Math.min(light, 1 - light) * Math.max(-1, Math.min(k - 3, 9 - k, 1));
		return Math.round(value * 255);
	};
	return [channel(0), channel(8), channel(4)].map((one) => one.toString(16).padStart(2, '0')).join('');
}

/** A colour made lighter or darker by a tint from -1 to 1, as Excel writes one. */
function tinted(rgb: string, tint: number): string {
	const channels = [0, 2, 4].map((at) => Number.parseInt(rgb.slice(at, at + 2), 16) / 255);
	const largest = Math.max(...channels);
	const smallest = Math.min(...channels);
	const light = (largest + smallest) / 2;
	if (largest === smallest || tint === 0) return rgb;
	const difference = largest - smallest;
	const saturation = difference / (1 - Math.abs(2 * light - 1));
	const hue = largest === channels[0] ? (channels[1]! - channels[2]!) / difference + (channels[1]! < channels[2]! ? 6 : 0) : largest === channels[1] ? (channels[2]! - channels[0]!) / difference + 2 : (channels[0]! - channels[1]!) / difference + 4;
	return hsl(hue / 6, saturation, tint < 0 ? light * (1 + tint) : light * (1 - tint) + tint);
}

/** The theme's colours in the order a cell's `theme` number names them: light and dark first, then the accents. */
function themeOf(pkg: DocxPackage): string[] | null {
	const part = pkg.has('xl/theme/theme1.xml') ? 'xl/theme/theme1.xml' : ([...pkg.parts.keys()].find((one) => /^xl\/theme\/theme\d+\.xml$/.test(one)) ?? null);
	const doc = part ? pkg.xml(part) : null;
	const holder = doc ? elementsIn(doc, A, 'clrScheme')[0] : null;
	if (!holder) return null;
	const order = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'];
	return order.map((name) => {
		const one = childIn(holder, A, name);
		const system = childIn(one, A, 'sysClr')?.getAttribute('lastClr');
		const rgb = childIn(one, A, 'srgbClr')?.getAttribute('val');
		return (system ?? rgb ?? '000000').slice(-6).toLowerCase();
	});
}

const cache = new WeakMap<DocxPackage, Styles>();

function stylesOf(pkg: DocxPackage): Styles {
	const cached = cache.get(pkg);
	if (cached) return cached;
	const doc = pkg.xml('xl/styles.xml');
	if (!doc) throw new AppError('format-mismatch', '包缺少样式部件');
	const root = rootOf(doc);
	const styles: Styles = {
		patterns: new Map(childrenIn(childIn(root, M, 'numFmts'), M, 'numFmt').map((one) => [Number(one.getAttribute('numFmtId') ?? '0'), one.getAttribute('formatCode') ?? ''])),
		fonts: childrenIn(childIn(root, M, 'fonts'), M, 'font'),
		fills: childrenIn(childIn(root, M, 'fills'), M, 'fill'),
		borders: childrenIn(childIn(root, M, 'borders'), M, 'border'),
		cells: childrenIn(childIn(root, M, 'cellXfs'), M, 'xf'),
		theme: themeOf(pkg),
	};
	cache.set(pkg, styles);
	return styles;
}

/** A colour as the engine takes it, `#rrggbb`; null for one that cannot be said, as an automatic colour. */
function colorOf(node: XmlElement | null, theme: string[] | null): string | null {
	if (!node) return null;
	const rgb = node.getAttribute('rgb');
	if (rgb && /^[0-9a-f]{6,8}$/i.test(rgb)) return `#${rgb.slice(-6).toLowerCase()}`;
	const indexed = node.getAttribute('indexed');
	if (indexed !== null) return PALETTE[Number(indexed)] ? `#${PALETTE[Number(indexed)]}` : null;
	const which = node.getAttribute('theme');
	const base = which !== null && theme ? theme[Number(which)] : undefined;
	return base ? `#${tinted(base, Number(node.getAttribute('tint') ?? '0'))}` : null;
}

const isOn = (one: XmlElement | null): boolean => one !== null && !['0', 'false', 'off'].includes(one.getAttribute('val') ?? '1');

const LINE_STYLES: Record<string, string> = {
	thin: 'solid', medium: 'solid', thick: 'solid', hair: 'solid', dashed: 'dashed', mediumDashed: 'dashed', dashDot: 'dashed', mediumDashDot: 'dashed',
	dashDotDot: 'dashed', mediumDashDotDot: 'dashed', slantDashDot: 'dashed', dotted: 'dotted', mediumDotted: 'dotted', double: 'double',
};

const EDGES = ['left', 'right', 'top', 'bottom'] as const;

/** What the borders of a style say, where they can be said as one preset with one kind of line: all four sides, or one side. */
function borderPatch(border: XmlElement, theme: string[] | null): RangeStylePatch['border'] {
	const drawn = EDGES.flatMap((name, at) => {
		const one = childIn(border, M, name);
		const style = one?.getAttribute('style') ?? '';
		return style === '' ? [] : [{ at, style, color: colorOf(childIn(one, M, 'color'), theme) }];
	});
	if (drawn.length === 0 || (drawn.length !== 4 && drawn.length !== 1)) return undefined;
	const first = drawn[0]!;
	const line = LINE_STYLES[first.style] ?? 'solid';
	const color = first.color ?? undefined;
	return { preset: drawn.length === 4 ? 'outer' : EDGES[first.at], style: line as 'solid' | 'dashed' | 'dotted' | 'double', ...(color ? { color } : {}) };
}

/** The formats of the style a cell points at by its number: its number format, and the look of it the engine can set. */
export function formatsOf(pkg: DocxPackage, style: number): CellFormats {
	const styles = stylesOf(pkg);
	const cell = styles.cells[style] ?? styles.cells[0];
	if (!cell) return { numberFormat: null, patch: {} };
	const id = Number(cell.getAttribute('numFmtId') ?? '0');
	const font = styles.fonts[Number(cell.getAttribute('fontId') ?? '0')] ?? null;
	const fill = styles.fills[Number(cell.getAttribute('fillId') ?? '0')] ?? null;
	const border = styles.borders[Number(cell.getAttribute('borderId') ?? '0')] ?? null;
	const alignment = childIn(cell, M, 'alignment');
	// What is not set would stay as the cell had it, so what the style leaves at its default is cleared where the engine can clear it.
	const clear: RangeStylePatch['clear'] = [];
	const patch: RangeStylePatch = {};
	if (isOn(childIn(font, M, 'b'))) patch.bold = true;
	else clear.push('bold');
	if (isOn(childIn(font, M, 'i'))) patch.italic = true;
	else clear.push('italic');
	if (isOn(childIn(font, M, 'strike'))) patch.strikethrough = true;
	else clear.push('strikethrough');
	const name = childIn(font, M, 'name')?.getAttribute('val');
	if (name) patch.fontFamily = name;
	const size = Number(childIn(font, M, 'sz')?.getAttribute('val') ?? 'NaN');
	if (Number.isFinite(size)) patch.fontSize = size;
	const textColor = colorOf(childIn(font, M, 'color'), styles.theme);
	if (textColor) patch.textColor = textColor;
	else clear.push('textColor');
	const pattern = childIn(fill, M, 'patternFill');
	const fillColor = pattern?.getAttribute('patternType') === 'solid' ? colorOf(childIn(pattern, M, 'fgColor'), styles.theme) : null;
	if (fillColor) patch.fillColor = fillColor;
	else clear.push('fillColor');
	const edge = border ? borderPatch(border, styles.theme) : undefined;
	patch.border = edge ?? { preset: 'none' };
	const horizontal = alignment?.getAttribute('horizontal');
	if (horizontal === 'left' || horizontal === 'center' || horizontal === 'right') patch.horizontalAlignment = horizontal;
	const vertical = alignment?.getAttribute('vertical');
	if (vertical === 'top' || vertical === 'center' || vertical === 'bottom') patch.verticalAlignment = vertical === 'center' ? 'middle' : vertical;
	patch.textWrapping = alignment?.getAttribute('wrapText') === '1' ? 'wrap' : 'overflow';
	if (clear.length > 0) patch.clear = clear;
	return { numberFormat: id === 0 ? null : (styles.patterns.get(id) ?? BUILT_IN[id] ?? null), patch };
}

/** The text of a cell's text, or of a shared string; what is only a guide to how it is read is left out. */
const textOf = (node: XmlElement | null): string => (node ? elementsIn(node, M, 't').filter((one) => one.parentNode?.localName !== 'rPh').map((one) => one.textContent ?? '').join('') : '');

function sharedStrings(pkg: DocxPackage): string[] {
	// The root of the part is the table of strings itself.
	const doc = pkg.xml('xl/sharedStrings.xml');
	return doc ? childrenIn(rootOf(doc), M, 'si').map(textOf) : [];
}

/** The cells of a rectangle of a sheet as the file keeps them, by its first and last cell from 1. A cell the file does not write is empty with the default style; a formula a group of cells share is written out for each as that cell means it. */
export function filedCells(pkg: DocxPackage, sheet: string, first: { column: number; row: number }, last: { column: number; row: number }): FiledCell[][] {
	const part = sheetsOf(pkg).find((one) => one.name === sheet)?.part;
	const doc = part ? pkg.xml(part) : null;
	if (!part || !doc) throw new AppError('unsupported', `工作簿里没有工作表「${sheet}」`);
	const strings = sharedStrings(pkg);
	const cells = new Map(elementsIn(childIn(rootOf(doc), M, 'sheetData'), M, 'c').map((one) => [one.getAttribute('r') ?? '', one]));
	const masters = new Map<string, { formula: string; column: number; row: number }>();
	for (const [reference, cell] of cells) {
		const formula = childIn(cell, M, 'f');
		if (formula?.getAttribute('t') === 'shared' && (formula.textContent ?? '') !== '') masters.set(formula.getAttribute('si') ?? '', { formula: formula.textContent ?? '', ...refToA1(reference) });
	}
	const valueOf = (cell: XmlElement): XlsxCellValue => {
		const type = cell.getAttribute('t') ?? 'n';
		const raw = childIn(cell, M, 'v')?.textContent ?? '';
		if (type === 's' || type === 'inlineStr' || type === 'str' || type === 'd') {
			const text = type === 's' ? (strings[Number(raw)] ?? '') : type === 'inlineStr' ? textOf(childIn(cell, M, 'is')) : raw;
			return text === '' ? { kind: 'empty' } : { kind: 'text', value: text };
		}
		if (type === 'b') return { kind: 'bool', value: raw === '1' };
		if (type === 'e') return raw !== '' && ERRORS.has(raw) ? { kind: 'error', value: raw as XlsxErrorValue } : { kind: 'empty' };
		const number = Number(raw);
		return raw !== '' && Number.isFinite(number) ? { kind: 'number', value: number } : { kind: 'empty' };
	};
	const out: FiledCell[][] = [];
	for (let row = first.row; row <= last.row; row++) {
		const line: FiledCell[] = [];
		for (let column = first.column; column <= last.column; column++) {
			const reference = a1Of(column, row);
			const cell = cells.get(reference);
			if (!cell) {
				line.push({ style: 0, value: { kind: 'empty' }, formula: null });
				continue;
			}
			const node = childIn(cell, M, 'f');
			const text = node?.textContent ?? '';
			const master = node && text === '' ? masters.get(node.getAttribute('si') ?? '') : undefined;
			line.push({
				style: Number(cell.getAttribute('s') ?? '0'),
				value: valueOf(cell),
				formula: text !== '' ? text : master ? copiedFormula(master.formula, row - master.row, column - master.column) : null,
			});
		}
		out.push(line);
	}
	return out;
}
