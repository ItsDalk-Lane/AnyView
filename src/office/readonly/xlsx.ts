/**
 * Lightweight read-only XLSX renderer. Shows sheets with cached values,
 * basic cell formatting, merges and sheet switching. Formulas are never
 * recalculated and nothing is written back.
 */
import type { Element as XmlElement } from '@xmldom/xmldom';
import type { Context, Display, Snapshot } from '../../core/contracts';
import { AppError } from '../../core/contracts';
import { clear, documentOf, element } from '../../core/dom';
import {
	attrOf,
	childElements,
	firstChild,
	OoxmlPackage,
	relIdOf,
	rootOf,
	textContentOf,
	DESKTOP_LIMITS,
	MOBILE_LIMITS,
} from './package';
import { createReadonlyChrome, css, showWarnings, SimpleReadonlyDisplay } from './chrome';

const MAX_ROWS_DESKTOP = 1000;
const MAX_COLS_DESKTOP = 100;
const MAX_ROWS_MOBILE = 500;
const MAX_COLS_MOBILE = 60;
const MAX_SHARED_STRINGS = 200_000;
const MAX_SHARED_CHARS = 4_000_000;

type CellStyle = {
	numFmtCode: string;
	dateStyle: boolean;
	bold: boolean;
	italic: boolean;
	underline: boolean;
	color: string | null;
	fill: string | null;
	horizontal: string | null;
	vertical: string | null;
	wrap: boolean;
};

type Styles = {
	xfs: CellStyle[];
	defaultStyle: CellStyle;
};

type SheetInfo = {
	name: string;
	state: string;
	part: string;
};

const EMPTY_STYLE: CellStyle = {
	numFmtCode: 'General',
	dateStyle: false,
	bold: false,
	italic: false,
	underline: false,
	color: null,
	fill: null,
	horizontal: null,
	vertical: null,
	wrap: false,
};

function columnLetter(col: number): string {
	let index = col + 1;
	let out = '';
	while (index > 0) {
		const rem = (index - 1) % 26;
		out = String.fromCharCode(65 + rem) + out;
		index = Math.floor((index - 1) / 26);
	}
	return out;
}

function parseCellRef(ref: string): { row: number; col: number } | null {
	const clean = ref.replace(/\$/g, '').toUpperCase();
	const match = clean.match(/^([A-Z]+)(\d+)$/);
	if (!match) return null;
	const letters = match[1]!;
	let col = 0;
	for (const ch of letters) col = col * 26 + (ch.charCodeAt(0) - 64);
	const row = Number(match[2]);
	if (!Number.isFinite(row) || row < 1 || col < 1) return null;
	return { row, col: col - 1 };
}

function parseRange(ref: string): { r1: number; c1: number; r2: number; c2: number } | null {
	const parts = ref.split(':');
	const start = parseCellRef(parts[0] ?? '');
	const end = parts.length > 1 ? parseCellRef(parts[1] ?? '') : start;
	if (!start || !end) return null;
	return {
		r1: Math.min(start.row, end.row),
		c1: Math.min(start.col, end.col),
		r2: Math.max(start.row, end.row),
		c2: Math.max(start.col, end.col),
	};
}

function colorFromElement(parent: XmlElement | null): string | null {
	if (!parent) return null;
	const rgb = attrOf(parent, 'rgb');
	if (rgb && /^[0-9a-f]{6}$/i.test(rgb)) return `#${rgb}`;
	if (rgb && /^[0-9a-f]{8}$/i.test(rgb)) return `#${rgb.slice(2)}`;
	const indexed = attrOf(parent, 'indexed');
	if (indexed === '64' || indexed === '65') return null;
	if (indexed) {
		const palette: Record<string, string> = {
			'8': '#000000', '9': '#ffffff', '10': '#ff0000', '11': '#00ff00', '12': '#0000ff',
			'13': '#ffff00', '14': '#ff00ff', '15': '#00ffff', '22': '#c0c0c0', '23': '#808080',
		};
		return palette[indexed] ?? null;
	}
	return null;
}

function isDateFormat(code: string): boolean {
	// Remove quoted literals, escaped characters and bracketed colour/conditions; keep elapsed-hour tokens.
	const cleaned = code
		.replace(/"[^"]*"/g, '')
		.replace(/\\./g, '')
		.replace(/\[[^\]]*\]/g, '');
	const lower = cleaned.toLowerCase();
	if (!/[ymdhs]/.test(lower)) return false;
	// A format with only currency/text tokens that happens to contain 'm' or 's' in a word is avoided above.
	return /[ymdhs]/i.test(cleaned) && !/^[#0.,%e+\-_\s]+$/i.test(cleaned);
}

async function loadStyles(pkg: OoxmlPackage, partPath: string | null): Promise<Styles> {
	const fallback: Styles = { xfs: [], defaultStyle: { ...EMPTY_STYLE } };
	if (!partPath || !pkg.hasPart(partPath)) return fallback;
	const doc = await pkg.readXml(partPath);
	const root = rootOf(doc);
	const customFormats = new Map<number, string>();
	const numFmts = firstChild(root, 'numFmts');
	if (numFmts) {
		for (const fmt of childElements(numFmts, 'numFmt')) {
			const id = attrOf(fmt, 'numFmtId');
			const code = attrOf(fmt, 'formatCode');
			if (id && /^\d+$/.test(id) && code !== null) customFormats.set(Number(id), code);
		}
	}
	const fonts: Array<{ bold: boolean; italic: boolean; underline: boolean; color: string | null }> = [];
	const fontsEl = firstChild(root, 'fonts');
	if (fontsEl) {
		for (const font of childElements(fontsEl, 'font')) {
			const boldEl = firstChild(font, 'b');
			const italicEl = firstChild(font, 'i');
			const underlineEl = firstChild(font, 'u');
			const colorEl = firstChild(font, 'color');
			fonts.push({
				bold: boldEl !== null && !['0', 'false'].includes((attrOf(boldEl, 'val') ?? '1').toLowerCase()),
				italic: italicEl !== null && !['0', 'false'].includes((attrOf(italicEl, 'val') ?? '1').toLowerCase()),
				underline: underlineEl !== null && (attrOf(underlineEl, 'val') ?? 'single') !== 'none',
				color: colorFromElement(colorEl),
			});
		}
	}
	const fills: Array<string | null> = [];
	const fillsEl = firstChild(root, 'fills');
	if (fillsEl) {
		for (const fill of childElements(fillsEl, 'fill')) {
			const pattern = firstChild(fill, 'patternFill');
			const type = pattern ? (attrOf(pattern, 'patternType') ?? '') : '';
			const fg = pattern ? colorFromElement(firstChild(pattern, 'fgColor')) : null;
			const bg = pattern ? colorFromElement(firstChild(pattern, 'bgColor')) : null;
			if (type === 'none' || type === 'gray125' || !type) fills.push(null);
			else fills.push(fg ?? bg);
		}
	}
	const xfs: CellStyle[] = [];
	const cellXfs = firstChild(root, 'cellXfs');
	if (cellXfs) {
		for (const xf of childElements(cellXfs, 'xf')) {
			const numFmtId = Number(attrOf(xf, 'numFmtId') ?? '0') || 0;
			const fontId = Number(attrOf(xf, 'fontId') ?? '0') || 0;
			const fillId = Number(attrOf(xf, 'fillId') ?? '0') || 0;
			const font = fonts[fontId] ?? { bold: false, italic: false, underline: false, color: null };
			const alignment = firstChild(xf, 'alignment');
			const code = customFormats.get(numFmtId) ?? builtinFormat(numFmtId);
			xfs.push({
				numFmtCode: code,
				dateStyle: isDateFormat(code),
				bold: font.bold,
				italic: font.italic,
				underline: font.underline,
				color: font.color,
				fill: fills[fillId] ?? null,
				horizontal: alignment ? attrOf(alignment, 'horizontal') : null,
				vertical: alignment ? attrOf(alignment, 'vertical') : null,
				wrap: alignment ? ['1', 'true'].includes((attrOf(alignment, 'wrapText') ?? '').toLowerCase()) : false,
			});
		}
	}
	return { xfs, defaultStyle: xfs[0] ?? { ...EMPTY_STYLE } };
}

function builtinFormat(id: number): string {
	if (id >= 14 && id <= 22) return 'date';
	if (id >= 45 && id <= 47) return 'time';
	if (id === 9 || id === 10) return '0%';
	if (id === 2) return '0.00';
	if (id === 3) return '#,##0';
	if (id === 4) return '#,##0.00';
	return 'General';
}

function formatNumber(raw: string, code: string): string {
	const value = Number(raw);
	if (!Number.isFinite(value)) return raw;
	if (value === 0) return '0';
	const cleaned = code.replace(/"[^"]*"/g, '').replace(/\\./g, '').replace(/\[[^\]]*\]/g, '');
	if (cleaned.toLowerCase() === 'general' || cleaned === '') {
		if (Number.isInteger(value)) return String(value);
		return String(Number(value.toPrecision(15)));
	}
	if (cleaned.includes('%')) {
		const decimals = decimalsOf(cleaned);
		return `${(value * 100).toFixed(decimals)}%`;
	}
	if (/e[+-]/i.test(cleaned)) {
		return value.toExponential(Math.min(10, decimalsOf(cleaned)));
	}
	if (/[#0]/.test(cleaned)) {
		const decimals = decimalsOf(cleaned);
		const grouped = cleaned.includes(',');
		let text = value.toFixed(Math.min(10, decimals));
		if (grouped) {
			const [whole, fraction] = text.split('.');
			text = (whole ?? '0').replace(/\B(?=(\d{3})+(?!\d))/g, ',') + (fraction !== undefined ? `.${fraction}` : '');
		}
		return text;
	}
	if (Number.isInteger(value)) return String(value);
	return String(Number(value.toPrecision(15)));
}

function decimalsOf(format: string): number {
	const dot = format.indexOf('.');
	if (dot < 0) return 0;
	let count = 0;
	for (let i = dot + 1; i < format.length; i++) {
		const ch = format[i]!;
		if (ch === '0' || ch === '#') count++;
		else if (/[1-9]/.test(ch)) break;
		else if (!['?', '.'].includes(ch)) break;
	}
	return Math.min(10, count);
}

function formatDate(serial: number, date1904: boolean, includeTime: boolean, includeDate: boolean): string {
	const offsetDays = date1904 ? 1462 : 0;
	const adjusted = serial + offsetDays;
	// Excel's 1900 date system counts serial 60 as the non-existent 1900-02-29.
	const day = adjusted >= 61 ? adjusted - 1 : adjusted;
	const totalMs = Math.round(day * 86_400_000);
	const date = new Date(Date.UTC(1899, 11, 31) + totalMs);
	if (Number.isNaN(date.getTime())) return String(serial);
	const pad = (value: number, length = 2): string => String(value).padStart(length, '0');
	const datePart = `${date.getUTCFullYear()}-${pad(date.getUTCMonth() + 1)}-${pad(date.getUTCDate())}`;
	const timePart = `${pad(date.getUTCHours())}:${pad(date.getUTCMinutes())}:${pad(date.getUTCSeconds())}`;
	if (includeDate && !includeTime) return datePart;
	if (!includeDate && includeTime) return timePart.slice(0, 5);
	return `${datePart} ${timePart.slice(0, 5)}`;
}

function displayDate(serial: number, code: string, date1904: boolean): string {
	const cleaned = code.replace(/"[^"]*"/g, '').replace(/\\./g, '').replace(/\[[^\]]*\]/g, '').toLowerCase();
	const hasDate = /[yd]/.test(cleaned) || (cleaned.includes('m') && !/[hs]/.test(cleaned));
	const hasTime = /[hs]/.test(cleaned);
	if (hasDate && hasTime) {
		const fraction = serial - Math.floor(serial);
		return fraction > 0 ? formatDate(serial, date1904, true, true) : formatDate(serial, date1904, false, true);
	}
	if (hasTime && !hasDate) return formatDate(serial, date1904, true, false);
	return formatDate(serial, date1904, false, true);
}

function sharedStringsOf(doc: ReturnType<() => XmlElement> | null): string[] {
	if (!doc) return [];
	const result: string[] = [];
	let chars = 0;
	for (const si of childElements(doc, 'si')) {
		let text = '';
		const direct = firstChild(si, 't');
		if (direct) {
			text = textContentOf(direct);
		} else {
			const runs = childElements(si, 'r');
			for (const run of runs) {
				const t = firstChild(run, 't');
				if (t) text += textContentOf(t);
			}
		}
		chars += text.length;
		if (chars > MAX_SHARED_CHARS) break;
		result.push(text);
		if (result.length >= MAX_SHARED_STRINGS) break;
	}
	return result;
}

function applyCellStyle(td: HTMLElement, style: CellStyle): void {
	const rules: Record<string, string | null> = {
		'font-weight': style.bold ? '700' : null,
		'font-style': style.italic ? 'italic' : null,
		'text-decoration': style.underline ? 'underline' : null,
		color: style.color,
		'background-color': style.fill,
		'white-space': style.wrap ? 'pre-wrap' : null,
	};
	if (style.horizontal) {
		const map: Record<string, string> = {
			left: 'left', center: 'center', right: 'right', justify: 'justify', centerContinuous: 'center', distributed: 'justify',
		};
		rules['text-align'] = map[style.horizontal] ?? 'left';
	}
	if (style.vertical) {
		const map: Record<string, string> = { top: 'top', center: 'middle', bottom: 'bottom', justify: 'middle', distributed: 'middle' };
		rules['vertical-align'] = map[style.vertical] ?? 'middle';
	}
	css(td, rules);
}

function cellText(cell: XmlElement, shared: readonly string[], styles: Styles, date1904: boolean): { text: string; style: CellStyle } {
	const type = attrOf(cell, 't') ?? 'n';
	const styleIndex = Number(attrOf(cell, 's') ?? '0') || 0;
	const style = styles.xfs[styleIndex] ?? styles.defaultStyle;
	let text = '';
	if (type === 'inlineStr') {
		const isEl = firstChild(cell, 'is');
		text = isEl ? textContentOf(isEl) : '';
	} else if (type === 's') {
		const v = firstChild(cell, 'v');
		const index = v ? Number(textContentOf(v)) : NaN;
		text = Number.isInteger(index) ? shared[index] ?? '' : '';
	} else if (type === 'b') {
		const v = firstChild(cell, 'v');
		text = v && textContentOf(v) === '1' ? 'TRUE' : 'FALSE';
	} else if (type === 'e') {
		const v = firstChild(cell, 'v');
		text = v ? textContentOf(v) : '#ERROR';
	} else if (type === 'str' || type === 'd') {
		const v = firstChild(cell, 'v');
		text = v ? textContentOf(v) : '';
	} else {
		const v = firstChild(cell, 'v');
		if (v) {
			const raw = textContentOf(v);
			if (raw !== '') {
				text = style.dateStyle ? displayDate(Number(raw), style.numFmtCode, date1904) : formatNumber(raw, style.numFmtCode);
			}
		}
	}
	return { text, style };
}

type MergedCell = { rowSpan: number; colSpan: number };
type MergeData = { starts: Map<string, MergedCell>; covered: Set<string> };

function loadMerges(root: XmlElement): MergeData {
	const starts = new Map<string, MergedCell>();
	const covered = new Set<string>();
	const mergeCells = firstChild(root, 'mergeCells');
	if (!mergeCells) return { starts, covered };
	for (const merge of childElements(mergeCells, 'mergeCell')) {
		const ref = attrOf(merge, 'ref');
		if (!ref) continue;
		const range = parseRange(ref);
		if (!range) continue;
		starts.set(`${range.r1}:${range.c1}`, { rowSpan: range.r2 - range.r1 + 1, colSpan: range.c2 - range.c1 + 1 });
		for (let r = range.r1; r <= range.r2; r++) {
			for (let c = range.c1; c <= range.c2; c++) {
				if (r === range.r1 && c === range.c1) continue;
				covered.add(`${r}:${c}`);
			}
		}
	}
	return { starts, covered };
}

type ParsedSheet = {
	rows: Map<number, Map<number, { text: string; style: CellStyle }>>;
	maxRow: number;
	maxCol: number;
	merges: MergeData;
	columnWidths: Map<number, number>;
};

async function parseSheet(
	pkg: OoxmlPackage,
	partPath: string,
	shared: readonly string[],
	styles: Styles,
	date1904: boolean,
	rowLimit: number,
	colLimit: number,
): Promise<{ sheet: ParsedSheet; truncatedRows: boolean; truncatedCols: boolean }> {
	const doc = await pkg.readXml(partPath);
	const root = rootOf(doc);
	const rows = new Map<number, Map<number, { text: string; style: CellStyle }>>();
	let maxRow = 0;
	let maxCol = 0;
	let truncatedRows = false;
	let truncatedCols = false;
	const sheetData = firstChild(root, 'sheetData');
	if (sheetData) {
		let fallbackRow = 0;
		for (const rowEl of childElements(sheetData, 'row')) {
			fallbackRow++;
			const rAttr = attrOf(rowEl, 'r');
			const rowNumber = rAttr && /^\d+$/.test(rAttr) ? Number(rAttr) : fallbackRow;
			for (const cell of childElements(rowEl, 'c')) {
				const ref = attrOf(cell, 'r');
				const position = ref ? parseCellRef(ref) : null;
				const row = position?.row ?? rowNumber;
				let col = position?.col ?? 0;
				if (!position) {
					// Without a reference, cells are consecutive from column A.
					let next = 0;
					const existing = rows.get(row);
					if (existing) while (existing.has(next)) next++;
					col = next;
				}
				maxRow = Math.max(maxRow, row);
				maxCol = Math.max(maxCol, col + 1);
				if (row > rowLimit) {
					truncatedRows = true;
					continue;
				}
				if (col >= colLimit) {
					truncatedCols = true;
					continue;
				}
				const { text, style } = cellText(cell, shared, styles, date1904);
				let rowMap = rows.get(row);
				if (!rowMap) {
					rowMap = new Map();
					rows.set(row, rowMap);
				}
				rowMap.set(col, { text, style });
			}
		}
	}
	const merges = loadMerges(root);
	const columnWidths = new Map<number, number>();
	const cols = firstChild(root, 'cols');
	if (cols) {
		for (const col of childElements(cols, 'col')) {
			const min = Number(attrOf(col, 'min') ?? '0');
			const max = Number(attrOf(col, 'max') ?? '0');
			const width = Number(attrOf(col, 'width') ?? '0');
			if (!Number.isFinite(min) || !Number.isFinite(max) || !Number.isFinite(width) || width <= 0) continue;
			for (let c = Math.max(1, min); c <= Math.min(colLimit, max); c++) columnWidths.set(c - 1, width);
		}
	}
	return {
		sheet: { rows, maxRow, maxCol, merges, columnWidths },
		truncatedRows,
		truncatedCols,
	};
}

async function loadSheets(pkg: OoxmlPackage): Promise<{ sheets: SheetInfo[]; sharedPart: string | null; stylesPart: string | null; date1904: boolean }> {
	const workbookPart = pkg.mainPart;
	const workbookDoc = await pkg.readXml(workbookPart);
	const root = rootOf(workbookDoc);
	const workbookPr = firstChild(root, 'workbookPr');
	const date1904 = (attrOf(workbookPr ?? root, 'date1904') ?? '').toLowerCase();
	const is1904 = date1904 === '1' || date1904 === 'true';
	const rels = await pkg.relationships(workbookPart);
	let sharedPart: string | null = null;
	let stylesPart: string | null = null;
	for (const rel of rels.values()) {
		if (rel.type.endsWith('/sharedStrings')) sharedPart = rel.target;
		if (rel.type.endsWith('/styles')) stylesPart = rel.target;
	}
	const sheets: SheetInfo[] = [];
	const sheetsEl = firstChild(root, 'sheets');
	if (!sheetsEl) throw new AppError('format-mismatch', 'Excel 工作簿缺少工作表');
	for (const sheetEl of childElements(sheetsEl, 'sheet')) {
		const name = attrOf(sheetEl, 'name') ?? 'Sheet';
		const state = attrOf(sheetEl, 'state') ?? 'visible';
		const relId = relIdOf(sheetEl, 'id');
		const rel = relId ? rels.get(relId) : undefined;
		if (!rel) continue;
		if (state.toLowerCase() === 'hidden' || state.toLowerCase() === 'veryhidden') continue;
		if (!pkg.hasPart(rel.target)) continue;
		sheets.push({ name, state, part: rel.target });
	}
	if (sheets.length === 0) throw new AppError('format-mismatch', '没有可显示的工作表');
	return { sheets, sharedPart, stylesPart, date1904: is1904 };
}

export async function renderXlsx(snapshot: Snapshot, ctx: Context): Promise<Display> {
	const limits = ctx.resourceHost?.mobile ? MOBILE_LIMITS : DESKTOP_LIMITS;
	const rowLimit = ctx.resourceHost?.mobile ? MAX_ROWS_MOBILE : MAX_ROWS_DESKTOP;
	const colLimit = ctx.resourceHost?.mobile ? MAX_COLS_MOBILE : MAX_COLS_DESKTOP;
	const pkg = await OoxmlPackage.open(snapshot.bytes, 'xlsx', limits);
	const hostDoc = documentOf(ctx.host);
	const chrome = createReadonlyChrome(ctx.host);
	const abort = new AbortController();
	try {
		const info = await loadSheets(pkg);
		const sharedDoc = info.sharedPart && pkg.hasPart(info.sharedPart) ? await pkg.readXml(info.sharedPart) : null;
		const shared = sharedStringsOf(sharedDoc ? rootOf(sharedDoc) : null);
		const styles = await loadStyles(pkg, info.stylesPart);
		const viewport = element(hostDoc, 'div', { cls: 'anyview-xlsx-sheet-host', parent: chrome.body });
		// The sheet tabs stand at the bottom, thin, as a spreadsheet's own do.
		const tabs = element(hostDoc, 'div', {
			cls: 'anyview-xlsx-tabs',
			attr: { role: 'tablist', 'aria-label': '工作表' },
			parent: chrome.root,
		});
		const buttons: HTMLButtonElement[] = [];
		let generation = 0;
		let currentSize = { rows: 0, columns: 0 };
		let statusListener: (() => void) | null = null;

		const showSheet = async (index: number): Promise<void> => {
			const run = ++generation;
			buttons.forEach((button, at) => {
				button.classList.toggle('is-active', at === index);
				button.setAttribute('aria-selected', String(at === index));
			});
			clear(viewport);
			const infoSheet = info.sheets[index];
			if (!infoSheet) return;
			try {
				const parsed = await parseSheet(pkg, infoSheet.part, shared, styles, info.date1904, rowLimit, colLimit);
				if (run !== generation || abort.signal.aborted) return;
				const { sheet, truncatedRows, truncatedCols } = parsed;
				currentSize = { rows: sheet.maxRow, columns: Math.max(1, sheet.maxCol) };
				statusListener?.();
				const colCount = Math.max(1, Math.min(colLimit, sheet.maxCol));
				const scroll = element(hostDoc, 'div', { cls: 'anyview-xlsx-scroll', parent: viewport });
				const table = element(hostDoc, 'table', { cls: 'anyview-xlsx-table', parent: scroll });
				const thead = element(hostDoc, 'thead', { parent: table });
				const headRow = element(hostDoc, 'tr', { parent: thead });
				const corner = element(hostDoc, 'th', { cls: 'anyview-xlsx-corner', parent: headRow });
				corner.setAttribute('scope', 'col');
				for (let c = 0; c < colCount; c++) {
					const th = element(hostDoc, 'th', { cls: 'anyview-xlsx-colhead', text: columnLetter(c), parent: headRow });
					th.setAttribute('scope', 'col');
					const width = sheet.columnWidths.get(c);
					if (width) {
						const size = `${Math.round(Math.min(80, Math.max(24, width * 7 + 12)))}px`;
						css(th, { width: size, 'min-width': size });
					}
				}
				const tbody = element(hostDoc, 'tbody', { parent: table });
				const rowNumbers = [...sheet.rows.keys()].filter((row) => row <= rowLimit).sort((a, b) => a - b);
				for (const rowNumber of rowNumbers) {
					const tr = element(hostDoc, 'tr', { parent: tbody });
					const rowHead = element(hostDoc, 'th', {
						cls: 'anyview-xlsx-rowhead',
						text: String(rowNumber),
						parent: tr,
					});
					rowHead.setAttribute('scope', 'row');
					const rowMap = sheet.rows.get(rowNumber);
					if (!rowMap) continue;
					for (let c = 0; c < colCount; c++) {
						const key = `${rowNumber}:${c}`;
						if (sheet.merges.covered.has(key)) continue;
						const cell = rowMap.get(c);
						const td = element(hostDoc, 'td', { parent: tr });
						const merge = sheet.merges.starts.get(key);
						if (merge) {
							if (merge.rowSpan > 1) {
								td.rowSpan = merge.rowSpan;
								td.setAttribute('rowspan', String(merge.rowSpan));
							}
							if (merge.colSpan > 1) {
								td.colSpan = merge.colSpan;
								td.setAttribute('colspan', String(merge.colSpan));
							}
						}
						if (cell) {
							td.textContent = cell.text;
							applyCellStyle(td, cell.style);
							if (cell.style.numFmtCode !== 'General' && !cell.style.dateStyle && !cell.text.startsWith('#')) {
								td.dataset.format = cell.style.numFmtCode;
							}
						}
					}
				}
				if (truncatedRows || truncatedCols) {
					const note = element(hostDoc, 'p', {
						cls: 'anyview-xlsx-limit-note',
						text: `只读预览仅显示前 ${rowLimit} 行、前 ${colLimit} 列；其余内容未加载。`,
						parent: viewport,
					});
					note.setAttribute('role', 'note');
				}
			} catch (error) {
				if (run !== generation || abort.signal.aborted) return;
				const message = error instanceof Error ? error.message : String(error);
				element(hostDoc, 'div', { cls: 'anyview-error', text: `无法显示工作表：${message}`, parent: viewport });
				ctx.warn(`无法显示工作表 ${infoSheet.name}：${message}`);
			}
		};

		info.sheets.forEach((sheet, index) => {
			const button = element(hostDoc, 'button', {
				text: sheet.name,
				cls: 'anyview-button anyview-xlsx-tab',
				attr: { type: 'button', role: 'tab' },
				parent: tabs,
			});
			button.addEventListener('click', () => {
				void showSheet(index);
			}, { signal: abort.signal });
			buttons.push(button);
		});
		await showSheet(0);
		if (abort.signal.aborted) throw new AppError('cancelled', '显示已取消');
		pkg.warnings.forEach((warning) => ctx.warn(warning));
		showWarnings(chrome.root, pkg.warnings);
		const base = new SimpleReadonlyDisplay(chrome.root, () => {
			abort.abort();
			pkg.dispose();
		});
		return {
			dispose: () => base.dispose(),
			resize: () => base.resize(),
			statusParts: () => ['只读', `${currentSize.rows} 行 × ${currentSize.columns} 列`],
			onStatusChange: (fn: () => void) => {
				statusListener = fn;
			},
		};
	} catch (error) {
		abort.abort();
		pkg.dispose();
		chrome.root.remove();
		throw error;
	}
}
