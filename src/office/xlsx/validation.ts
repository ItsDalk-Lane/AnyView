/**
 * What may be written into a cell, as the file keeps it: a list to choose from, a whole number or a decimal within a range, or a date within
 * a range. The engine neither offers a list nor keeps a value out, so the rules are written here, in the package, as Excel keeps them, and
 * read when a cell is about to be written — by typing in the grid or the formula bar, by a paste, by a cut — to refuse what does not meet
 * them, saying which cell and why.
 */
import { AppError } from '../../core/contracts';
import { DocxPackage, childIn, childrenIn, rootOf, type XmlElement, type XmlDocument } from '../docx/package';
import { parseReference, sheetPartOf } from './sheet-cells';
import { areaOf, areaName, overlapping, sheetDoc, worksheetElement, type Area, type Cell } from './sheets';
import { valuesOf } from './sort';

const M = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

export type Operator = 'between' | 'notBetween' | 'equal' | 'notEqual' | 'greaterThan' | 'greaterThanOrEqual' | 'lessThan' | 'lessThanOrEqual';
/** Where a number or a date must lie: the file keeps the bounds as a formula writes them — a number, or a cell. */
export type Limit = { operator: Operator; low: string; high: string | null };
/** A rule as it is kept for one rectangle of cells. A list's formula is what the file keeps: `"笔,纸"` or `汇总!$A$2:$A$4`. */
export type Rule = { kind: 'list'; formula: string } | { kind: 'number'; whole: boolean; limit: Limit } | { kind: 'date'; limit: Limit };
export type KeptValidation = { area: Area; rule: Rule; allowBlank: boolean; message: string | null };
/** What is about to be written into a cell: its text, and whether it is a formula or a clearing. */
export type Commit = { row: number; column: number; input: string; kind: 'value' | 'formula' | 'clear' };

const between = (low: string, high: string | null, operator: Operator = 'between'): Limit => ({ operator, low, high });

/** The rule of one `dataValidation` of a file, or null when it is of a kind not read here; such a one is kept as it is and not enforced. */
function ruleOf(one: XmlElement): Rule | null {
	const type = one.getAttribute('type') ?? '';
	const formula1 = childIn(one, M, 'formula1')?.textContent ?? '';
	const formula2 = childIn(one, M, 'formula2')?.textContent ?? null;
	if (type === 'list') return { kind: 'list', formula: formula1 };
	if (type !== 'whole' && type !== 'decimal' && type !== 'date') return null;
	const operator = (one.getAttribute('operator') ?? 'between') as Operator;
	return type === 'date' ? { kind: 'date', limit: between(formula1, formula2, operator) } : { kind: 'number', whole: type === 'whole', limit: between(formula1, formula2, operator) };
}

/** Every rule a sheet keeps, one for each rectangle of cells it names. */
export function validationsOf(doc: XmlDocument): KeptValidation[] {
	const out: KeptValidation[] = [];
	for (const one of childrenIn(childIn(rootOf(doc), M, 'dataValidations'), M, 'dataValidation')) {
		const rule = ruleOf(one);
		if (!rule) continue;
		const message = childIn(one, M, 'error')?.textContent ?? null;
		for (const ref of (one.getAttribute('sqref') ?? '').split(/\s+/).filter((one) => one !== '')) out.push({ area: areaOf(ref), rule, allowBlank: one.getAttribute('allowBlank') === '1', message });
	}
	return out;
}

/** The rule a cell is under, or null when it is under none. */
export function ruleFor(doc: XmlDocument, row: number, column: number): KeptValidation | null {
	return validationsOf(doc).find((one) => overlapping(one.area, { first: { column, row }, last: { column, row } })) ?? null;
}

/** The parts of a rectangle that lie outside another one: what is above it, below it, to its left and to its right. */
function outside(square: Area, cut: Area): Area[] {
	if (!overlapping(square, cut)) return [square];
	const rows = { first: Math.max(square.first.row, cut.first.row), last: Math.min(square.last.row, cut.last.row) };
	const columns = { first: Math.max(square.first.column, cut.first.column), last: Math.min(square.last.column, cut.last.column) };
	const out: Area[] = [];
	if (square.first.row < rows.first) out.push({ first: square.first, last: { column: square.last.column, row: rows.first - 1 } });
	if (square.last.row > rows.last) out.push({ first: { column: square.first.column, row: rows.last + 1 }, last: square.last });
	if (square.first.column < columns.first) out.push({ first: { column: square.first.column, row: rows.first }, last: { column: columns.first - 1, row: rows.last } });
	if (square.last.column > columns.last) out.push({ first: { column: columns.last + 1, row: rows.first }, last: { column: square.last.column, row: rows.last } });
	return out;
}

/**
 * Gives a rectangle of cells a rule, or takes the rule away (`null`). What the rectangle covers of other rules is taken from them; a rule of
 * a kind not read here — made by another program — is kept as it is outside the rectangle.
 */
export function setValidation(pkg: DocxPackage, sheet: string, area: Area, rule: Rule | null, allowBlank: boolean): void {
	const part = sheetPartOf(pkg, sheet);
	if (!part) throw new AppError('unsupported', `工作簿里没有工作表「${sheet}」`);
	// A bound of a date given as a date is kept as the file counts days, which is what a program reading the file understands.
	const serial = (text: string): string => (dateSerial(pkg, text)?.toString() ?? text);
	if (rule?.kind === 'date') rule = { ...rule, limit: { ...rule.limit, low: serial(rule.limit.low), high: rule.limit.high === null ? null : serial(rule.limit.high) } };
	const doc = sheetDoc(pkg, part);
	const existing = childIn(rootOf(doc), M, 'dataValidations');
	if (!existing && !rule) return;
	const holder = existing ?? worksheetElement(doc, 'dataValidations');
	for (const one of childrenIn(holder, M, 'dataValidation')) {
		const left = (one.getAttribute('sqref') ?? '').split(/\s+/).filter((ref) => ref !== '').flatMap((ref) => outside(areaOf(ref), area));
		if (left.length === 0) holder.removeChild(one);
		else one.setAttribute('sqref', left.map(areaName).join(' '));
	}
	if (rule) {
		const element = doc.createElementNS(M, 'dataValidation');
		element.setAttribute('type', rule.kind === 'list' ? 'list' : rule.kind === 'date' ? 'date' : rule.whole ? 'whole' : 'decimal');
		if (rule.kind !== 'list') element.setAttribute('operator', rule.limit.operator);
		element.setAttribute('allowBlank', allowBlank ? '1' : '0');
		element.setAttribute('showInputMessage', '1');
		element.setAttribute('showErrorMessage', '1');
		element.setAttribute('sqref', areaName(area));
		const formula = (name: string, text: string): void => {
			const one = doc.createElementNS(M, name);
			one.textContent = text;
			element.appendChild(one);
		};
		if (rule.kind === 'list') formula('formula1', rule.formula);
		else {
			formula('formula1', rule.limit.low);
			if (rule.limit.high !== null) formula('formula2', rule.limit.high);
		}
		holder.appendChild(element);
	}
	const left = childrenIn(holder, M, 'dataValidation').length;
	if (left === 0) holder.parentNode?.removeChild(holder);
	else holder.setAttribute('count', String(left));
	pkg.setXml(part, doc);
}

/** Whether the file counts its dates from 1904 rather than 1900. */
function from1904(pkg: DocxPackage): boolean {
	const workbook = pkg.xml('xl/workbook.xml');
	return !!workbook && childIn(rootOf(workbook), M, 'workbookPr')?.getAttribute('date1904') === '1';
}

/** The day the file counts from: Excel's first day is 1899-12-31 as day 1, and its 1900 counts a 29 February; counting from the 30th makes every day from March 1900 right. */
const epochOf = (pkg: DocxPackage): number => (from1904(pkg) ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, 30));

/** The number of a date in a cell's text — `2026-01-05`, `2026/1/5`, `2026.1.5`, with a time after it — as the file counts days; null when it is not a date. */
export function dateSerial(pkg: DocxPackage, text: string): number | null {
	const match = text.trim().match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?$/);
	if (!match) return null;
	const [year, month, day, hour, minute, second] = match.slice(1).map((one) => Number(one ?? '0'));
	const date = new Date(Date.UTC(year ?? 0, (month ?? 1) - 1, day ?? 0));
	if (date.getUTCFullYear() !== year || date.getUTCMonth() !== month! - 1 || date.getUTCDate() !== day || (hour ?? 0) > 23 || (minute ?? 0) > 59 || (second ?? 0) > 59) return null;
	const time = ((hour ?? 0) * 3600 + (minute ?? 0) * 60 + (second ?? 0)) / 86_400;
	return Math.round((date.getTime() - epochOf(pkg)) / 86_400_000) + time;
}

/** The text of a date as a control shows it, from the number the file counts. */
export function dateText(pkg: DocxPackage, serial: number): string {
	const date = new Date(epochOf(pkg) + Math.floor(serial) * 86_400_000);
	return `${date.getUTCFullYear()}-${String(date.getUTCMonth() + 1).padStart(2, '0')}-${String(date.getUTCDate()).padStart(2, '0')}`;
}

/** A number as a cell's text gives it: `3`, `2.5`, `1e3`; null for anything else. */
const numberOf = (text: string): number | null => (/^\s*[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?\s*$/.test(text) ? Number(text) : null);

/** The cells a formula of the file names — a bound or a list — with the sheet they are on, which is the one the rule is on when none is named; null when it names none. */
function cellsOf(pkg: DocxPackage, sheet: string, formula: string): { sheet: string; first: Cell; last: Cell } | null {
	const plain = formula.replace(/\$/g, '');
	const reference = parseReference(plain);
	if (reference) return { sheet: reference.sheet, first: reference.from, last: reference.to };
	const match = plain.match(/^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/i);
	if (!match) return null;
	const at = (letters: string | undefined, digits: string | undefined): Cell => {
		let column = 0;
		for (const letter of (letters ?? '').toUpperCase()) column = column * 26 + letter.charCodeAt(0) - 64;
		return { column, row: Number(digits ?? '0') };
	};
	const first = at(match[1], match[2]);
	return { sheet, first, last: match[3] ? at(match[3], match[4]) : first };
}

/** The value of a bound as the file keeps it: a number, or what a cell holds. Null when it names a cell that holds no number. */
function boundOf(pkg: DocxPackage, sheet: string, formula: string): number | null {
	const number = numberOf(formula);
	if (number !== null) return number;
	const cells = cellsOf(pkg, sheet, formula);
	if (!cells) return null;
	const value = valuesOf(pkg, cells.sheet, { first: cells.first, last: cells.last })[0]?.[0];
	return value?.kind === 'number' ? value.number : null;
}

/** What a list lets be written: the text between the quotes of its formula, split at commas, or what the cells it names hold. */
export function listValues(pkg: DocxPackage, sheet: string, rule: Extract<Rule, { kind: 'list' }>): string[] {
	const quoted = rule.formula.trim().match(/^"(.*)"$/s);
	if (quoted) return (quoted[1] ?? '').split(',').map((one) => one.trim());
	const cells = cellsOf(pkg, sheet, rule.formula);
	if (!cells) return [];
	return valuesOf(pkg, cells.sheet, { first: cells.first, last: cells.last }).flat().flatMap((one) => (one.kind === 'number' ? [String(one.number)] : one.kind === 'text' ? [one.text] : []));
}

/** Whether a value meets a limit; a bound that names a cell holding no number is not judged. */
function within(operator: Operator, value: number, low: number | null, high: number | null): boolean {
	if (low === null) return true;
	if (operator === 'between' || operator === 'notBetween') {
		if (high === null) return true;
		return (value >= Math.min(low, high) && value <= Math.max(low, high)) !== (operator === 'notBetween');
	}
	if (operator === 'equal') return value === low;
	if (operator === 'notEqual') return value !== low;
	if (operator === 'greaterThan') return value > low;
	if (operator === 'greaterThanOrEqual') return value >= low;
	return operator === 'lessThan' ? value < low : value <= low;
}

const LIMIT_WORDS: Record<Operator, string> = {
	between: '在 {low} 到 {high} 之间',
	notBetween: '不在 {low} 到 {high} 之间',
	equal: '等于 {low}',
	notEqual: '不等于 {low}',
	greaterThan: '大于 {low}',
	greaterThanOrEqual: '不小于 {low}',
	lessThan: '小于 {low}',
	lessThanOrEqual: '不大于 {low}',
};

/** The bound as it is said: a date as a date, a number as a number, a cell as the formula that names it. */
const said = (pkg: DocxPackage, sheet: string, kind: 'number' | 'date', bound: number | null, formula: string): string => (bound === null ? formula : kind === 'date' ? dateText(pkg, bound) : String(bound));

const boundsSaid = (pkg: DocxPackage, sheet: string, kind: 'number' | 'date', limit: Limit): string =>
	LIMIT_WORDS[limit.operator].replace('{low}', said(pkg, sheet, kind, boundOf(pkg, sheet, limit.low), limit.low)).replace('{high}', limit.high === null ? '' : said(pkg, sheet, kind, boundOf(pkg, sheet, limit.high), limit.high));

/** What a list says when nothing can be read of where its values are to come from. */
export const EMPTY_LIST = '只能填列表里的值';

/** What a rule lets be written, as it is said to the user. */
export function describeRule(pkg: DocxPackage, sheet: string, rule: Rule): string {
	if (rule.kind === 'list') {
		const allowed = listValues(pkg, sheet, rule);
		return allowed.length === 0 ? EMPTY_LIST : `只能填这些值：${allowed.slice(0, 8).join('、')}${allowed.length > 8 ? '…' : ''}`;
	}
	return rule.kind === 'date' ? `日期要${boundsSaid(pkg, sheet, 'date', rule.limit)}` : `${rule.whole ? '整数' : '数字'}要${boundsSaid(pkg, sheet, 'number', rule.limit)}`;
}

/** Why what is about to be written into a cell may not be; null when it may. A formula is not judged, as Excel does not judge it; an empty cell is allowed only where the rule allows it. */
export function refusalFor(pkg: DocxPackage, sheet: string, kept: KeptValidation, commit: Commit): string | null {
	const { input, kind } = commit;
	const place = areaName({ first: { column: commit.column, row: commit.row }, last: { column: commit.column, row: commit.row } });
	if (kind === 'formula') return null;
	if (kind === 'clear' || input.trim() === '') return kept.allowBlank ? null : (kept.message ?? `${place} 不能留空`);
	const { rule } = kept;
	if (rule.kind === 'list') {
		const allowed = listValues(pkg, sheet, rule);
		const number = numberOf(input);
		if (allowed.length === 0 || allowed.some((one) => one.trim().toLowerCase() === input.trim().toLowerCase() || (number !== null && numberOf(one) === number))) return null;
		return kept.message ?? `${place} 只能是列表里的一个值：${allowed.slice(0, 8).join('、')}${allowed.length > 8 ? '…' : ''}`;
	}
	if (rule.kind === 'date') {
		const value = dateSerial(pkg, input);
		if (value === null) return kept.message ?? `${place} 要填日期，如 2026-01-05`;
		const low = boundOf(pkg, sheet, rule.limit.low);
		const high = rule.limit.high === null ? null : boundOf(pkg, sheet, rule.limit.high);
		if (within(rule.limit.operator, value, low, high)) return null;
	} else {
		const value = numberOf(input);
		if (value === null) return kept.message ?? `${place} 要填${rule.whole ? '整数' : '数字'}`;
		if (rule.whole && !Number.isInteger(value)) return kept.message ?? `${place} 要填整数`;
		const low = boundOf(pkg, sheet, rule.limit.low);
		const high = rule.limit.high === null ? null : boundOf(pkg, sheet, rule.limit.high);
		if (within(rule.limit.operator, value, low, high)) return null;
	}
	const judged: 'number' | 'date' = rule.kind === 'date' ? 'date' : 'number';
	return kept.message ?? `${place} ${rule.kind === 'date' ? '的日期' : rule.whole ? '的整数' : '的数'}要${LIMIT_WORDS[rule.limit.operator].replace('{low}', said(pkg, sheet, judged, boundOf(pkg, sheet, rule.limit.low), rule.limit.low)).replace('{high}', rule.limit.high === null ? '' : said(pkg, sheet, judged, boundOf(pkg, sheet, rule.limit.high), rule.limit.high))}`;
}

/** Why, of what is about to be written into several cells at once, the first that may not be, may not; null when all may. */
export function firstRefusal(pkg: DocxPackage, sheet: string, commits: Commit[]): { cell: string; message: string } | null {
	const part = sheetPartOf(pkg, sheet);
	if (!part) return null;
	const doc = sheetDoc(pkg, part);
	for (const commit of commits) {
		const kept = ruleFor(doc, commit.row, commit.column);
		if (!kept) continue;
		const message = refusalFor(pkg, sheet, kept, commit);
		if (message) return { cell: areaName({ first: { column: commit.column, row: commit.row }, last: { column: commit.column, row: commit.row } }), message };
	}
	return null;
}
