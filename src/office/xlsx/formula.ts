/**
 * Formulas as the file writes them, without the leading `=`: read into what
 * is a reference and what is not, so that references can be found and moved
 * — when rows or columns are inserted or deleted, when a sheet is renamed or
 * taken away, and when a formula is copied from one cell to another.
 *
 * The engine edits cells and computes them; it has no command that inserts a
 * row or renames a sheet, so those changes are made in the package, and a
 * reference that is left pointing where it did would be wrong.
 */
import { AppError } from '../../core/contracts';

/** One end of a reference: a column and a row from 1, each fixed with `$` or moving with what it is copied to. */
export type Place = { column: number; row: number; columnFixed: boolean; rowFixed: boolean };

/** A reference as a formula holds it: to one cell or to a range, in the sheet it names or in the sheet the formula is in. */
export type Reference = { sheet: string | null; from: Place; to: Place | null };

type Token = { kind: 'text'; text: string } | { kind: 'ref'; reference: Reference };

/** Rows or columns inserted (`count` from 1) or deleted (`count` from -1) at a place, in one sheet. */
export type Shift = { kind: 'rows' | 'columns'; at: number; count: number; sheet: string };

/** What a change is made against: the shift, and for each formula the sheet it is in, which its references without a sheet mean. */
export type Change = Shift & { home: string };

const CELL = /^(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?![A-Za-z0-9_.\\(])/;
const IDENTIFIER = /[A-Za-z0-9_.\\\u0080-\uFFFF]/;
const NUMBER = /^\d+(\.\d+)?([eE][+-]?\d+)?/;
const ERROR = /^#[A-Z0-9/!?]+/;
const QUOTED = /^'((?:[^']|'')*)'/;

const columnOf = (letters: string): number => [...letters.toUpperCase()].reduce((column, letter) => column * 26 + (letter.charCodeAt(0) - 64), 0);

/** The letters of a column, from 1: `A`, `AA`, `XFD`. */
export function lettersOf(column: number): string {
	let letters = '';
	for (let rest = column; rest > 0; rest = Math.floor((rest - 1) / 26)) letters = String.fromCharCode(64 + ((rest - 1) % 26) + 1) + letters;
	return letters;
}

/** A reference in A1 writing, as `A1`, `$B$2` or `Sheet!A1:B2`, read; null when the text is not one. */
export function readReference(text: string): Reference | null {
	const tokens = read(text);
	return tokens.length === 1 && tokens[0]!.kind === 'ref' ? tokens[0]!.reference : null;
}

/** A sheet's name as a formula writes it: without quotes when letters, digits, underscores and dots are all it has, and it is not a cell's name; in quotes otherwise. */
export function quotedWhenNeeded(name: string): string {
	const plain = name !== '' && /^[\p{L}\p{N}_.$]+$/u.test(name) && !/^\$?[A-Za-z]{1,3}\$?\d+$/.test(name) && !/^(?:TRUE|FALSE)$/i.test(name);
	return plain ? name : `'${name.replace(/'/g, "''")}'`;
}

const place = (one: Place): string => (one.columnFixed ? '$' : '') + lettersOf(one.column) + (one.rowFixed ? '$' : '') + one.row;

/** A reference as a formula writes it. */
export function writeReference(reference: Reference): string {
	// A span of sheets names each as it needs.
	const sheet = reference.sheet === null ? '' : reference.sheet.split(':').map(quotedWhenNeeded).join(':') + '!';
	return sheet + place(reference.from) + (reference.to ? ':' + place(reference.to) : '');
}

/** Where a quoted name or a string constant ends, by the character it is closed with, a doubled one standing for one; -1 when it does not close. */
function endOfQuoted(text: string, start: number): number {
	const quote = text.charAt(start);
	for (let at = start + 1; at < text.length; at++) {
		if (text.charAt(at) !== quote) continue;
		if (text.charAt(at + 1) === quote) {
			at++;
			continue;
		}
		return at + 1;
	}
	return -1;
}

/** The sheet a reference names, as written up to `!` at a place: `Sheet1`, `'My Sheet'`, or a span `Jan:Dec`; null where there is none. Gives the name and where it ends. */
function sheetBefore(text: string, at: number): { name: string; end: number } | null {
	const one = (start: number): { name: string; end: number } | null => {
		const quoted = text.slice(start).match(QUOTED);
		if (quoted) return { name: (quoted[1] ?? '').replace(/''/g, "'"), end: start + (quoted[0] ?? '').length };
		let cursor = start;
		while (cursor < text.length && IDENTIFIER.test(text.charAt(cursor))) cursor++;
		return cursor > start ? { name: text.slice(start, cursor), end: cursor } : null;
	};
	const first = one(at);
	if (!first) return null;
	if (text.charAt(first.end) === '!') return { name: first.name, end: first.end + 1 };
	// A span of sheets, `Jan:Dec!A1` or `'Jan 1':'Dec 1'!A1`: the reference is to the same cells in each of them.
	if (text.charAt(first.end) === ':') {
		const second = one(first.end + 1);
		if (second && text.charAt(second.end) === '!') return { name: `${first.name}:${second.name}`, end: second.end + 1 };
	}
	return null;
}

/** The cell a text begins with, or null: `A1`, `$B$2`. */
function cellAt(text: string): { place: Place; end: number } | null {
	const match = text.match(CELL);
	if (!match) return null;
	return { place: { columnFixed: match[1] === '$', column: columnOf(match[2] ?? ''), rowFixed: match[3] === '$', row: Number(match[4] ?? 0) }, end: (match[0] ?? '').length };
}

/** Reads a formula: its references, and everything else as it is written. */
export function read(formula: string): Token[] {
	const out: Token[] = [];
	let plain = '';
	let at = 0;
	const flush = (): void => {
		if (plain === '') return;
		out.push({ kind: 'text', text: plain });
		plain = '';
	};
	while (at < formula.length) {
		const character = formula.charAt(at);
		// A string constant holds no reference, whatever it says.
		if (character === '"') {
			const end = endOfQuoted(formula, at);
			const stop = end < 0 ? formula.length : end;
			plain += formula.slice(at, stop);
			at = stop;
			continue;
		}
		const error = formula.slice(at).match(ERROR);
		if (error) {
			plain += error[0] ?? '';
			at += (error[0] ?? '').length;
			continue;
		}
		// A reference with its sheet: the sheet's name, `!`, a cell, and a range's end when there is one.
		const sheet = sheetBefore(formula, at);
		if (sheet) {
			const first = cellAt(formula.slice(sheet.end));
			if (first) {
				let to: Place | null = null;
				let end = sheet.end + first.end;
				if (formula.charAt(end) === ':') {
					const other = sheetBefore(formula, end + 1);
					const second = other ? cellAt(formula.slice(other.end)) : cellAt(formula.slice(end + 1));
					if (second && (!other || other.name === sheet.name)) {
						to = second.place;
						end = (other ? other.end : end + 1) + second.end;
					}
				}
				flush();
				out.push({ kind: 'ref', reference: { sheet: sheet.name, from: first.place, to } });
				at = end;
				continue;
			}
		}
		const rest = formula.slice(at);
		const number = rest.match(NUMBER);
		// A cell of the sheet the formula is in, and the range it begins when a colon follows; a name that begins like a cell, as a function's, is not one.
		const cell = number ? null : cellAt(rest);
		if (cell && !/[A-Za-z0-9_.\\(]/.test(formula.charAt(at + cell.end))) {
			flush();
			let end = at + cell.end;
			let to: Place | null = null;
			if (formula.charAt(end) === ':') {
				const second = cellAt(formula.slice(end + 1));
				if (second && !/[A-Za-z0-9_.\\(]/.test(formula.charAt(end + 1 + second.end))) {
					to = second.place;
					end += 1 + second.end;
				}
			}
			out.push({ kind: 'ref', reference: { sheet: null, from: cell.place, to } });
			at = end;
			continue;
		}
		if (number) {
			plain += number[0] ?? '';
			at += (number[0] ?? '').length;
			continue;
		}
		if (IDENTIFIER.test(character)) {
			let end = at + 1;
			while (end < formula.length && IDENTIFIER.test(formula.charAt(end))) end++;
			plain += formula.slice(at, end);
			at = end;
			continue;
		}
		plain += character;
		at++;
	}
	flush();
	return out;
}

/** The formula written again from what it was read into. */
const write = (tokens: Token[]): string => tokens.map((one) => (one.kind === 'text' ? one.text : writeReference(one.reference))).join('');

/** Every reference of a formula, in order. */
export function referencesIn(formula: string): Reference[] {
	return read(formula).flatMap((one) => (one.kind === 'ref' ? [one.reference] : []));
}

/** One place after rows or columns are inserted or deleted before it; null when it was deleted. */
function movedPlace(one: Place, change: Shift): Place | null {
	const axis = change.kind === 'rows' ? 'row' : 'column';
	const value = one[axis];
	if (change.count > 0) return value >= change.at ? { ...one, [axis]: value + change.count } : one;
	const size = -change.count;
	if (value < change.at) return one;
	if (value < change.at + size) return null;
	return { ...one, [axis]: value - size };
}

/** A reference after rows or columns are inserted or deleted in the sheet `change.sheet`; null when nothing of it is left. A reference to another sheet, or to a span of sheets, is not moved. */
export function moved(reference: Reference, change: Change): Reference | null {
	// A reference without a sheet is to the sheet the formula is in.
	const sheet = reference.sheet ?? change.home;
	if (sheet !== change.sheet) return reference;
	if (reference.to === null) {
		const place = movedPlace(reference.from, change);
		return place ? { sheet: reference.sheet, from: place, to: null } : null;
	}
	const axis = change.kind === 'rows' ? 'row' : 'column';
	const [low, high] = reference.from[axis] <= reference.to[axis] ? [reference.from, reference.to] : [reference.to, reference.from];
	let first = low[axis];
	let last = high[axis];
	if (change.count > 0) {
		// Inserted inside the range, from its first cell on, the range takes them in; inserted before it, it moves.
		if (change.at <= first) {
			first += change.count;
			last += change.count;
		} else if (change.at <= last) last += change.count;
	} else {
		const size = -change.count;
		// Deleted rows take their part of the range away; an end among them becomes the first row after them, or the last before them.
		if (first >= change.at + size) first -= size;
		else if (first >= change.at) first = change.at;
		if (last >= change.at + size) last -= size;
		else if (last >= change.at) last = change.at - 1;
		if (last < first) return null;
	}
	return { sheet: reference.sheet, from: { ...low, [axis]: first }, to: { ...high, [axis]: last } };
}

/** The formula with its references moved as rows or columns are inserted or deleted in the sheet `change.sheet`; a reference left with nothing becomes `#REF!`. */
export function movedFormula(formula: string, change: Change): string {
	return write(
		read(formula).map((one) => {
			if (one.kind === 'text') return one;
			const after = moved(one.reference, change);
			return after ? { kind: 'ref', reference: after } : { kind: 'text', text: '#REF!' };
		}),
	);
}

/** The formula as it is written for a sheet of another name, in every reference to it. */
export function renamedFormula(formula: string, from: string, to: string): string {
	return write(
		read(formula).map((one) => {
			if (one.kind === 'text' || one.reference.sheet === null) return one;
			const sheet = one.reference.sheet.includes(':')
				? one.reference.sheet
						.split(':')
						.map((part) => (part === from ? to : part))
						.join(':')
				: one.reference.sheet === from
					? to
					: one.reference.sheet;
			return { kind: 'ref', reference: { ...one.reference, sheet } };
		}),
	);
}

/** The formula after a sheet is taken away: each reference to it has nothing left. */
export function withoutSheet(formula: string, sheet: string): string {
	return write(
		read(formula).map((one) =>
			one.kind === 'text' || one.reference.sheet === null || (!one.reference.sheet.includes(':') && one.reference.sheet !== sheet)
				? one
				: { kind: 'text', text: '#REF!' },
		),
	);
}

/** A formula copied from one cell to another, as a fill or a paste copies it: the references that are not fixed move by the same rows and columns. */
export function copiedFormula(formula: string, rows: number, columns: number): string {
	const shift = (one: Place): Place => ({ ...one, column: one.columnFixed ? one.column : one.column + columns, row: one.rowFixed ? one.row : one.row + rows });
	return write(
		read(formula).map((one) =>
			one.kind === 'text' ? one : { kind: 'ref', reference: { sheet: one.reference.sheet, from: shift(one.reference.from), to: one.reference.to ? shift(one.reference.to) : null } },
		),
	);
}

/** Refuses a formula that is not complete: one that ends inside a string constant. */
export function checkedFormula(formula: string): string {
	let at = 0;
	while (at < formula.length) {
		if (formula.charAt(at) !== '"') {
			at++;
			continue;
		}
		const end = endOfQuoted(formula, at);
		if (end < 0) throw new AppError('unsupported', '公式里的引号没有闭合');
		at = end + 1;
	}
	return formula;
}
