/**
 * Interval-preserving CSV scanner. It keeps the original byte ranges of every
 * field so unchanged cells can be copied verbatim on save.
 */

export type CsvIssueKind = 'unclosed-quote' | 'after-quote';

export type CsvIssue = {
	kind: CsvIssueKind;
	record: number;
	field: number;
	offset: number;
	message: string;
};

export type CsvField = {
	id: number;
	/** Decoded field value, without quotes. */
	value: string;
	/** Whether the source field began with a quote. */
	quoted: boolean;
	/** Inclusive start offset in the source text; -1 for new fields. */
	start: number;
	/** Exclusive end offset; -1 for new fields. */
	end: number;
	/** True after a grid edit; forces re-encoding instead of copying raw bytes. */
	dirty: boolean;
	record: number;
	column: number;
};

export type CsvRecord = {
	id: number;
	fields: CsvField[];
	/** \r\n, \r, \n, or empty at EOF. */
	ending: string;
	start: number;
	end: number;
	/** Original logical position, used for stable sorting ties. */
	originalIndex: number;
};

export type CsvParseResult = {
	text: string;
	separator: string;
	records: CsvRecord[];
	issues: CsvIssue[];
	trailingEnding: boolean;
};

const CANDIDATES = [',', ';', '\t'] as const;

function newlineAt(text: string, index: number): string | null {
	const ch = text[index];
	if (ch === '\n') return '\n';
	if (ch === '\r') return text[index + 1] === '\n' ? '\r\n' : '\r';
	return null;
}

let nextFieldId = 1;
let nextRecordId = 1;

export function resetIds(): void {
	nextFieldId = 1;
	nextRecordId = 1;
}

/**
 * Scans one document with one separator. Quote state machine:
 * field start → unquoted / inside quotes → after closing quote.
 */
export function parseCsv(text: string, separator: string): CsvParseResult {
	const records: CsvRecord[] = [];
	const issues: CsvIssue[] = [];
	let index = 0;
	let trailingEnding = false;
	if (text.length === 0) {
		return { text, separator, records, issues, trailingEnding: false };
	}
	while (index < text.length) {
		const recordStart = index;
		const fields: CsvField[] = [];
		let ending = '';
		let recordDone = false;
		while (!recordDone) {
			const fieldStart = index;
			fields.push({
				id: nextFieldId++,
				value: '',
				quoted: false,
				start: fieldStart,
				end: fieldStart,
				dirty: false,
				record: records.length,
				column: fields.length,
			});
			const field = fields[fields.length - 1]!;
			if (text[index] === '"') {
				field.quoted = true;
				index++;
				let value = '';
				let closed = false;
				while (index < text.length) {
					const ch = text[index]!;
					if (ch === '"') {
						if (text[index + 1] === '"') {
							value += '"';
							index += 2;
							continue;
						}
						index++;
						closed = true;
						break;
					}
					value += ch;
					index++;
				}
				field.value = value;
				field.end = index;
				if (!closed) {
					issues.push({
						kind: 'unclosed-quote',
						record: records.length,
						field: field.column,
						offset: text.length - 1,
						message: '引号没有闭合',
					});
					recordDone = true;
					break;
				}
				// Content after a closing quote is a structural error. Recover it
				// into the value so the user can repair the source instead of
				// silently dropping characters.
				let extra = '';
				while (index < text.length) {
					const next = text[index]!;
					if (text.startsWith(separator, index) || newlineAt(text, index)) break;
					extra += next;
					index++;
				}
				field.end = index;
				if (extra.length > 0) {
					field.value += extra;
					issues.push({
						kind: 'after-quote',
						record: records.length,
						field: field.column,
						offset: field.end - extra.length,
						message: '右引号后出现不属于分隔符的内容',
					});
				}
			} else {
				let value = '';
				while (index < text.length) {
					const ch = text[index]!;
					if (text.startsWith(separator, index) || newlineAt(text, index)) break;
					value += ch;
					index++;
				}
				field.value = value;
				field.end = index;
			}
			if (recordDone) break;
			if (text.startsWith(separator, index)) {
				index += separator.length;
				if (index >= text.length) {
					// A trailing separator creates one final empty field but not a
					// new record.
					fields.push({
						id: nextFieldId++,
						value: '',
						quoted: false,
						start: index,
						end: index,
						dirty: false,
						record: records.length,
						column: fields.length,
					});
					ending = '';
					recordDone = true;
				}
				continue;
			}
			const newline = newlineAt(text, index);
			if (newline) {
				index += newline.length;
				ending = newline;
				recordDone = true;
			} else if (index >= text.length) {
				ending = '';
				recordDone = true;
			} else {
				// Cannot happen for a single-character separator, but keep scanning
				// defensively instead of looping forever.
				index++;
			}
		}
		const record: CsvRecord = {
			id: nextRecordId++,
			fields,
			ending,
			start: recordStart,
			end: index,
			originalIndex: records.length,
		};
		records.push(record);
		if (ending.length > 0 && index >= text.length) trailingEnding = true;
	}
	return { text, separator, records, issues, trailingEnding };
}

type SeparatorChoice = { separator: string; score: number; columns: number; ambiguous: boolean };

/** Picks a separator using the first 20 complete records and column consistency. */
export function detectSeparator(text: string): SeparatorChoice {
	let best: SeparatorChoice | null = null;
	for (const candidate of CANDIDATES) {
		const parsed = parseCsv(text, candidate);
		const first = parsed.records.slice(0, 20).filter((record) => record.ending.length > 0 || parsed.records.length <= 1);
		const counts = first.map((record) => record.fields.length);
		if (counts.length === 0) continue;
		const frequency = new Map<number, number>();
		for (const count of counts) frequency.set(count, (frequency.get(count) ?? 0) + 1);
		let modeColumns = 0;
		let modeCount = 0;
		for (const [columns, count] of frequency) {
			if (count > modeCount || (count === modeCount && columns > modeColumns)) {
				modeColumns = columns;
				modeCount = count;
			}
		}
		const ratio = modeCount / counts.length;
		if (modeColumns <= 1 || ratio < 0.6) continue;
		const score = ratio * 1000 + modeColumns * 10 + modeCount;
		if (!best || score > best.score) {
			best = {
				separator: candidate,
				score,
				columns: modeColumns,
				ambiguous: ratio < 1,
			};
		}
	}
	if (best) return best;
	return { separator: ',', score: 0, columns: 1, ambiguous: true };
}

export function parseDocument(text: string, forcedSeparator?: string): CsvParseResult {
	const detection = detectSeparator(text);
	const separator = forcedSeparator
		? forcedSeparator
		: detection.separator;
	return parseCsv(text, separator);
}

/** Parses clipboard text using tabs or commas with quoted newlines. */
export function parseClipboardGrid(text: string): string[][] {
	const separator = detectSeparator(text).separator;
	const parsed = parseCsv(text, separator);
	return parsed.records.map((record) => record.fields.map((field) => field.value));
}

export function encodeField(value: string, separator: string, wasQuoted: boolean): string {
	const quote =
		wasQuoted ||
		value.includes(separator) ||
		/["\r\n]/.test(value) ||
		/^\s|\s$/.test(value);
	return quote ? `"${value.replace(/"/g, '""')}"` : value;
}

export function dominantEnding(records: readonly CsvRecord[]): string {
	const counts = new Map<string, number>();
	let best = '\n';
	let bestCount = 0;
	for (const record of records) {
		if (!record.ending) continue;
		const count = (counts.get(record.ending) ?? 0) + 1;
		counts.set(record.ending, count);
		if (count > bestCount) {
			best = record.ending;
			bestCount = count;
		}
	}
	return best;
}
