import { sha256Hex } from '../../core/bytes';
import type { Candidate } from '../../core/contracts';
import {
	dominantEnding,
	encodeField,
	parseDocument,
	type CsvField,
	type CsvIssue,
	type CsvRecord,
} from './parser';

export type CsvFilter = { column: number; query: string; caseSensitive: boolean };

export type CsvColumnOrder = { column: number; ascending: boolean };

/** A CSV text as another is compared with it: parsed once, and kept for as long as it is the base. */
export type CsvBaseline = ReturnType<typeof parseDocument>;

/**
 * Editable CSV model. Records keep their original byte ranges; only dirty
 * fields are re-encoded. Structural edits record the intentional change so
 * verification can skip positional raw comparison.
 */
export class CsvModel {
	readonly text: string;
	readonly separator: string;
	readonly records: CsvRecord[];
	readonly issues: CsvIssue[];
	readonly trailingEnding: boolean;
	structural = false;
	private readonly changed = new Set<string>();
	private readonly fieldIds: WeakSet<CsvField>;
	private readonly baseRecordIds: number[];
	private readonly baseText: string;

	private constructor(source: ReturnType<typeof parseDocument>) {
		this.text = source.text;
		this.baseText = source.text;
		this.separator = source.separator;
	this.records = source.records;
		this.issues = source.issues;
		this.trailingEnding = source.trailingEnding;
		this.baseRecordIds = source.records.map((record) => record.id);
		this.fieldIds = new WeakSet(source.records.flatMap((record) => record.fields));
	}

	static fromText(text: string, separator?: string): CsvModel {
		return new CsvModel(parseDocument(text, separator));
	}

	get columnCount(): number {
		let columns = 0;
		for (const record of this.records) columns = Math.max(columns, record.fields.length);
		return columns;
	}

	get rowCount(): number {
		return this.records.length;
	}

	field(record: number, column: number): CsvField | null {
		return this.records[record]?.fields[column] ?? null;
	}

	value(record: number, column: number): string {
		return this.field(record, column)?.value ?? '';
 	}

	setValue(record: number, column: number, value: string): boolean {
		const row = this.records[record];
		if (!row || column < 0) return false;
		// Short rows get virtual blank cells; editing one materializes enough
		// fields for the new value without padding untouched rows on save.
		while (row.fields.length <= column) {
			row.fields.push(this.newField(column + 1, row.fields.length));
		}
		const field = row.fields[column]!;
		if (field.value === value) return false;
		field.value = value;
		field.dirty = true;
		this.changed.add(`${record}:${column}`);
		return true;
 	}

	/** Applies a clipboard rectangle starting at a cell. One history operation. */
	paste(record: number, column: number, grid: readonly (readonly string[])[]): number {
		let changed = 0;
		for (let r = 0; r < grid.length; r++) {
			const targetRecord = record + r;
			if (targetRecord >= this.records.length) break;
			for (let c = 0; c < grid[r]!.length; c++) {
				const targetColumn = column + c;
				if (targetColumn >= this.records[targetRecord]!.fields.length) break;
				if (this.setValue(targetRecord, targetColumn, grid[r]![c]!)) changed++;
			}
		}
		return changed;
	}

	insertRow(at: number): CsvRecord {
		const index = Math.max(0, Math.min(at, this.records.length));
		const columns = Math.max(1, this.columnCount);
		const ending = this.records.length > 0 ? dominantEnding(this.records) : '\n';
		const fields: CsvField[] = [];
		for (let c = 0; c < columns; c++) {
			fields.push(this.newField(columns, c));
		}
		const record: CsvRecord = {
			id: Math.max(...this.records.map((item) => item.id), 0) + 1,
			fields,
			ending,
			start: -1,
		end: -1,
			originalIndex: index,
		};
		if (index === this.records.length) {
			const last = this.records[this.records.length - 1];
			if (last && last.ending === '' && !this.trailingEnding) {
				last.ending = ending;
				record.ending = '';
			}
		}
		this.records.splice(index, 0, record);
		this.reindex();
		this.structural = true;
		return record;
	}

	deleteRow(at: number): boolean {
		if (at < 0 || at >= this.records.length) return false;
		const wasLast = at === this.records.length - 1;
		this.records.splice(at, 1);
		if (wasLast && !this.trailingEnding) {
			const last = this.records[this.records.length - 1];
			if (last) last.ending = '';
		}
		this.reindex();
		this.structural = true;
		return true;
	}

	insertColumn(at: number): void {
		const columns = Math.max(1, this.columnCount);
		const index = Math.max(0, Math.min(at, columns));
		for (const record of this.records) {
			record.fields.splice(index, 0, this.newField(columns + 1, index));
		}
		this.reindex();
		this.structural = true;
	}

	deleteColumn(at: number): boolean {
		if (this.columnCount <= 1 || at < 0 || at >= this.columnCount) return false;
		for (const record of this.records) {
			if (at < record.fields.length) record.fields.splice(at, 1);
		}
		this.reindex();
		this.structural = true;
		return true;
	}

	sort(columns: readonly CsvColumnOrder[], hasHeader: boolean): void {
		const start = hasHeader && this.records.length > 0 ? 1 : 0;
		const rows = this.records.slice(start);
		// A record's line ending is what separates it from the next record, wherever either of them goes: the
		// endings stay in their places, in their order, and the last of them is left off a file that had none.
		const endings = this.records.map((record) => record.ending);
		rows.sort((a, b) => {
			for (const order of columns) {
				const left = a.fields[order.column]?.value ?? '';
				const right = b.fields[order.column]?.value ?? '';
				const comparison = compareValues(left, right);
				if (comparison !== 0) return order.ascending ? comparison : -comparison;
			}
			// Records that are equal on every column keep the order they are in.
			return a.originalIndex - b.originalIndex;
		});
		this.records.splice(start, this.records.length - start, ...rows);
		this.records.forEach((record, at) => {
			record.ending = endings[at] ?? '';
		});
		this.reindex();
		this.structural = true;
	}

	/** Display mapping; never mutates record order. */
	visibleRows(filter: CsvFilter | null): number[] {
		const rows: number[] = [];
		for (let index = 0; index < this.records.length; index++) {
			if (!filter || filter.query.length === 0) {
				rows.push(index);
				continue;
			}
			const value = this.records[index]!.fields[filter.column]?.value ?? '';
			const haystack = filter.caseSensitive ? value : value.toLowerCase();
			const needle = filter.caseSensitive ? filter.query : filter.query.toLowerCase();
			if (haystack.includes(needle)) rows.push(index);
		}
		return rows;
	}

	toText(): string {
		let output = '';
		for (const record of this.records) {
			output += record.fields.map((field) => this.rawOf(field)).join(this.separator);
			output += record.ending;
		}
		if (!this.trailingEnding) {
			const last = this.records[this.records.length - 1];
			if (last?.ending) output = output.slice(0, output.length - last.ending.length);
		} else if (this.records.length > 0 && !/(\r\n|\r|\n)$/.test(output)) {
			// The final record may be newly inserted; restore the original file's
			// trailing-newline property.
			output += dominantEnding(this.records);
		}
		return output;
	}

	/** A field as the file holds it: its own bytes while it is not edited, and what its value encodes to once it is. */
	private rawOf(field: CsvField): string {
		if (!field.dirty && field.start >= 0 && this.fieldIds.has(field)) {
			return this.baseText.slice(field.start, field.end);
		}
		return encodeField(field.value, this.separator, field.quoted);
	}

	/**
	 * What differs between this model and the base it is verified against, as that verification sees it:
	 * `structural` when the shape is another — records, fields in a record, or the separator — and else every
	 * field whose text in the file is not what it was. It is found again from the two texts every time, so it is
	 * true after an undo or a redo rebuilt the table from its text, and after a save made the file the base.
	 */
	changesFrom(baseline: CsvBaseline): string[] {
		const base = baseline.records;
		if (this.structural) return ['structural'];
		if (base.length !== this.records.length || baseline.separator !== this.separator) return ['structural'];
		if (base.some((record, at) => record.fields.length !== this.records[at]!.fields.length)) return ['structural'];
		const changed: string[] = [];
		for (let at = 0; at < this.records.length; at++) {
			const fields = this.records[at]!.fields;
			const baseFields = base[at]!.fields;
			for (let column = 0; column < fields.length; column++) {
				const field = baseFields[column]!;
				if (this.rawOf(fields[column]!) !== baseline.text.slice(field.start, field.end)) changed.push(`${at}:${column}`);
			}
		}
		return changed.sort();
	}

	/** Canonical value form used by independent candidate verification. */
	canonical(): string {
		return JSON.stringify({
			separator: this.separator,
			records: this.records.map((record) => record.fields.map((field) => field.value)),
		});
	}

	canonicalHash(): string {
		return sha256Hex(new TextEncoder().encode(this.canonical()));
	}

	changedDescriptors(): string[] {
		if (this.structural) return ['structural'];
		return [...this.changed].sort();
	}

	issuesText(): string {
		return this.issues.map((issue) => `第 ${issue.record + 1} 行第 ${issue.field + 1} 列：${issue.message}`).join('；');
	}

	toCandidate(revision: number, intentPrefix: string[] = []): Candidate {
		const canonicalHash = this.canonicalHash();
		return {
			revision,
			bytes: new TextEncoder().encode(this.toText()),
			changedParts: this.structural ? ['structure'] : [...this.changed],
			intent: [
				...intentPrefix,
				`csv-canonical:${canonicalHash}`,
				`csv-separator:${this.separator}`,
				`csv-trailing:${this.trailingEnding ? '1' : '0'}`,
				`csv-changed:${this.changedDescriptors().join(',')}`,
			],
		};
	}

	private newField(columns: number, column: number): CsvField {
		return {
			id: 0,
			value: '',
			quoted: false,
			start: -1,
			end: -1,
			dirty: true,
			record: 0,
			column: columns >= 0 ? column : 0,
		};
	}

	private reindex(): void {
		for (let r = 0; r < this.records.length; r++) {
			const record = this.records[r]!;
			record.originalIndex = r;
			for (let c = 0; c < record.fields.length; c++) {
				record.fields[c]!.record = r;
				record.fields[c]!.column = c;
			}
		}
	}
}

/** How two values are ordered: as numbers when both are written as one, and else as text in Chinese order. */
export function compareValues(left: string, right: string): number {
	const leftNumber = Number(left);
	const rightNumber = Number(right);
	const leftNumeric = left.trim().length > 0 && Number.isFinite(leftNumber) && String(leftNumber) === left.trim();
	const rightNumeric = right.trim().length > 0 && Number.isFinite(rightNumber) && String(rightNumber) === right.trim();
	if (leftNumeric && rightNumeric) return leftNumber - rightNumber;
	return left.localeCompare(right, 'zh-Hans-CN', { numeric: false });
}
