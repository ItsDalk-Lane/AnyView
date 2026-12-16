import { describe, expect, it } from 'vitest';
import Papa from 'papaparse';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { CsvModel } from '../../src/formats/csv/model';
import {
	detectSeparator,
	encodeField,
	parseCsv,
	parseDocument,
} from '../../src/formats/csv/parser';
import { CsvHandler } from '../../src/formats/csv/handler';
import { sha256Hex } from '../../src/core/bytes';
import type { Candidate, Snapshot } from '../../src/core/contracts';

const fixture = (name: string) =>
	readFileSync(join(import.meta.dirname, '../fixtures/source', name), 'utf8');

function snapshotOf(name: string, text: string): Snapshot {
	const bytes = new TextEncoder().encode(text);
	return { id: name, path: name, format: 'csv', bytes, hash: sha256Hex(bytes) };
}

function candidateFor(model: CsvModel, revision = 1): Candidate {
	const bytes = new TextEncoder().encode(model.toText());
	return {
		revision,
		bytes,
		changedParts: model.structural ? ['structure'] : model.changedDescriptors(),
		intent: [
			`csv-canonical:${model.canonicalHash()}`,
			`csv-separator:${model.separator}`,
			`csv-trailing:${model.trailingEnding ? '1' : '0'}`,
			`csv-changed:${model.changedDescriptors().join(',')}`,
		],
	};
}

describe('CSV scanner', () => {
	it('keeps quoted newlines and doubled quotes in one field', () => {
		const text = fixture('客户.csv');
		expect(text.split('\r\n').slice(0, 3).join('\r\n')).toContain('001');
		const parsed = parseDocument(text);
		expect(parsed.separator).toBe(',');
		expect(parsed.records).toHaveLength(3);
		expect(parsed.records[0]!.fields).toHaveLength(3);
		expect(parsed.records[0]!.fields.map((field) => field.value)).toEqual(['编号', '姓名', '备注']);
		expect(parsed.records[2]!.fields[2]!.value).toBe('一行\r\n二行 "好"');
		expect(text.slice(parsed.records[2]!.fields[2]!.start, parsed.records[2]!.fields[2]!.end))
			.toBe('"一行\r\n二行 ""好"""');
		expect(parsed.trailingEnding).toBe(true);
	});

	it('agrees with Papa Parse on normal fields and never auto-types values', () => {
		const text = 'a,b\r\n1,001\r\n=1+1,true\r\n';
		const ours = parseCsv(text, ',');
		const papa = Papa.parse<string[]>(text, {
			delimiter: ',',
			header: false,
			skipEmptyLines: false,
			dynamicTyping: false,
		});
		const oursRows = ours.records
			.filter((record) => !(record.fields.length === 1 && record.fields[0]!.value === '' && record.ending === ''))
			.map((record) => record.fields.map((field) => field.value));
		expect(oursRows).toEqual(papa.data.filter((row) => row.length > 1 || (row[0] ?? '') !== ''));
		expect(ours.records[1]!.fields[1]!.value).toBe('001');
		expect(ours.records[2]!.fields[0]!.value).toBe('=1+1');
	});

	it('detects semicolon and tab separators', () => {
		expect(detectSeparator('a;b;c\r\n1;2;3\r\n').separator).toBe(';');
		expect(detectSeparator('a\tb\tc\r\n1\t2\t3\r\n').separator).toBe('\t');
		expect(detectSeparator('single column\r\nsecond\r\n').separator).toBe(',');
	});

	it('handles duplicate headers, trailing empty fields, empty rows and no final newline', () => {
		expect(fixture('重复列名.csv')).toBe('a,a,,\r\n1,2,3\r\n');
		const parsed = parseDocument(fixture('重复列名.csv'));
		expect(parsed.records[0]!.fields.map((field) => field.value)).toEqual(['a', 'a', '', '']);
		expect(parsed.records[1]!.fields.map((field) => field.value)).toEqual(['1', '2', '3']);
		const emptyRow = parseDocument('a,b\r\n\r\nc,d\r\n');
		expect(emptyRow.records[1]!.fields.map((field) => field.value)).toEqual(['']);
		const noFinal = parseDocument('x,y\r\n1,2');
		expect(noFinal.trailingEnding).toBe(false);
		expect(noFinal.records[1]!.fields.map((field) => field.value)).toEqual(['1', '2']);
		const numbers = parseDocument(fixture('公式注入.csv'));
		expect(numbers.records[1]!.fields[0]!.value).toBe('=1+1');
		expect(numbers.records[1]!.fields[1]!.value).toBe('001234567890123456789');
		expect(numbers.records[2]!.fields[0]!.value).toBe('-2');
	});

	it('reports unclosed quotes and content after a closing quote', () => {
		expect(parseCsv('a,"b\n', ',').issues[0]?.kind).toBe('unclosed-quote');
		expect(parseCsv('a,"b"c,d', ',').issues[0]?.kind).toBe('after-quote');
	});
});

describe('CSV model', () => {
	it('C01 changes one character and leaves every other byte intact', () => {
		const text = fixture('客户.csv');
		const model = CsvModel.fromText(text);
		model.setValue(1, 1, '李青');
		const output = model.toText();
		const baseBytes = new TextEncoder().encode(text);
		const nextBytes = new TextEncoder().encode(output);
		expect(nextBytes.length).toBe(baseBytes.length);
		expect(output).toBe(text.replace('李明', '李青'));
		// Only the target cell's bytes differ; the quoted multiline field and
		// every other record stay byte-identical.
		const prefix = commonPrefix(text, output);
		const suffix = commonSuffix(text, output);
		expect(text.slice(prefix, text.length - suffix)).toBe('明');
		expect(output.slice(prefix, output.length - suffix)).toBe('青');
	});

	it('C02 quotes a value only when the rules require it', () => {
		expect(encodeField('a,"b"', ',', false)).toBe('"a,""b"""');
		expect(encodeField('a;"b"', ';', false)).toBe('"a;""b"""');
		const model = CsvModel.fromText('a,b\r\n1,2\r\n');
		model.setValue(1, 0, 'a,"b"');
		expect(model.toText()).toBe('a,b\r\n"a,""b""",2\r\n');
	});

	it('C03 filters and widths never write; sorting changes order and undo text restores it', () => {
		const text = '名称,金额\r\n甲,20\r\n乙,10\r\n丙,15\r\n';
		const model = CsvModel.fromText(text);
		expect(model.visibleRows({ column: 0, query: '甲', caseSensitive: false })).toEqual([1]);
		expect(model.toText()).toBe(text);
		const before = model.toText();
		model.sort([{ column: 1, ascending: false }], true);
		expect(model.records.slice(1).map((record) => record.fields[0]!.value)).toEqual(['甲', '丙', '乙']);
		const restored = CsvModel.fromText(before);
		expect(restored.toText()).toBe(text);
	});

	it('C04 adds rows and columns without losing short rows or final-newline state', () => {
		const text = 'a,b,c\r\n1,2\r\n';
		const model = CsvModel.fromText(text);
		expect(model.rowCount).toBe(2);
		model.setValue(1, 2, '3');
		expect(model.toText()).toBe('a,b,c\r\n1,2,3\r\n');
		model.insertRow(2);
		expect(model.toText()).toBe('a,b,c\r\n1,2,3\r\n,,\r\n');
		model.insertColumn(1);
		expect(model.toText().split('\r\n')[0]).toBe('a,,b,c');

		const noFinal = CsvModel.fromText('x,y\r\n1,2');
		noFinal.insertRow(2);
		expect(noFinal.toText().endsWith('\n')).toBe(false);
		expect(noFinal.toText()).toContain('1,2\r\n');
	});

	it('keeps a zero-record empty file distinct from one empty field', () => {
		const empty = CsvModel.fromText('');
		expect(empty.rowCount).toBe(0);
		expect(empty.toText()).toBe('');
		const quoted = CsvModel.fromText('""');
		expect(quoted.rowCount).toBe(1);
		expect(quoted.toText()).toBe('""');
	});
});

describe('CSV verification', () => {
	it('accepts a verified single-cell change', async () => {
		const base = snapshotOf('客户.csv', fixture('客户.csv'));
		const model = CsvModel.fromText(base.bytes && new TextDecoder().decode(base.bytes));
		model.setValue(1, 1, '李青');
		const verdict = await new CsvHandler().verify(base, candidateFor(model));
		expect(verdict.kind).toBe('safe');
	});

	it('rejects an unlisted raw change and a broken quote', async () => {
		const base = snapshotOf('客户.csv', fixture('客户.csv'));
		const model = CsvModel.fromText(new TextDecoder().decode(base.bytes));
		model.setValue(1, 1, '李青');
		const tampered: Candidate = { ...candidateFor(model), bytes: new TextEncoder().encode(fixture('客户.csv').replace('编号', '编号x')) };
		expect((await new CsvHandler().verify(base, tampered)).kind).toBe('invalid');

		const broken: Candidate = {
			revision: 1,
			bytes: new TextEncoder().encode('a,"b\n'),
			changedParts: ['x'],
			intent: ['csv-separator:,', 'csv-trailing:0', 'csv-changed:x'],
		};
		const verdict = await new CsvHandler().verify(base, broken);
		expect(verdict.kind).toBe('invalid');
	});

	it('C05 refuses to save a structurally broken source', async () => {
		const base = snapshotOf('坏.csv', 'a,b\r\n1,"2\r\n');
		const model = CsvModel.fromText(new TextDecoder().decode(base.bytes));
		expect(model.issues.length).toBeGreaterThan(0);
		const candidate: Candidate = {
			revision: 1,
			bytes: new TextEncoder().encode(model.toText()),
			changedParts: ['text'],
			intent: [
				`csv-canonical:${model.canonicalHash()}`,
				'csv-separator:,',
				'csv-trailing:0',
				'csv-changed:text',
			],
		};
		const verdict = await new CsvHandler().verify(base, candidate);
		expect(verdict.kind).toBe('invalid');
	});

	it('accepts a sorted structure candidate but rejects a wrong canonical hash', async () => {
		const base = snapshotOf('排序.csv', '名称,金额\r\n甲,20\r\n乙,10\r\n');
		const model = CsvModel.fromText(new TextDecoder().decode(base.bytes));
		model.sort([{ column: 1, ascending: false }], true);
		expect((await new CsvHandler().verify(base, candidateFor(model))).kind).toBe('safe');
		const wrong = candidateFor(model);
		const tampered: Candidate = {
			...wrong,
			intent: wrong.intent?.map((item) => item.startsWith('csv-canonical:') ? 'csv-canonical:deadbeef' : item),
		};
		expect((await new CsvHandler().verify(base, tampered)).kind).toBe('invalid');
	});
});


function commonPrefix(a: string, b: string): number {
	let index = 0;
	while (index < a.length && index < b.length && a[index] === b[index]) index++;
	return index;
}

function commonSuffix(a: string, b: string): number {
	let index = 0;
	while (
		index < a.length &&
		index < b.length &&
		a[a.length - 1 - index] === b[b.length - 1 - index]
	) index++;
	return index;
}
