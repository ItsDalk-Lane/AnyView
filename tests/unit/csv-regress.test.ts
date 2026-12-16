import { describe, expect, it } from 'vitest';
import { CsvModel } from '../../src/formats/csv/model';
import { CsvHandler } from '../../src/formats/csv/handler';
import { parseDocument } from '../../src/formats/csv/parser';
import { sha256Hex } from '../../src/core/bytes';
import type { Candidate, Snapshot, Verdict } from '../../src/core/contracts';

/**
 * Scribe S04 and S05 at the model and the verifier: a file sorted while its last record has no line ending, and
 * what the model says of its changes after its table was rebuilt from text, as an undo or a redo does.
 */

function snapshotOf(name: string, text: string): Snapshot {
	const bytes = new TextEncoder().encode(text);
	return { id: name, path: name, format: 'csv', bytes, hash: sha256Hex(bytes) };
}

/** The candidate the editor makes of a model: what it says of its changes is found from the file's text. */
function candidateFor(model: CsvModel, baseText: string, revision = 1): Candidate {
	const bytes = new TextEncoder().encode(model.toText());
	const changes = model.changesFrom(parseDocument(baseText, model.separator));
	return {
		revision,
		bytes,
		changedParts: changes.includes('structural') ? ['structure'] : changes,
		intent: [
			`csv-canonical:${model.canonicalHash()}`,
			`csv-separator:${model.separator}`,
			`csv-trailing:${model.trailingEnding ? '1' : '0'}`,
			`csv-changed:${changes.join(',')}`,
		],
	};
}

const SALES = [
	'编号,产品,地区,数量,金额',
	'0001,笔,华东,3,30',
	'0002,纸,华北,5,50',
	'0003,墨,华南,2,20',
	'0004,尺,华东,4,40',
	'0005,袋,华北,1,10',
	'0006,盒,华南,6,60',
	'0007,钉,华东,2,20',
	'0008,绳,华北,3,30',
	'0009,胶,华南,1,10',
	'0010,带,华东,5,50',
	'0011,夹,华北,4,40',
	'0012,加急,华南,4,40',
];

describe('a file sorted while its last record has no line ending (Scribe S05)', () => {
	const handler = new CsvHandler();

	/** The file sorted by one column, written out, and verified against the original as a save is. */
	async function sorted(text: string, column: number, ascending = true): Promise<{ disk: string; verdict: Verdict }> {
		const model = CsvModel.fromText(text);
		model.sort([{ column, ascending }], true);
		return { disk: model.toText(), verdict: await handler.verify(snapshotOf('销售明细.csv', text), candidateFor(model, text)) };
	}

	it('S05.1 the record that had no line ending, moved into the middle, has one on each side', async () => {
		const text = SALES.join('\n');
		const { disk, verdict } = await sorted(text, 4);
		expect(verdict).toEqual({ kind: 'safe' });
		const lines = disk.split('\n');
		expect(lines).toHaveLength(13);
		expect(lines[0]).toBe('编号,产品,地区,数量,金额');
		expect(lines.map((line) => line.split(',')[1])).toEqual(['产品', '袋', '胶', '墨', '钉', '笔', '绳', '尺', '夹', '加急', '纸', '带', '盒']);
		// The record without an ending is now followed by one, and the file still ends without one.
		expect(disk).toContain('0012,加急,华南,4,40\n0002,纸,华北,5,50');
		expect(disk.endsWith('0006,盒,华南,6,60')).toBe(true);
		// Every record is where its number says: the content travelled with it.
		expect(lines.slice(1).map((line) => line.split(',')[0])).toEqual(['0005', '0009', '0003', '0007', '0001', '0008', '0004', '0011', '0012', '0002', '0010', '0006']);
	});

	it('S05.2 the last record staying last, and files with and without a final line ending, come out as they went in', async () => {
		// Sorted by the number, ascending: nothing moves, whatever the file ends with.
		for (const ending of ['', '\n', '\r\n']) {
			const text = SALES.join('\n') + ending;
			const { disk, verdict } = await sorted(text, 0);
			expect(verdict).toEqual({ kind: 'safe' });
			expect(disk).toBe(text);
		}
		// Descending: the record that had the ending is now first, and the file keeps its ending.
		const withEnding = SALES.join('\r\n') + '\r\n';
		const descending = await sorted(withEnding, 0, false);
		expect(descending.verdict).toEqual({ kind: 'safe' });
		expect(descending.disk.startsWith('编号,产品,地区,数量,金额\r\n0012,加急,华南,4,40\r\n')).toBe(true);
		expect(descending.disk.endsWith('0001,笔,华东,3,30\r\n')).toBe(true);
		// Without the ending: the first record, now last, goes without one.
		const without = await sorted(SALES.join('\r\n'), 0, false);
		expect(without.verdict).toEqual({ kind: 'safe' });
		expect(without.disk.endsWith('0001,笔,华东,3,30')).toBe(true);
	});

	it('S05.3 mixed line endings stay where they were, a quoted field with newlines in it travels whole, and equals keep their order', async () => {
		const text = '名称,备注,金额\n甲,"一行\r\n二行 ""好""",20\n乙,普通,10\r\n丙,"三行\n四行",10\n丁,末尾,30';
		const { disk, verdict } = await sorted(text, 2);
		expect(verdict).toEqual({ kind: 'safe' });
		const parsed = parseDocument(disk);
		expect(parsed.issues).toEqual([]);
		expect(parsed.records.map((record) => record.fields[0]!.value)).toEqual(['名称', '乙', '丙', '甲', '丁']);
		// 乙 and 丙 both have 10: 乙 was before 丙 and still is.
		expect(parsed.records[1]!.fields[1]!.value).toBe('普通');
		expect(parsed.records[2]!.fields[1]!.value).toBe('三行\n四行');
		expect(parsed.records[3]!.fields[1]!.value).toBe('一行\r\n二行 "好"');
		// The endings are the file's own, in their places — the one after 丙 is the one that was after 乙 — and the
		// quoted newlines inside the fields are untouched.
		expect(disk).toBe('名称,备注,金额\n乙,普通,10\n丙,"三行\n四行",10\r\n甲,"一行\r\n二行 ""好""",20\n丁,末尾,30');
		// Sorted again, the records that are equal on the new column keep the order the last sort left.
		const tied = CsvModel.fromText('名称,组,金额\n甲,B,20\n乙,A,10\n丙,A,10\n丁,B,30\n');
		tied.sort([{ column: 2, ascending: true }], true);
		expect(tied.records.slice(1).map((record) => record.fields[0]!.value)).toEqual(['乙', '丙', '甲', '丁']);
		tied.sort([{ column: 1, ascending: false }], true);
		expect(tied.records.slice(1).map((record) => record.fields[0]!.value)).toEqual(['甲', '丁', '乙', '丙']);
	});

	it('S05.4 the verifier still refuses a sorted file that is not what the model holds', async () => {
		const model = CsvModel.fromText(SALES.join('\n'));
		model.sort([{ column: 4, ascending: true }], true);
		const candidate = candidateFor(model, SALES.join('\n'));
		const glued = new TextEncoder().encode(model.toText().replace('0012,加急,华南,4,40\n', '0012,加急,华南,4,40'));
		const verdict = await handler.verify(snapshotOf('销售明细.csv', SALES.join('\n')), { ...candidate, bytes: glued });
		expect(verdict.kind).toBe('invalid');
	});
});

describe('what a model says of its changes once its table was rebuilt from text (Scribe S04)', () => {
	const base = SALES.join('\n');
	const handler = new CsvHandler();

	/** What an undo or a redo does: a new table from the text the grid showed before. */
	function rebuiltFrom(text: string): CsvModel {
		return CsvModel.fromText(text, ',');
	}

	it('S04.1 the edit undone and redone is one field changed, as it was before the undo', async () => {
		const edited = base.replace('0001,笔,华东', '0001,彩笔,华东');
		const model = rebuiltFrom(edited);
		expect(model.changesFrom(parseDocument(base, ','))).toEqual(['1:1']);
		const verdict = await handler.verify(snapshotOf('销售明细.csv', base), candidateFor(model, base));
		expect(verdict).toEqual({ kind: 'safe' });
		// Back to the file: nothing changed, and a save of it writes nothing.
		expect(rebuiltFrom(base).changesFrom(parseDocument(base, ','))).toEqual([]);
	});

	it('S04.2 after a save the file is the base: an undo past the save is a change of the file as it is', async () => {
		const first = base.replace('0001,笔,华东', '0001,彩笔,华东');
		const saved = first.replace('0002,纸,华北', '0002,白纸,华北');
		const undone = rebuiltFrom(first);
		expect(undone.changesFrom(parseDocument(saved, ','))).toEqual(['2:1']);
		expect(await handler.verify(snapshotOf('x', saved), candidateFor(undone, saved))).toEqual({ kind: 'safe' });
		// Held to what the file was before that save, it would say nothing changed where something had.
		expect(undone.changesFrom(parseDocument(base, ','))).toEqual(['1:1']);
	});

	it('S04.3 a field whose bytes were not touched is not said to be changed, and one edited back to its text is not either', () => {
		const model = CsvModel.fromText(base);
		// A value with a leading zero and one that needs no quotes: only the edited one is changed.
		model.setValue(3, 3, '7');
		expect(model.changesFrom(parseDocument(base, ','))).toEqual(['3:3']);
		model.setValue(3, 3, '7 ');
		expect(model.changesFrom(parseDocument(base, ','))).toEqual(['3:3']);
		// Edited back to the text the file holds, it is not a change any more, though the field was edited.
		model.setValue(3, 3, '2');
		expect(model.changesFrom(parseDocument(base, ','))).toEqual([]);
		model.setValue(1, 0, '1');
		expect(model.changesFrom(parseDocument(base, ','))).toEqual(['1:0']);
	});

	it('S04.4 a row or a column added, or a sorted table, is structure; a table rebuilt from a sorted text says what differs field by field', async () => {
		const model = CsvModel.fromText(base);
		model.insertRow(13);
		expect(model.changesFrom(parseDocument(base, ','))).toEqual(['structural']);
		const sortedText = (() => {
			const sorted = CsvModel.fromText(base);
			sorted.sort([{ column: 4, ascending: true }], true);
			return sorted.toText();
		})();
		const rebuilt = rebuiltFrom(sortedText);
		const changed = rebuilt.changesFrom(parseDocument(base, ','));
		expect(changed).not.toContain('structural');
		expect(changed).toContain('1:1');
		expect(await handler.verify(snapshotOf('x', base), candidateFor(rebuilt, base))).toEqual({ kind: 'safe' });
	});
});
