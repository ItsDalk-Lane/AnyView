import type {
	Candidate,
	Context,
	Display,
	EditSession,
	Handler,
	Snapshot,
	Verdict,
} from '../../core/contracts';
import { element, documentOf, clear } from '../../core/dom';
import { sha256Hex } from '../../core/bytes';
import { detectText, encodingLabel } from '../../core/text';
import { decodeOrThrow, formatSize } from '../shared/decode';
import { CsvModel } from './model';
import { parseDocument, type CsvParseResult } from './parser';
import { CsvEditor } from './editor';

const PREVIEW_ROW_LIMIT = 500;

function canonicalHash(parsed: CsvParseResult): string {
	return sha256Hex(
		new TextEncoder().encode(
			JSON.stringify({
				separator: parsed.separator,
				records: parsed.records.map((record) => record.fields.map((field) => field.value)),
			}),
		),
	);
}

function intentValue(intent: readonly string[] | undefined, prefix: string): string | null {
	const item = intent?.find((entry) => entry.startsWith(`${prefix}:`));
	return item ? item.slice(prefix.length + 1) : null;
}

export class CsvHandler implements Handler {
	async preview(file: Snapshot, ctx: Context): Promise<Display> {
		const doc = documentOf(ctx.host);
		const wrapper = element(doc, 'div', { cls: 'anyview-csv anyview-csv-preview', parent: ctx.host });
		const { decoded, warning } = decodeOrThrow(file.bytes, ctx.encoding);
		element(doc, 'div', {
			cls: 'anyview-status',
			text: `${encodingLabel(decoded.encoding)} · ${formatSize(file.bytes.length)}`,
			parent: wrapper,
		});
		if (warning) element(doc, 'p', { cls: 'anyview-warning', text: warning, parent: wrapper });
		const parsed = parseDocument(decoded.text);
		if (parsed.issues.length > 0) {
			element(doc, 'p', {
				cls: 'anyview-warning',
				text: `原文结构存在问题：${parsed.issues.map((issue) => issue.message).join('；')}`,
				parent: wrapper,
			});
		}
		const scroll = element(doc, 'div', { cls: 'anyview-csv-scroll', parent: wrapper });
		const table = element(doc, 'table', { cls: 'anyview-csv-table', parent: scroll });
		const body = element(doc, 'tbody', { parent: table });
		for (const record of parsed.records.slice(0, PREVIEW_ROW_LIMIT)) {
			const row = element(doc, 'tr', { parent: body });
			element(doc, 'td', {
				cls: 'anyview-csv-rownum',
				text: String(record.originalIndex + 1),
				parent: row,
			});
			for (const field of record.fields) {
				element(doc, 'td', { text: field.value, parent: row });
			}
		}
		if (parsed.records.length > PREVIEW_ROW_LIMIT) {
			element(doc, 'p', {
				cls: 'anyview-muted',
				text: `只读预览显示前 ${PREVIEW_ROW_LIMIT} 行，共 ${parsed.records.length} 行。`,
				parent: wrapper,
			});
		}
		return {
			resize() { /* table layout is CSS-driven */ },
			dispose() { clear(wrapper); },
		};
	}

	async edit(file: Snapshot, ctx: Context, changed: () => void): Promise<EditSession> {
		const { decoded, warning } = decodeOrThrow(file.bytes, ctx.encoding);
		if (warning) ctx.warn(warning);
		const model = CsvModel.fromText(decoded.text);
		return new CsvEditor({
			host: ctx.host,
			decoded,
			model,
			changed,
			signal: ctx.signal,
		});
	}

	async verify(base: Snapshot, next: Candidate): Promise<Verdict> {
		let nextText: string;
		let baseText: string;
		try {
			nextText = decodeOrThrow(next.bytes).decoded.text;
			baseText = decodeOrThrow(base.bytes).decoded.text;
		} catch (error) {
			return { kind: 'invalid', reasons: [error instanceof Error ? error.message : '文本解码失败'] };
		}
		const separator = intentValue(next.intent, 'csv-separator') ?? parseDocument(baseText).separator;
		let parsed: CsvParseResult;
		try {
			parsed = parseDocument(nextText, separator);
		} catch (error) {
			return { kind: 'invalid', reasons: [error instanceof Error ? error.message : '候选无法解析'] };
		}
		if (parsed.issues.length > 0) {
			return {
				kind: 'invalid',
				reasons: parsed.issues.map((issue) => `第 ${issue.record + 1} 行第 ${issue.field + 1} 列：${issue.message}`),
			};
		}
		const expectedCanonical = intentValue(next.intent, 'csv-canonical');
		if (expectedCanonical && expectedCanonical !== canonicalHash(parsed)) {
			return { kind: 'invalid', reasons: ['候选字段值与导出版本不一致'] };
		}
		const expectedTrailing = intentValue(next.intent, 'csv-trailing');
		const baseParsed = parseDocument(baseText, separator);
		if (expectedTrailing && expectedTrailing !== (parsed.trailingEnding ? '1' : '0')) {
			return { kind: 'invalid', reasons: ['候选文件末尾换行状态与导出记录不一致'] };
		}
		if (parsed.trailingEnding !== baseParsed.trailingEnding) {
			return { kind: 'invalid', reasons: ['候选文件改变了原文末尾换行属性'] };
		}
		if (next.writeMode === 'copy-only') {
			// A copy is held to what the lines above read of it — its fields, its ending, its text — and it must be in an
			// encoding that can be written back from then on, or it would be no way out of the one it came from.
			const expectedText = intentValue(next.intent, 'csv-text-sha256');
			const said = intentValue(next.intent, 'encoding');
			const asMadeOut = detectText(next.bytes);
			if (expectedText && expectedText !== sha256Hex(new TextEncoder().encode(nextText))) {
				return { kind: 'invalid', reasons: ['副本文本与导出版本不一致'] };
			}
			if (asMadeOut.kind !== 'ok' || !asMadeOut.decoded.canEncode || (said && said !== asMadeOut.decoded.encoding)) {
				return { kind: 'invalid', reasons: ['副本的编码与它声明的不同，或仍是只能读取的编码'] };
			}
			return { kind: 'copy-only', reasons: ['当前编码只能读取，可另存 UTF-8 副本'] };
		}
		const changedValue = intentValue(next.intent, 'csv-changed') ?? '';
		const structural = changedValue.includes('structural');
		const changedFields = new Set<string>();
		for (const item of changedValue.split(',')) {
			if (item && !item.includes('structural') && item.includes(':')) changedFields.add(item);
		}
		if (!structural) {
			if (baseParsed.issues.length > 0 || baseParsed.records.length !== parsed.records.length) {
				return { kind: 'invalid', reasons: ['原始文件结构不完整，未解释的候选行数变化'] };
			}
			for (let r = 0; r < baseParsed.records.length; r++) {
				const baseRecord = baseParsed.records[r]!;
				const nextRecord = parsed.records[r]!;
				if (baseRecord.fields.length !== nextRecord.fields.length) {
					return { kind: 'invalid', reasons: [`第 ${r + 1} 行字段数发生变化`] };
				}
				for (let c = 0; c < baseRecord.fields.length; c++) {
					if (changedFields.has(`${r}:${c}`)) continue;
					const baseField = baseRecord.fields[c]!;
					const nextField = nextRecord.fields[c]!;
					const baseRaw = baseText.slice(baseField.start, baseField.end);
					const nextRaw = nextText.slice(nextField.start, nextField.end);
					if (baseRaw !== nextRaw) {
						return {
							kind: 'invalid',
							reasons: [`第 ${r + 1} 行第 ${c + 1} 列未编辑但原始片段发生变化`],
						};
					}
				}
			}
		}
		const baseEncoding = detectText(base.bytes);
		const nextEncoding = detectText(next.bytes);
		if (baseEncoding.kind === 'ok' && nextEncoding.kind === 'ok') {
			if (baseEncoding.decoded.encoding !== nextEncoding.decoded.encoding) {
				return { kind: 'invalid', reasons: ['候选编码与原件不一致'] };
			}
		}
		return { kind: 'safe' };
	}
}
