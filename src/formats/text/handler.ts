import type {
	Candidate,
	Context,
	Display,
	EditSession,
	Handler,
	Snapshot,
	Verdict,
} from '../../core/contracts';
import { AppError } from '../../core/contracts';
import { element, documentOf, clear } from '../../core/dom';
import { sha256Hex } from '../../core/bytes';
import {
	countNewlines,
	encodingLabel,
	looksBinary,
	splitLines,
	type DecodedText,
} from '../../core/text';
import { decodeOrThrow, formatSize } from '../shared/decode';
import { isCodePath } from '../../core/formats';
import { TextEditor } from './editor';

const EDIT_LIMIT_BYTES = 8 * 1024 * 1024;

function decodedHash(decoded: DecodedText): { textHash: string; newlines: number } {
	const display = decoded.text.replace(/\r\n|\r/g, '\n');
	return {
		textHash: sha256Hex(new TextEncoder().encode(display)),
		newlines: countNewlines(display),
	};
}

export class TextHandler implements Handler {
	async preview(file: Snapshot, ctx: Context, mode: 'embed' | 'preview'): Promise<Display> {
		const doc = documentOf(ctx.host);
		const wrapper = element(doc, 'div', { cls: 'anyview-text anyview-text-preview', parent: ctx.host });
		const header = element(doc, 'div', { cls: 'anyview-text-preview-header', parent: wrapper });
		const { decoded, warning } = decodeOrThrow(file.bytes, ctx.encoding);
		element(doc, 'span', {
			text: `${encodingLabel(decoded.encoding)} · ${formatSize(file.bytes.length)}`,
			cls: 'anyview-muted',
			parent: header,
		});
		if (warning) element(doc, 'p', { text: warning, cls: 'anyview-warning', parent: wrapper });
		if (looksBinary(decoded.text)) {
			element(doc, 'p', {
				text: '内容包含大量零字符，可能是二进制文件，未按文本渲染。',
				cls: 'anyview-warning',
				parent: wrapper,
			});
			return {
				resize() { /* no layout state */ },
				dispose() { clear(wrapper); },
			};
		}
		const pre = element(doc, 'pre', { cls: 'anyview-text-pre', parent: wrapper });
		pre.textContent = mode === 'embed' ? decoded.text.replace(/\r\n|\r/g, '\n') : decoded.text;
		pre.classList.add('anyview-text-pre-wrap');
		return {
			resize() { /* CSS handles wrapping */ },
			dispose() { clear(wrapper); },
		};
	}

	async edit(file: Snapshot, ctx: Context, changed: () => void): Promise<EditSession> {
		if (file.bytes.length > EDIT_LIMIT_BYTES) {
			throw new AppError(
				'resource-limit',
				`文件为 ${formatSize(file.bytes.length)}，超过 ${formatSize(EDIT_LIMIT_BYTES)} 的编辑预算，已改为只读预览`,
			);
		}
		const { decoded, warning } = decodeOrThrow(file.bytes, ctx.encoding);
		if (warning) ctx.warn(warning);
		const editor = new TextEditor({
			host: ctx.host,
			decoded,
			// What cannot be written back is not edited either: the text is shown as it is, and can be saved as a copy.
			readOnly: !decoded.canEncode,
			code: isCodePath(file.path),
			changed,
			// The setting says what plain text does; code keeps its lines as they are until the user asks for wrapping.
			wrap: isCodePath(file.path) ? false : ctx.textWrap ?? true,
			signal: ctx.signal,
		});
		return editor;
	}

	async verify(base: Snapshot, next: Candidate): Promise<Verdict> {
		let decoded: DecodedText;
		try {
			decoded = decodeOrThrow(next.bytes).decoded;
		} catch (error) {
			return {
				kind: 'invalid',
				reasons: [error instanceof Error ? error.message : '候选文件无法按文本解码'],
			};
		}
		if (looksBinary(decoded.text)) {
			return { kind: 'invalid', reasons: ['候选内容包含大量零字符'] };
		}
		const hashes = decodedHash(decoded);
		const intent = next.intent ?? [];
		const expectedHash = intent.find((item) => item.startsWith('text-sha256:'))?.slice('text-sha256:'.length);
		const expectedEndings = intent.find((item) => item.startsWith('endings:'))?.slice('endings:'.length);
		if (expectedHash && expectedHash !== hashes.textHash) {
			return { kind: 'invalid', reasons: ['候选文本与导出版本不一致'] };
		}
		if (expectedEndings !== undefined && Number(expectedEndings) !== hashes.newlines) {
			return { kind: 'invalid', reasons: ['候选文件行尾数量与编辑版本不一致'] };
		}
		if (next.writeMode === 'copy-only') {
				// A copy is held to what is read of it above — its text and its endings, as it says of them — and it must be in an
				// encoding that can be written back from then on, or it would be no way out of the encoding it came from.
				const said = next.intent?.find((item) => item.startsWith('encoding:'))?.slice('encoding:'.length);
				if (!decoded.canEncode || (said && said !== decoded.encoding)) {
					return { kind: 'invalid', reasons: ['副本的编码与它声明的不同，或仍是只能读取的编码'] };
				}
				return { kind: 'copy-only', reasons: ['当前编码只能读取，可另存 UTF-8 副本'] };
			}
		// A write over the original is in its encoding, as the file is read — one that was made out of its bytes counts, too:
		// read by signature and strict UTF-8 alone, a file in an old encoding would pass as anything.
		try {
			if (decodeOrThrow(base.bytes).decoded.encoding !== decoded.encoding) {
				return { kind: 'invalid', reasons: ['候选文件编码与原件不一致'] };
			}
		} catch {
			return { kind: 'invalid', reasons: ['原件无法按文本解码，未写入'] };
		}
		return { kind: 'safe' };
	}

	/** Used by the source view of CSV/HTML and by recovery checks. */
	split(snapshot: Snapshot) {
		const { decoded } = decodeOrThrow(snapshot.bytes);
		return splitLines(decoded.text);
	}
}
