/**
 * The PDF handler: opens a file for reading or editing and verifies a
 * candidate before it is written to the vault.
 *
 * Verification reads both files back with the high-level engine and compares
 * them. What the candidate says it changed (its parts) is what may differ;
 * everything else must be as it was. A signed original is never overwritten:
 * the editor marks its candidate as a copy, and verification says so again.
 */
import type { Candidate, Context, Display, EditSession, Handler, Snapshot, Verdict } from '../../core/contracts';
import { AppError } from '../../core/contracts';
import { pdfCandidateContext } from './candidate-context';
import { PdfDocumentSession } from './document';
import { PdfEditor } from './editor';
import { pdfEngine } from './engine';
import { comparePdfFidelity, contentPagesOf, intentsOf } from './fidelity';

/** Largest file opened for editing; reading a bigger one is refused up front. */
export const PDF_EDIT_LIMIT = 200 * 1024 * 1024;

/** The first bytes every PDF file has. */
export function isPdfBytes(bytes: Uint8Array): boolean {
	const head = new TextDecoder('latin1').decode(bytes.slice(0, 1024));
	return head.startsWith('%PDF-') || /%PDF-\d\.\d/.test(head);
}

export class PdfHandler implements Handler {
	private readonly signedFiles = new Map<string, boolean>();

	/** Whether the original carries digital signatures; read once per file hash. */
	private async isSigned(file: Snapshot): Promise<boolean> {
		const cached = this.signedFiles.get(file.hash);
		if (cached !== undefined) return cached;
		const engine = await pdfEngine();
		const session = await PdfDocumentSession.open(engine, file.bytes);
		let signed = false;
		try {
			signed = session.capabilities.signed;
		} finally {
			await session.close();
		}
		this.signedFiles.set(file.hash, signed);
		return signed;
	}

	async preview(file: Snapshot, ctx: Context, _mode: 'embed' | 'preview'): Promise<Display> {
		if (!isPdfBytes(file.bytes)) throw new AppError('format-mismatch', '这不是 PDF 文件');
		if (file.bytes.length > PDF_EDIT_LIMIT) throw new AppError('resource-limit', 'PDF 文件超过 200 MB，无法打开');
		const editor = new PdfEditor({
			bytes: file.bytes,
			path: file.path,
			host: ctx.host,
			ctx,
			changed: () => undefined,
			readOnly: true,
		});
		// A file that cannot be opened is reported the way the host expects: by the display.
		return editor;
	}

	async edit(file: Snapshot, ctx: Context, changed: () => void): Promise<EditSession> {
		if (!isPdfBytes(file.bytes)) throw new AppError('format-mismatch', '这不是 PDF 文件');
		if (file.bytes.length > PDF_EDIT_LIMIT) throw new AppError('resource-limit', 'PDF 文件超过 200 MB，无法打开');
		return new PdfEditor({ bytes: file.bytes, path: file.path, host: ctx.host, ctx, changed });
	}

	async verify(base: Snapshot, next: Candidate): Promise<Verdict> {
		if (next.bytes.length === 0) return { kind: 'invalid', reasons: ['候选文件为空'] };
		if (!isPdfBytes(next.bytes)) return { kind: 'invalid', reasons: ['候选文件不是 PDF'] };
		const engine = await pdfEngine();
		let signed = false;
		try {
			signed = await this.isSigned(base);
		} catch {
			// An original that cannot be opened (locked, damaged) is compared as bytes only.
		}
		// The secret travels beside the candidate in memory, never inside it.
		const secret = pdfCandidateContext(next)?.secret;
		let report;
		try {
			report = await comparePdfFidelity(engine, base.bytes, next.bytes, intentsOf(next.changedParts), contentPagesOf(next.changedParts), secret);
		} catch (error) {
			return {
				kind: 'invalid',
				reasons: [`候选文件无法重新打开比对：${error instanceof Error ? error.message : String(error)}`],
			};
		}
		if (report.problems.length > 0) return { kind: 'invalid', reasons: report.problems.slice(0, 6) };
		if (signed) {
			// A signature covers the whole file; any write invalidates it.
			return { kind: 'copy-only', reasons: ['原件含数字签名，覆盖保存会使签名失效；只能另存副本'] };
		}
		if (report.changed.length === 0) return { kind: 'invalid', reasons: ['候选文件与原件没有可辨认的差别'] };
		return { kind: 'safe' };
	}
}
