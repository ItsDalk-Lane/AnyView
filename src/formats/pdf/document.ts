/**
 * One open PDF in the high-level engine, with a history that spans two kinds
 * of edits.
 *
 * Annotation, form and page edits are engine transactions: each returns an
 * operation id the engine can reverse. Rewriting original page content goes
 * through the separate PDFium worker and produces new bytes, which no engine
 * instance can reverse. Such an edit therefore opens the rewritten file as a
 * new "epoch" while the previous instance stays open, exactly as it was. An
 * undo steps back to that instance, so engine edits made before or after a
 * content rewrite remain individually undoable.
 */
import type { Change, ChangeResult, LocalEngine, PageRef } from '@embedpdf/engine/portable';
import { AppError } from '../../core/contracts';
import { toPdfAppError } from './engine';
import type { PdfBox } from './edit-core';
import { comparePdfFidelity, type FidelityReport, type PdfIntents } from './fidelity';

export type PdfDocument = Awaited<ReturnType<LocalEngine['open']>>;

export type PdfCapabilities = {
	requiresPassword: boolean;
	/** The file is protected by a password, opened or not. */
	encrypted: boolean;
	/** The user password alone restricts editing; the owner password lifts it. */
	canUpgradeToOwner: boolean;
	signed: boolean;
	canAnnotate: boolean;
	canFillForms: boolean;
	canModifyForms: boolean;
	canAssemble: boolean;
	canCopy: boolean;
};

export type PdfPageEntry = {
	ref: PageRef;
	/** Display order; it shifts when pages move. The ref is the stable identity. */
	index: number;
	label: string | null;
	rotation: number;
	/** Unrotated size of the visible page in points. */
	width: number;
	height: number;
	/** The visible page in raw PDF page space. */
	pdfCrop: PdfBox;
};

type HistoryEntry =
	| { kind: 'engine'; epoch: number; opId: string; redo: Change }
	| { kind: 'content'; from: number; to: number };

/** Rewritten content keeps one live document instance per step; this bounds memory. */
export const MAX_PDF_EPOCHS = 8;

export class PdfDocumentSession {
	readonly engine: LocalEngine;
	private readonly epochs: PdfDocument[] = [];
	private current = 0;
	private readonly undoStack: HistoryEntry[] = [];
	private readonly redoStack: HistoryEntry[] = [];
	private revisionValue = 0;
	private closed = false;
	private password: string | undefined;
	capabilities: PdfCapabilities = {
		requiresPassword: false,
		encrypted: false,
		canUpgradeToOwner: false,
		signed: false,
		canAnnotate: false,
		canFillForms: false,
		canModifyForms: false,
		canAssemble: false,
		canCopy: false,
	};
	/** What changed since the file on disk, for the fidelity check before a write. */
	private readonly intents = new Set<string>();
	private readonly contentPagesTouched = new Set<number>();
	private readonly listeners = new Set<() => void>();

	private constructor(engine: LocalEngine, doc: PdfDocument, password: string | undefined) {
		this.engine = engine;
		this.password = password;
		this.epochs.push(doc);
	}

	static async open(engine: LocalEngine, bytes: Uint8Array, password?: string): Promise<PdfDocumentSession> {
		let doc: PdfDocument;
		try {
			doc = await engine.open({ kind: 'bytes', bytes: bytes.slice(0) }, password === undefined ? {} : { password });
		} catch (error) {
			throw toPdfAppError(error, 'PDF 引擎无法打开文件');
		}
		const session = new PdfDocumentSession(engine, doc, password);
		await session.prepare(doc);
		await session.refreshCapabilities();
		return session;
	}

	/**
	 * Appearances the engine writes (annotation and form text) embed the local
	 * Chinese font; as a subset a filled form adds kilobytes, whole it adds the
	 * entire font.
	 */
	private async prepare(doc: PdfDocument): Promise<void> {
		await doc.fonts.setEmbeddingPolicy('subset').catch(() => undefined);
	}

	/** The password is held only for this session, to unlock rewritten copies. */
	async unlock(password: string): Promise<boolean> {
		try {
			await this.doc().security.unlock({ password });
		} catch (error) {
			// A wrong password leaves the document locked; anything else is a real failure.
			if (this.doc().security.state.encryption.requiresPassword === true) {
				this.doc().security.markPasswordRejected();
				return false;
			}
			throw toPdfAppError(error, '无法解锁 PDF');
		}
		this.password = password;
		await this.refreshCapabilities();
		return true;
	}

	forgetPassword(): void {
		this.password = undefined;
	}

	/**
	 * The secret that opened this file, held in memory for this session only.
	 * It is used to read an encrypted candidate back; it is never stored.
	 */
	openingSecret(): string | undefined {
		return this.password;
	}

	private async refreshCapabilities(): Promise<void> {
		const security = this.doc().security;
		const encryption = security.state.encryption.state;
		let signed = false;
		if (security.state.encryption.requiresPassword !== true) {
			const snapshot = await this.doc().signatures.list().catch(() => null);
			signed = (snapshot?.signatures.length ?? 0) > 0;
		}
		this.capabilities = {
			requiresPassword: security.state.encryption.requiresPassword === true,
			encrypted: encryption === 'encrypted' || encryption === 'unsupported',
			canUpgradeToOwner: security.state.permissions.canUpgradeToOwner,
			signed,
			canAnnotate: security.allows('doc.annotate.modify'),
			canFillForms: security.allows('doc.forms.fill'),
			canModifyForms: security.allows('doc.forms.modify'),
			canAssemble: security.allows('doc.pages.assemble'),
			canCopy: security.allows('doc.text.copy'),
		};
	}

	doc(): PdfDocument {
		return this.epochs[this.current] as PdfDocument;
	}

	revision(): number {
		return this.revisionValue;
	}

	canUndo(): boolean {
		return this.undoStack.length > 0;
	}

	canRedo(): boolean {
		return this.redoStack.length > 0;
	}

	/** True when nothing differs from the file on disk. */
	isPristine(): boolean {
		return this.undoStack.length === 0;
	}

	/** The pages (by object number) whose original content an edit rewrote. */
	contentPages(): number[] {
		return [...this.contentPagesTouched];
	}

	/**
	 * Reads `after` back with the high-level engine and compares it with
	 * `before`: whatever the intents do not cover must be unchanged. Neither
	 * file is modified; the session's secret opens an encrypted candidate.
	 */
	compare(before: Uint8Array, after: Uint8Array, intents: PdfIntents, contentPages: readonly number[]): Promise<FidelityReport> {
		this.assertOpen();
		return comparePdfFidelity(this.engine, before, after, intents, new Set(contentPages), this.password);
	}

	intent(): string[] {
		return [...this.intents];
	}

	subscribe(listener: () => void): () => void {
		this.listeners.add(listener);
		return () => this.listeners.delete(listener);
	}

	private changed(intent: string | null): void {
		if (intent) this.intents.add(intent);
		if (this.undoStack.length === 0) {
			this.intents.clear();
			this.contentPagesTouched.clear();
		}
		this.revisionValue++;
		for (const listener of this.listeners) listener();
	}

	async pages(): Promise<PdfPageEntry[]> {
		this.assertOpen();
		let pages: Awaited<ReturnType<PdfDocument['pages']['list']>>['pages'];
		try {
			({ pages } = await this.doc().pages.list());
		} catch (error) {
			throw toPdfAppError(error, '无法读取页面');
		}
		return pages.map((page) => ({
			ref: page.ref,
			index: page.index,
			label: page.label,
			rotation: page.rotation,
			width: page.size.width,
			height: page.size.height,
			pdfCrop: {
				left: page.pdfCropBox.left,
				bottom: page.pdfCropBox.bottom,
				right: page.pdfCropBox.right,
				top: page.pdfCropBox.top,
			},
		}));
	}

	/** Runs one engine transaction on the current document and records it for undo. */
	async apply(change: Change, intent: string): Promise<ChangeResult> {
		this.assertOpen();
		let result: ChangeResult;
		try {
			result = await this.doc().apply(change);
		} catch (error) {
			throw toPdfAppError(error, 'PDF 操作被拒绝');
		}
		if (result.meta.undoable) this.undoStack.push({ kind: 'engine', epoch: this.current, opId: result.meta.opId, redo: change });
		this.dropFuture();
		this.changed(intent);
		return result;
	}

	/**
	 * Replaces the document with `after`, the result of rewriting original page
	 * content in the bytes exported at revision `baseRevision`. The current
	 * instance stays open for undo. `page` is the rewritten page's object
	 * number, remembered so a later save knows where text may differ.
	 */
	async replaceContent(baseRevision: number, after: Uint8Array, page: number): Promise<void> {
		this.assertOpen();
		if (baseRevision !== this.revisionValue) {
			throw new AppError('conflict', '文档在修改原内容期间发生了变化，结果没有应用');
		}
		let doc: PdfDocument;
		try {
			doc = await this.engine.open({ kind: 'bytes', bytes: after.slice(0) });
			if (doc.security.state.encryption.requiresPassword === true && this.password !== undefined) {
				// An encrypted source keeps its encryption; the session password unlocks the copy.
				await doc.security.unlock({ password: this.password });
			}
		} catch (error) {
			throw toPdfAppError(error, '改写后的 PDF 无法重新打开');
		}
		await this.prepare(doc);
		this.epochs.push(doc);
		this.current = this.epochs.length - 1;
		this.undoStack.push({ kind: 'content', from: this.current - 1, to: this.current });
		this.contentPagesTouched.add(page);
		this.dropFuture();
		this.trimEpochs();
		this.changed('content');
	}

	async undo(): Promise<boolean> {
		this.assertOpen();
		const entry = this.undoStack.pop();
		if (!entry) return false;
		if (entry.kind === 'engine') {
			const doc = this.epochs[entry.epoch];
			if (!doc) throw new AppError('engine-unavailable', '撤销所需的文档状态已释放');
			try {
				await doc.apply({ undoOf: entry.opId });
			} catch (error) {
				this.undoStack.push(entry);
				throw toPdfAppError(error, '撤销失败');
			}
		} else {
			this.current = entry.from;
		}
		this.redoStack.push(entry);
		this.changed(null);
		return true;
	}

	async redo(): Promise<boolean> {
		this.assertOpen();
		const entry = this.redoStack.pop();
		if (!entry) return false;
		if (entry.kind === 'engine') {
			const doc = this.epochs[entry.epoch];
			if (!doc) throw new AppError('engine-unavailable', '重做所需的文档状态已释放');
			try {
				const result = await doc.apply(entry.redo);
				entry.opId = result.meta.opId;
			} catch (error) {
				this.redoStack.push(entry);
				throw toPdfAppError(error, '重做失败');
			}
		} else {
			this.current = entry.to;
		}
		this.undoStack.push(entry);
		this.changed(null);
		return true;
	}

	/** A new edit makes the redo branch unreachable; its rewritten copies are released. */
	private dropFuture(): void {
		this.redoStack.length = 0;
		while (this.epochs.length > this.current + 1) {
			const stale = this.epochs.pop();
			if (stale) void stale.close().catch(() => undefined);
		}
	}

	private trimEpochs(): void {
		while (this.epochs.length > MAX_PDF_EPOCHS) {
			const oldest = this.epochs.shift();
			if (oldest) void oldest.close().catch(() => undefined);
			this.current--;
			let cut = 0;
			while (cut < this.undoStack.length) {
				const entry = this.undoStack[cut];
				const lowest = entry?.kind === 'engine' ? entry.epoch : entry?.from ?? 0;
				if (lowest > 0) break;
				cut++;
			}
			this.undoStack.splice(0, cut);
			for (const entry of this.undoStack) {
				if (entry.kind === 'engine') entry.epoch--;
				else {
					entry.from--;
					entry.to--;
				}
			}
		}
	}

	async download(): Promise<Uint8Array> {
		this.assertOpen();
		try {
			return new Uint8Array(await this.doc().download());
		} catch (error) {
			throw toPdfAppError(error, 'PDF 导出失败');
		}
	}

	isClosed(): boolean {
		return this.closed;
	}

	private assertOpen(): void {
		if (this.closed) throw new AppError('cancelled', '这个 PDF 会话已关闭');
	}

	async close(): Promise<void> {
		if (this.closed) return;
		this.closed = true;
		this.password = undefined;
		this.listeners.clear();
		const docs = this.epochs.splice(0);
		this.current = 0;
		await Promise.all(docs.map((doc) => doc.close().catch(() => undefined)));
	}
}
