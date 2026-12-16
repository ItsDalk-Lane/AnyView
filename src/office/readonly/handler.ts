/**
 * Community-edition Office handler. Only DOCX, XLSX and PPTX previews are
 * exposed; editing and writing are refused by design.
 */
import type {
	Candidate,
	Context,
	Display,
	EditSession,
	Format,
	Handler,
	Snapshot,
	Verdict,
} from '../../core/contracts';
import { AppError } from '../../core/contracts';
import { renderDocx } from './docx';
import { renderPptx } from './pptx';
import { renderXlsx } from './xlsx';

export type ReadOnlyOfficeKind = Extract<Format, 'docx' | 'xlsx' | 'pptx'>;

const LABELS: Record<ReadOnlyOfficeKind, string> = {
	docx: 'Word 文档',
	xlsx: 'Excel 工作簿',
	pptx: 'PowerPoint 演示',
};

export class ReadOnlyOfficeHandler implements Handler {
	constructor(readonly kind: ReadOnlyOfficeKind) {}

	async preview(file: Snapshot, ctx: Context): Promise<Display> {
		switch (this.kind) {
			case 'docx':
				return renderDocx(file, ctx);
			case 'xlsx':
				return renderXlsx(file, ctx);
			case 'pptx':
				return renderPptx(file, ctx);
		}
	}

	async edit(_file: Snapshot, _ctx: Context, _changed: () => void): Promise<EditSession> {
		throw new AppError('unsupported', `${LABELS[this.kind]}在社区版中仅支持只读预览，不能编辑或保存`);
	}

	async verify(_base: Snapshot, _next: Candidate): Promise<Verdict> {
		return { kind: 'invalid', reasons: ['社区版中 Office 文档为只读预览，不接受写入候选'] };
	}
}
