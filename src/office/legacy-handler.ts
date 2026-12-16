/**
 * Legacy full-edition Office handler used only by the old development tests.
 * The community build never imports this module.
 */
import type {
	Candidate,
	Context,
	Display,
	EditSession,
	Handler,
	Snapshot,
	Verdict,
} from '../core/contracts';
import { AppError } from '../core/contracts';
import { OfficeEditor } from './editor';
import {
	compareOoxml,
	inspectOoxml,
	MOBILE_LIMITS,
	DEFAULT_LIMITS,
	sameOfficeDraft,
	unexplainedChanges,
	type OoxmlInfo,
	type OfficeKind,
} from './validate';

const SUPPORTED: Record<string, { kind: OfficeKind; label: string }> = {
	docx: { kind: 'docx', label: 'Word' },
	xlsx: { kind: 'xlsx', label: 'Excel' },
	pptx: { kind: 'pptx', label: 'PowerPoint' },
};

/** Shared Office handler: container checks are format-neutral. */
export class OfficeHandler implements Handler {
	private readonly infos = new Map<string, OoxmlInfo>();

	constructor(private readonly kind: OfficeKind) {}

	private async inspect(bytes: Uint8Array, mobile: boolean): Promise<OoxmlInfo> {
		return inspectOoxml(bytes, this.kind, mobile ? MOBILE_LIMITS : DEFAULT_LIMITS);
	}

	private async baseInfo(base: Snapshot): Promise<OoxmlInfo> {
		const cached = this.infos.get(base.hash);
		if (cached) return cached;
		const info = await this.inspect(base.bytes, false);
		this.infos.set(base.hash, info);
		return info;
	}

	async preview(file: Snapshot, ctx: Context): Promise<Display> {
		const info = await this.inspect(file.bytes, ctx.resourceHost?.mobile ?? false);
		if (info.encrypted) throw new AppError('encrypted', '文件已加密，暂不支持打开');
		if (info.macro) throw new AppError('unsupported', '宏格式默认不打开，以避免执行宏或丢失代码');
		this.infos.set(file.hash, info);
		return new OfficeEditor({
			kind: this.kind,
			bytes: file.bytes,
			host: ctx.host,
			ctx,
			changed: () => undefined,
			readOnly: true,
		});
	}

	async edit(file: Snapshot, ctx: Context, changed: () => void): Promise<EditSession> {
		const info = await this.inspect(file.bytes, ctx.resourceHost?.mobile ?? false);
		if (info.encrypted) throw new AppError('encrypted', '文件已加密，暂不支持编辑');
		if (info.macro) {
			throw new AppError('unsupported', '宏格式默认不编辑：保存可能丢失宏或触发外部代码');
		}
		if (info.signed) ctx.warn('原件含签名，普通保存可能使签名失效；将只允许另存副本');
		this.infos.set(file.hash, info);
		return new OfficeEditor({
			kind: this.kind,
			bytes: file.bytes,
			host: ctx.host,
			ctx,
			changed,
		});
	}

	async verify(base: Snapshot, next: Candidate): Promise<Verdict> {
		if (next.bytes.length === 0) return { kind: 'invalid', reasons: ['候选文件为空'] };
		const baseInfo = await this.baseInfo(base);
		if (baseInfo.signed) {
			return { kind: 'copy-only', reasons: ['原件含签名，覆盖保存可能使其失效'] };
		}
		let nextInfo: OoxmlInfo;
		try {
			nextInfo = await inspectOoxml(next.bytes, this.kind);
		} catch (error) {
			return {
				kind: 'invalid',
				reasons: [error instanceof Error ? error.message : '候选文件无法重新打开'],
			};
		}
		if (nextInfo.encrypted || nextInfo.macro) {
			return { kind: 'invalid', reasons: ['候选文件变成加密或宏格式'] };
		}
		const comparison = compareOoxml(baseInfo, nextInfo);
		if (comparison.problems.length > 0) {
			return { kind: 'invalid', reasons: comparison.problems };
		}
		if (comparison.unknownChanged.length > 0) {
			return {
				kind: 'copy-only',
				reasons: [
					`候选改动了无法确认的部件：${comparison.unknownChanged.slice(0, 5).join('、')}`,
				],
			};
		}
		// The declaration is held to what differs: a change it does not explain is refused, and the part is named.
		const unexplained = unexplainedChanges(baseInfo, nextInfo, next.changedParts);
		if (unexplained.length > 0) return { kind: 'invalid', reasons: unexplained };
		return { kind: 'safe' };
	}

	/** One draft exported twice differs in when the engine says the package was last modified, and in nothing else. */
	async sameDraft(first: Uint8Array, second: Uint8Array): Promise<boolean> {
		return sameOfficeDraft(first, second, this.kind);
	}
}

export function officeHandlerFor(format: string): OfficeHandler | null {
	const entry = SUPPORTED[format];
	return entry ? new OfficeHandler(entry.kind) : null;
}
