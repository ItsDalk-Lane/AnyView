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
import { decodeOrThrow } from '../shared/decode';
import { TextHandler } from '../text/handler';
import { HtmlEditor } from './editor';
import { HtmlPreview } from './preview';

const MAX_HTML_BYTES = 16 * 1024 * 1024;

/**
 * HTML source is always kept byte-faithful; the preview is a static, sandboxed
 * derivation of it — no script of the page runs — and cannot write back.
 * Verification checks the source text, not the DOM.
 */
export class HtmlHandler implements Handler {
	private readonly textVerifier = new TextHandler();

	async preview(file: Snapshot, ctx: Context, _mode: 'embed' | 'preview'): Promise<Display> {
		const { decoded } = decodeOrThrow(file.bytes, ctx.encoding);
		const wrapper = element(documentOf(ctx.host), 'div', { cls: 'anyview-html', parent: ctx.host });
		const preview = new HtmlPreview(wrapper, {
			ctx,
			basePath: file.path,
			mobile: ctx.resourceHost?.mobile ?? false,
		});
		await preview.update(decoded.text);
		return {
			resize() { preview.resize(); },
			dispose() {
				preview.dispose();
				clear(wrapper);
			},
		};
	}

	async edit(file: Snapshot, ctx: Context, changed: () => void): Promise<EditSession> {
		if (file.bytes.length > MAX_HTML_BYTES) {
			throw new AppError('resource-limit', 'HTML 文件超过 16 MiB 编辑预算，请先拆分或使用只读预览');
		}
		const { decoded, warning } = decodeOrThrow(file.bytes, ctx.encoding);
		if (warning) ctx.warn(warning);
		return new HtmlEditor({
			host: ctx.host,
			decoded,
			ctx,
			changed,
			basePath: file.path,
			mobile: ctx.resourceHost?.mobile ?? false,
		});
	}

	async verify(base: Snapshot, next: Candidate): Promise<Verdict> {
		return this.textVerifier.verify(base, next);
	}
}
