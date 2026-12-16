import { AppError, type Context } from '../../core/contracts';
import { element, documentOf, clear, setText } from '../../core/dom';
import { finalizeCss, sanitizeStylesheet } from './css';
import { ResourceLoader } from './resource';
import { sanitizeHtml, type SafeDocument } from './sanitizer';
import { SandboxPage } from './page';

export type PreviewOptions = {
	ctx: Context;
	basePath: string;
	mobile: boolean;
	onStatus?: (message: string, tone: 'muted' | 'warning' | 'error' | 'success') => void;
};

type Prepared = {
	loader: ResourceLoader;
	page: SandboxPage;
};

/**
 * What the preview says of a page's scripts. The community edition never runs
 * them, so a page that has some is told so instead of being left to look broken.
 */
export function scriptNotice(safe: Pick<SafeDocument, 'scripts' | 'handlers'>): string | null {
	const parts: string[] = [];
	if (safe.scripts.length > 0) parts.push(`${safe.scripts.length} 段内联脚本`);
	if (safe.handlers.length > 0) parts.push(`${safe.handlers.length} 个事件处理属性`);
	if (parts.length === 0) return null;
	return `页面含${parts.join('、')}，社区版不执行脚本`;
}

/**
 * Owns one HTML preview generation: the sanitized tree, its prepared resources
 * and the sandbox page that shows them. The preview is static: no script of the
 * page is run, inline or external, and no event handler of it is kept. Every
 * update replaces the whole display, so nothing of an older page outlives it.
 */
export class HtmlPreview {
	private readonly wrapper: HTMLElement;
	private readonly statusEl: HTMLElement;
	private readonly diagnosticsEl: HTMLElement;
	private readonly frameHost: HTMLElement;
	private generation = 0;
	private prepared: Prepared | null = null;
	private disposed = false;

	constructor(private readonly host: HTMLElement, private readonly options: PreviewOptions) {
		const doc = documentOf(host);
		this.wrapper = element(doc, 'div', { cls: 'anyview-html-preview', parent: host });
		this.statusEl = element(doc, 'div', { cls: 'anyview-status', parent: this.wrapper });
		this.statusEl.setAttribute('aria-live', 'polite');
		this.frameHost = element(doc, 'div', { cls: 'anyview-html-frame-host', parent: this.wrapper });
		this.diagnosticsEl = element(doc, 'pre', {
			cls: 'anyview-html-diagnostics anyview-hidden',
			parent: this.wrapper,
		});
		this.status('准备预览', 'muted');
	}

	private status(message: string, tone: 'muted' | 'warning' | 'error' | 'success'): void {
		setText(this.statusEl, message);
		if (tone === 'muted') this.statusEl.removeAttribute('data-tone');
		else this.statusEl.setAttribute('data-tone', tone);
		this.options.onStatus?.(message, tone);
	}

	async update(source: string): Promise<void> {
		if (this.disposed) return;
		const generation = ++this.generation;
		this.disposeGeneration();
		clear(this.frameHost);
		clear(this.diagnosticsEl);
		this.status('正在准备页面…', 'muted');
		const ctx = this.options.ctx;
		const resourceHost = ctx.resourceHost;
		const loader = new ResourceLoader({
			allowRemote: resourceHost?.allowRemote ?? false,
			readLocal: resourceHost?.readLocal ?? (async () => null),
			mobile: this.options.mobile,
			signal: ctx.signal,
		});
		let safe: SafeDocument;
		try {
			safe = sanitizeHtml(source, this.options.basePath, loader);
		} catch (error) {
			this.status(error instanceof Error ? error.message : 'HTML 无法解析', 'error');
			loader.dispose();
			return;
		}
		const preparedStyles: string[] = [];
		for (const style of safe.styles) {
			try {
				if (style.kind === 'link' && style.spec) {
					const loaded = await loader.loadText(style.spec, style.basePath, 'style');
					preparedStyles.push(
						await sanitizeStylesheet(loaded.text, loaded.basePath, loader, style.origin),
					);
				} else {
					preparedStyles.push(
						await sanitizeStylesheet(style.css ?? '', style.basePath, loader, style.origin),
					);
				}
			} catch (error) {
				safe.warnings.push(error instanceof Error ? error.message : '样式表未加载');
			}
		}
		if (generation !== this.generation) {
			loader.dispose();
			return;
		}
		await loader.loadAll();
		if (generation !== this.generation) {
			loader.dispose();
			return;
		}
		const css = preparedStyles.map((item) => finalizeCss(item, loader));
		const page = new SandboxPage(this.frameHost);
		try {
			await page.mount();
		} catch (error) {
			page.dispose();
			loader.dispose();
			this.status(error instanceof Error ? error.message : '无法创建沙箱页面', 'error');
			return;
		}
		// A newer update that began while this page was loading owns the display now.
		if (generation !== this.generation) {
			page.dispose();
			loader.dispose();
			return;
		}
		this.prepared = { loader, page };
		page.render(safe.nodes, css, (key) => loader.url(key));
		this.reportWarnings(safe, loader);
		const notice = scriptNotice(safe);
		if (notice) this.status(`页面已显示；${notice}`, 'warning');
		else this.status('页面已显示', 'success');
	}

	private reportWarnings(safe: SafeDocument, loader: ResourceLoader): void {
		const lines: string[] = [];
		if (safe.warnings.length > 0) lines.push(...safe.warnings.slice(0, 6));
		const failures = [...loader.failures.values()];
		if (failures.length > 0) {
			const categories = new Set(failures.map((failure) => failure.category === 'not-found' ? '缺失' : failure.reason));
			lines.push(`部分资源未加载（${failures.length} 项）：${[...categories].slice(0, 4).join('；')}`);
		}
		if (lines.length > 0) this.writeDiagnostics(lines);
	}

	private writeDiagnostics(lines: readonly string[]): void {
		if (lines.length === 0) {
			this.diagnosticsEl.classList.add('anyview-hidden');
			return;
		}
		this.diagnosticsEl.classList.remove('anyview-hidden');
		clear(this.diagnosticsEl);
		this.diagnosticsEl.textContent = lines.join('\n');
	}

	private disposeGeneration(): void {
		this.prepared?.page.dispose();
		this.prepared?.loader.dispose();
		this.prepared = null;
	}

	dispose(): void {
		if (this.disposed) return;
		this.disposed = true;
		this.generation++;
		this.disposeGeneration();
		clear(this.wrapper);
	}

	resize(): void {
		// The iframe fills its host through CSS.
	}
}

export function previewErrorText(error: unknown): string {
	if (error instanceof AppError) return error.message;
	return error instanceof Error ? error.message : String(error);
}
