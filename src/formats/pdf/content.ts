/**
 * Editing the original content of a page: the text and pictures the file
 * itself draws, as opposed to annotations and form fields laid over it.
 *
 * Entering the mode locks the current version: pending input is committed,
 * the file is exported as a baseline, and a copy of it goes to the separate
 * low-level worker, which alone may touch page objects. Each object is
 * addressed by its position in that baseline together with a snapshot of what
 * it was, so an object that changed underneath is refused, never overwritten.
 *
 * A rewrite never reaches the open document directly. The worker's result is
 * first read back with the high-level engine and compared with the baseline:
 * only the chosen page's text may differ. Anything else that is not as it was
 * makes the result be dropped, and the document stays on the baseline.
 *
 * A scanned page is a picture: it has no text objects to change, and nothing
 * here recognises text in pictures.
 */
import type { PageRef } from '@embedpdf/engine/portable';
import { AppError } from '../../core/contracts';
import { clear, documentOf, element, setText } from '../../core/dom';
import type { PdfContentBackend } from './content-editor';
import { pagePointToPdfPoint, pdfBoxToPageRect, type PageRect } from './coordinates';
import type {
	PdfBox,
	PdfColor,
	PdfEditOp,
	PdfObjectExpect,
	PdfObjectInfo,
	PdfPageInfo,
	Raster,
} from './edit-core';
import type { PagePoint } from './types';
import type { PdfViewer, ToolHandlers } from './viewer';

const KIND_LABELS: Record<string, string> = {
	text: '文字',
	image: '图片',
	path: '矢量图形',
	shading: '渐变',
	form: '嵌入内容',
	unknown: '其他对象',
};
/** The longest side accepted from an image file, in pixels. */
const MAX_SOURCE_SIDE = 16384;
/** Images are decoded into at most this many pixels on a side. */
const MAX_RASTER_SIDE = 4096;
const MIN_BOX = 4;

type Selection = { pageIndex: number; index: number };
type Mode = 'select' | 'insert-text' | 'insert-image';

export type ContentLayerOptions = {
	backend: PdfContentBackend;
	/** Commits what the user is still typing and resolves when the document is at rest. */
	prepare(): Promise<void>;
};

export type ContentLayer = {
	dispose(): void;
};

function messageOf(error: unknown): string {
	return error instanceof Error ? error.message : String(error);
}

function expectOf(object: PdfObjectInfo): PdfObjectExpect {
	return {
		kind: object.kind,
		bounds: object.bounds,
		matrix: object.matrix,
		text: object.text,
		font: object.font,
		fontSize: object.fontSize,
	};
}

function hexOf(color: PdfColor): string {
	return `#${color.slice(0, 3).map((channel) => Math.round(channel * 255).toString(16).padStart(2, '0')).join('')}`;
}

function rgbOf(hex: string): PdfColor | null {
	const digits = hex.trim().replace(/^#/, '');
	if (digits.length !== 6 || /[^0-9a-f]/i.test(digits)) return null;
	const value = Number.parseInt(digits, 16);
	return [((value >> 16) & 255) / 255, ((value >> 8) & 255) / 255, (value & 255) / 255, 1];
}

export function installContent(viewer: PdfViewer, options: ContentLayerOptions): ContentLayer {
	const doc = documentOf(viewer.root);
	const signal = viewer.options.signal;
	const session = viewer.session;
	/** The exported file the objects were read from, and the revision it was taken at. */
	let baseline: { revision: number; bytes: Uint8Array } | null = null;
	const inspections = new Map<number, Promise<PdfPageInfo>>();
	let selected: Selection | null = null;
	/** Objects under the last click, when more than one claims the spot. */
	let candidates: Selection[] = [];
	let mode: Mode = 'select';
	let busy = false;
	let shownPage = -1;
	let imageGesture: { pageIndex: number; ref: PageRef; start: PagePoint; shape: HTMLElement | null } | null = null;

	const active = (): boolean => viewer.tool === 'content' && baseline !== null;
	const editable = (object: PdfObjectInfo): boolean => (object.kind === 'text' || object.kind === 'image') && !object.clipped;
	const pageBoxOf = (object: PdfObjectInfo, pageIndex: number): PageRect | null => {
		const entry = viewer.pages[pageIndex];
		return entry ? pdfBoxToPageRect(object.bounds, entry.pdfCrop) : null;
	};

	// ---- baseline and inspection ---------------------------------------------------

	/** Exports the baseline and reads the page on screen; the tool is left if that fails. */
	async function enter(): Promise<void> {
		if (busy) return;
		busy = true;
		viewer.setStatus('正在提交未完成的输入并导出基线…', 'busy');
		try {
			await options.prepare();
			const revision = session.revision();
			const bytes = await session.download();
			baseline = { revision, bytes };
			inspections.clear();
			selected = null;
			candidates = [];
			mode = 'select';
			renderToolbar();
			await showPage(viewer.currentPage);
			await viewer.rebuildPanel();
			viewer.setStatus('已锁定当前版本。点击对象可选中，拖动可移动。', 'muted');
		} catch (error) {
			baseline = null;
			viewer.setStatus(`无法进入原内容编辑：${messageOf(error)}`, 'error');
			viewer.setTool('select');
		} finally {
			busy = false;
		}
	}

	function leave(): void {
		baseline = null;
		inspections.clear();
		selected = null;
		candidates = [];
		mode = 'select';
		shownPage = -1;
		imageGesture = null;
		for (const view of viewer.pageViews()) clear(view.layers.objects);
		clear(viewer.toolbar);
	}

	function inspectPage(pageIndex: number): Promise<PdfPageInfo> {
		const cached = inspections.get(pageIndex);
		if (cached) return cached;
		const work = (async () => {
			if (!baseline) throw new AppError('conflict', '尚未导出基线');
			return options.backend.inspect(baseline.bytes, pageIndex);
		})().catch((error: unknown) => {
			inspections.delete(pageIndex);
			throw error;
		});
		inspections.set(pageIndex, work);
		return work;
	}

	// ---- drawing the objects -------------------------------------------------------

	async function showPage(pageIndex: number): Promise<void> {
		for (const view of viewer.pageViews()) clear(view.layers.objects);
		shownPage = pageIndex;
		const entry = viewer.pages[pageIndex];
		if (!baseline || !entry) return;
		const info = await inspectPage(pageIndex).catch((error: unknown) => {
			viewer.setStatus(`无法读取第 ${pageIndex + 1} 页的对象：${messageOf(error)}`, 'error');
			return null;
		});
		if (!info || !active() || shownPage !== pageIndex) return;
		const view = viewer.view(entry.ref);
		if (!view) return;
		for (const object of info.objects) {
			const rect = pdfBoxToPageRect(object.bounds, entry.pdfCrop);
			if (rect.width < 1 || rect.height < 1) continue;
			const css = viewer.boxToCss(entry.ref, rect);
			if (!css) continue;
			const box = element(doc, 'div', {
				cls: [
					'anyview-pdf-object',
					`is-${object.kind}`,
					object.clipped ? 'is-clipped' : '',
					object.transparent ? 'is-transparent' : '',
				].filter(Boolean).join(' '),
				attr: { 'data-interactive': '', 'data-object': object.index, 'data-kind': object.kind },
				parent: view.layers.objects,
			});
			viewer.place(box, css);
			if (selected?.pageIndex === pageIndex && selected.index === object.index) box.classList.add('is-selected');
			box.addEventListener('pointerdown', (event) => {
				if (event.button !== 0) return;
				event.stopPropagation();
				// The drag starts at once, so the pointer's next move is already tracked.
				if (editable(object)) void dragObject(pageIndex, object, event);
				const point = viewer.pagePointFromClient(entry.ref, event.clientX, event.clientY);
				if (point) void pick(pageIndex, point, object);
			}, { signal });
		}
		renderToolbar();
	}

	/** Selects what was clicked; overlapping objects become a list to choose from. */
	async function pick(pageIndex: number, point: PagePoint, clicked: PdfObjectInfo): Promise<void> {
		const info = await inspectPage(pageIndex).catch(() => null);
		if (!info) return;
		const here = info.objects.filter((object) => {
			const rect = pageBoxOf(object, pageIndex);
			return !!rect && rect.width >= 1 && rect.height >= 1
				&& point.x >= rect.x - 1 && point.x <= rect.x + rect.width + 1
				&& point.y >= rect.y - 1 && point.y <= rect.y + rect.height + 1;
		});
		candidates = here.length > 1 ? here.map((object) => ({ pageIndex, index: object.index })) : [];
		// The topmost object, last in drawing order, is taken first.
		const topmost = here[here.length - 1] ?? clicked;
		select({ pageIndex, index: topmost.index });
	}

	function select(next: Selection | null): void {
		selected = next;
		for (const box of Array.from(viewer.root.querySelectorAll<HTMLElement>('.anyview-pdf-object'))) {
			const page = Number(box.closest('[data-page-index]')?.getAttribute('data-page-index'));
			box.classList.toggle('is-selected', !!next && page === next.pageIndex && box.dataset.object === String(next.index));
		}
		void viewer.rebuildPanel();
	}

	/** Moves an object with the pointer: one rewrite, written back on release. */
	async function dragObject(pageIndex: number, object: PdfObjectInfo, startEvent: PointerEvent): Promise<void> {
		const entry = viewer.pages[pageIndex];
		const ref = entry?.ref;
		const startPage = ref ? viewer.pagePointFromClient(ref, startEvent.clientX, startEvent.clientY) : null;
		const box = viewer.root.querySelector<HTMLElement>(`[data-page-index="${pageIndex}"] [data-object="${object.index}"]`);
		if (!entry || !ref || !startPage || !box) return;
		const startPdf = pagePointToPdfPoint(startPage, entry.pdfCrop);
		const startCss = viewer.pointToCss(ref, startPage);
		const origin = { left: box.offsetLeft, top: box.offsetTop };
		let delta = { x: 0, y: 0 };
		const onMove = (event: PointerEvent): void => {
			const pagePoint = viewer.pagePointFromClient(ref, event.clientX, event.clientY);
			if (!pagePoint) return;
			const pdf = pagePointToPdfPoint(pagePoint, entry.pdfCrop);
			delta = { x: pdf.x - startPdf.x, y: pdf.y - startPdf.y };
			const css = viewer.pointToCss(ref, pagePoint);
			if (css && startCss) {
				box.style.left = `${origin.left + css.x - startCss.x}px`;
				box.style.top = `${origin.top + css.y - startCss.y}px`;
			}
		};
		const onUp = (): void => {
			doc.removeEventListener('pointermove', onMove);
			if (Math.abs(delta.x) < 0.3 && Math.abs(delta.y) < 0.3) return;
			void commit('移动对象', pageIndex, [{ kind: 'move-object', object: object.index, expect: expectOf(object), dx: delta.x, dy: delta.y }]);
		};
		doc.addEventListener('pointermove', onMove, { signal });
		doc.addEventListener('pointerup', onUp, { once: true, signal });
	}

	// ---- committing a rewrite ------------------------------------------------------

	/**
	 * Runs one rewrite on the baseline in the low-level worker, reads the
	 * result back with the high-level engine, and only then swaps it in.
	 */
	async function commit(label: string, pageIndex: number, ops: readonly PdfEditOp[]): Promise<boolean> {
		const locked = baseline;
		if (!locked || busy) return false;
		busy = true;
		viewer.setStatus(`${label}中…`, 'busy');
		try {
			const info = await inspectPage(pageIndex);
			if (session.revision() !== locked.revision) {
				throw new AppError('conflict', '文档在修改原内容期间发生了变化，本次没有写入；请重新进入');
			}
			const pageNumber = viewer.pages[pageIndex]?.ref.objectNumber ?? -1;
			const result = await options.backend.apply(locked.bytes, pageIndex, info, ops);
			// Only the chosen page's text may differ; anything else drops the result.
			const report = await session.compare(
				locked.bytes,
				result.bytes,
				{ annotate: false, forms: false, pages: false, content: true },
				[pageNumber],
			);
			if (report.problems.length > 0) {
				throw new AppError('verify-failed', `改写结果没有通过复核，已放弃并保持原样：${report.problems.join('；')}`);
			}
			await session.replaceContent(locked.revision, result.bytes, pageNumber);
			viewer.options.changed('content');
			baseline = { revision: session.revision(), bytes: result.bytes };
			inspections.clear();
			await showPage(pageIndex);
			viewer.setStatus(`${label}完成`, 'success');
			return true;
		} catch (error) {
			if (error instanceof AppError && error.code === 'conflict') {
				// The baseline no longer describes the document: leave rather than guess.
				leave();
				viewer.setTool('select');
			}
			if (!(error instanceof AppError && error.code === 'cancelled')) {
				viewer.setStatus(`${label}没有写入：${messageOf(error)}`, 'error');
			}
			return false;
		} finally {
			busy = false;
			void viewer.rebuildPanel();
		}
	}

	// ---- text ----------------------------------------------------------------------

	async function replaceText(pageIndex: number, object: PdfObjectInfo): Promise<void> {
		const answer = await viewer.services.ask({
			title: '修改文字',
			message: `原文字：${object.text ?? ''} · 字体：${object.font ?? '未知'} · 字号：${object.fontSize === null ? '未知' : object.fontSize}`,
			fields: [{ name: 'text', label: '新文字', type: 'text', value: object.text ?? '' }],
		});
		const text = answer?.text;
		if (typeof text !== 'string' || !text.trim() || text === object.text) return;
		await commit('修改文字', pageIndex, [{ kind: 'replace-text', object: object.index, expect: expectOf(object), text }]);
	}

	async function setTextSize(pageIndex: number, object: PdfObjectInfo): Promise<void> {
		const answer = await viewer.services.ask({
			title: '修改字号',
			fields: [{ name: 'size', label: '字号（磅）', type: 'number', value: object.fontSize ?? 12, min: 4, max: 200, step: 0.5 }],
		});
		const size = Number(answer?.size);
		if (!answer || !Number.isFinite(size) || size < 4 || size > 200 || size === object.fontSize) return;
		await commit('修改字号', pageIndex, [{ kind: 'set-text-size', object: object.index, expect: expectOf(object), fontSize: size }]);
	}

	async function setTextColor(pageIndex: number, object: PdfObjectInfo): Promise<void> {
		const answer = await viewer.services.ask({
			title: '修改文字颜色',
			fields: [{ name: 'color', label: '颜色', type: 'color', value: object.fill ? hexOf(object.fill) : '#000000' }],
		});
		if (!answer) return;
		const color = rgbOf(String(answer.color));
		if (!color || (object.fill && color.slice(0, 3).every((channel, i) => Math.abs(channel - object.fill![i]!) < 0.01))) return;
		await commit('修改文字颜色', pageIndex, [{ kind: 'set-color', object: object.index, expect: expectOf(object), color: [color[0], color[1], color[2]] }]);
	}

	/**
	 * Several objects on one line, changed together. The worker measures the
	 * real glyphs and refuses a line that would run into its neighbours or
	 * off the page.
	 */
	async function rewriteLine(pageIndex: number, objects: PdfObjectInfo[]): Promise<void> {
		const entry = viewer.pages[pageIndex];
		if (!entry) return;
		if (objects.length < 2) {
			const only = objects[0];
			if (only) await replaceText(pageIndex, only);
			return;
		}
		const widths = objects.map((object) => Math.round(object.bounds.right - object.bounds.left));
		const answer = await viewer.services.ask({
			title: '整行重排',
			message: `这一行由 ${objects.length} 个文字对象组成，将一并改写。当前宽度约 ${widths.join(' + ')} 磅，页宽 ${Math.round(entry.width)} 磅。实际以引擎测量的字形宽度为准，挤出页面或压到相邻内容会被拒绝。`,
			fields: objects.map((object, i) => ({ name: `t${i}`, label: `第 ${i + 1} 段`, type: 'text' as const, value: object.text ?? '' })),
		});
		if (!answer) return;
		const ops: PdfEditOp[] = [];
		objects.forEach((object, i) => {
			const text = answer[`t${i}`];
			if (typeof text === 'string' && text.trim() && text !== object.text) {
				ops.push({ kind: 'replace-text', object: object.index, expect: expectOf(object), text });
			}
		});
		if (ops.length > 0) await commit('整行重排', pageIndex, ops);
	}

	async function insertText(pageIndex: number, point: PagePoint): Promise<void> {
		const entry = viewer.pages[pageIndex];
		if (!entry) return;
		const answer = await viewer.services.ask({
			title: '插入文字',
			message: '新文字从点击的位置开始，使用随插件提供的中文开源字体。',
			fields: [
				{ name: 'text', label: '文字', type: 'text', value: '' },
				{ name: 'size', label: '字号（磅）', type: 'number', value: 12, min: 4, max: 200, step: 0.5 },
				{ name: 'color', label: '颜色', type: 'color', value: '#000000' },
			],
		});
		const text = answer?.text;
		if (typeof text !== 'string' || !text.trim()) return;
		const size = Number(answer?.size);
		const color = rgbOf(String(answer?.color ?? '#000000')) ?? [0, 0, 0, 1];
		await commit('插入文字', pageIndex, [{
			kind: 'insert-text',
			origin: pagePointToPdfPoint(point, entry.pdfCrop),
			fontSize: Number.isFinite(size) && size >= 4 && size <= 200 ? size : 12,
			color: [color[0], color[1], color[2]],
			text,
		}]);
	}

	// ---- images --------------------------------------------------------------------

	/** Decodes an image file into the pixel buffer the worker takes, reduced if it is very large. */
	async function decodeImage(bytes: Uint8Array): Promise<Raster> {
		const bitmap = await createImageBitmap(new Blob([bytes.slice().buffer])).catch(() => null);
		if (!bitmap) throw new AppError('unsupported', '无法解码这张图片');
		try {
			const { width, height } = bitmap;
			if (width > MAX_SOURCE_SIDE || height > MAX_SOURCE_SIDE) {
				throw new AppError('resource-limit', `图片尺寸 ${width}×${height} 超过允许的 ${MAX_SOURCE_SIDE} 像素`);
			}
			const ratio = Math.min(1, MAX_RASTER_SIDE / Math.max(width, height));
			const targetWidth = Math.max(1, Math.round(width * ratio));
			const targetHeight = Math.max(1, Math.round(height * ratio));
			const canvas = doc.createElement('canvas');
			canvas.width = targetWidth;
			canvas.height = targetHeight;
			const context = canvas.getContext('2d', { willReadFrequently: true });
			if (!context) throw new AppError('engine-unavailable', '无法创建图片解码画布');
			context.drawImage(bitmap, 0, 0, targetWidth, targetHeight);
			const data = context.getImageData(0, 0, targetWidth, targetHeight);
			return { width: targetWidth, height: targetHeight, rgba: data.data };
		} finally {
			bitmap.close();
		}
	}

	async function pickImage(): Promise<Raster | null> {
		const pick = viewer.services.pickFile;
		if (!pick) {
			viewer.options.warn('当前环境不能选择文件');
			return null;
		}
		const file = await pick(['png', 'jpg', 'jpeg', 'webp', 'gif', 'bmp'], '选择库内图片');
		if (!file) return null;
		try {
			return await decodeImage(file.bytes);
		} catch (error) {
			viewer.options.warn(`${file.path} 不能用作图片：${messageOf(error)}`);
			return null;
		}
	}

	async function askFit(): Promise<'contain' | 'cover' | null> {
		const answer = await viewer.services.ask({
			title: '图片的放置方式',
			message: '“完整放入”显示整张图片，可能留白；“裁满区域”填满位置，会裁掉超出的部分。',
			fields: [{
				name: 'fit',
				label: '放置方式',
				type: 'select',
				value: 'contain',
				options: [{ label: '完整放入', value: 'contain' }, { label: '裁满区域', value: 'cover' }],
			}],
		});
		const fit = String(answer?.fit ?? '');
		return fit === 'contain' || fit === 'cover' ? fit : null;
	}

	async function replaceImage(pageIndex: number, object: PdfObjectInfo): Promise<void> {
		const raster = await pickImage();
		if (!raster) return;
		const fit = await askFit();
		if (fit) await commit('替换图片', pageIndex, [{ kind: 'replace-image', object: object.index, expect: expectOf(object), raster, fit }]);
	}

	async function insertImage(pageIndex: number, a: PagePoint, b: PagePoint): Promise<void> {
		const entry = viewer.pages[pageIndex];
		if (!entry) return;
		const raster = await pickImage();
		if (!raster) return;
		const fit = await askFit();
		if (!fit) return;
		const first = pagePointToPdfPoint(a, entry.pdfCrop);
		const second = pagePointToPdfPoint(b, entry.pdfCrop);
		const rect: PdfBox = {
			left: Math.min(first.x, second.x),
			bottom: Math.min(first.y, second.y),
			right: Math.max(first.x, second.x),
			top: Math.max(first.y, second.y),
		};
		await commit('插入图片', pageIndex, [{ kind: 'insert-image', rect, raster, fit, index: null }]);
	}

	// ---- toolbar and panel ---------------------------------------------------------

	function modeHint(): string {
		if (mode === 'insert-text') return '点击页面上的位置以插入文字';
		if (mode === 'insert-image') return '在页面上拖出图片的位置';
		return '点击对象可选中，拖动可移动；扫描页没有可编辑的文字';
	}

	function setMode(next: Mode): void {
		mode = next;
		renderToolbar();
	}

	function renderToolbar(): void {
		clear(viewer.toolbar);
		if (!active()) return;
		const bar = element(doc, 'div', { cls: 'anyview-pdf-propbar anyview-pdf-content-bar', parent: viewer.toolbar });
		const button = (label: string, hint: string, run: () => void, pressed = false): void => {
			const node = element(doc, 'button', {
				text: label,
				cls: `anyview-button${pressed ? ' is-active' : ''}`,
				attr: { type: 'button', title: hint, 'data-content-action': label },
				parent: bar,
			});
			node.addEventListener('click', run, { signal });
		};
		button('插入文字', '然后点击页面上的位置', () => setMode('insert-text'), mode === 'insert-text');
		button('插入图片', '然后在页面上拖出图片的位置', () => setMode('insert-image'), mode === 'insert-image');
		button('退出', '离开原内容编辑', () => viewer.setTool('select'));
		setText(element(doc, 'span', { cls: 'anyview-pdf-muted', parent: bar }), modeHint());
	}

	/** Text objects grouped into reading lines: top to bottom, then left to right. */
	function linesOf(objects: PdfObjectInfo[], pageIndex: number): PdfObjectInfo[][] {
		const placed = objects
			.filter((object) => object.kind === 'text' && object.text !== null && object.text.trim() !== '')
			.map((object) => ({ object, rect: pageBoxOf(object, pageIndex) }))
			.filter((item): item is { object: PdfObjectInfo; rect: PageRect } => !!item.rect)
			.sort((x, y) => (Math.abs(x.rect.y - y.rect.y) > 2 ? x.rect.y - y.rect.y : x.rect.x - y.rect.x));
		const lines: PdfObjectInfo[][] = [];
		let line: PdfObjectInfo[] = [];
		for (const { object, rect } of placed) {
			const last = line[line.length - 1];
			const lastRect = last ? pageBoxOf(last, pageIndex) : null;
			// On the same line when the boxes overlap vertically by at least half of the shorter one.
			const overlap = lastRect ? Math.min(rect.y + rect.height, lastRect.y + lastRect.height) - Math.max(rect.y, lastRect.y) : 0;
			if (last && (!lastRect || overlap < 0.5 * Math.min(rect.height, lastRect.height))) {
				lines.push(line);
				line = [];
			}
			line.push(object);
		}
		if (line.length > 0) lines.push(line);
		return lines;
	}

	function describe(object: PdfObjectInfo): string {
		if (object.kind === 'text') return object.text ?? '';
		if (object.kind === 'image') return object.image ? `图片 ${object.image.width}×${object.image.height}` : '图片';
		return KIND_LABELS[object.kind] ?? object.kind;
	}

	function objectChip(parent: HTMLElement, pageIndex: number, object: PdfObjectInfo): void {
		const chip = element(doc, 'button', {
			text: describe(object),
			cls: 'anyview-pdf-object-chip',
			attr: { type: 'button', 'data-chip': object.index, 'data-kind': object.kind },
			parent,
		});
		chip.classList.toggle('is-selected', selected?.pageIndex === pageIndex && selected.index === object.index);
		if (object.clipped) chip.title = '这个对象位于剪裁路径内，修改后的显示范围无法确认';
		chip.addEventListener('click', () => select({ pageIndex, index: object.index }), { signal });
	}

	function details(parent: HTMLElement, pageIndex: number, object: PdfObjectInfo): void {
		const panel = element(doc, 'div', { cls: 'anyview-pdf-object-details', parent });
		const rows: Array<[string, string]> = [
			['类型', KIND_LABELS[object.kind] ?? object.kind],
			['位置', `${Math.round(object.bounds.left)}, ${Math.round(object.bounds.bottom)} – ${Math.round(object.bounds.right)}, ${Math.round(object.bounds.top)}（PDF 坐标）`],
		];
		if (object.kind === 'text') {
			rows.push(
				['原文', object.text ?? ''],
				['字体', `${object.font ?? '未知'}${object.embeddedFont ? '（已嵌入）' : '（未嵌入）'}`],
				['字号', object.fontSize === null ? '未知' : `${Math.round(object.fontSize * 10) / 10} 磅`],
				['颜色', object.fill ? hexOf(object.fill) : '未记录'],
			);
		}
		if (object.kind === 'image' && object.image) rows.push(['像素', `${object.image.width}×${object.image.height}`]);
		const table = element(doc, 'dl', { cls: 'anyview-pdf-object-facts', parent: panel });
		for (const [name, value] of rows) {
			element(doc, 'dt', { text: name, parent: table });
			element(doc, 'dd', { text: value, parent: table });
		}
		if (!editable(object)) {
			if (object.clipped) {
				element(doc, 'p', { cls: 'anyview-pdf-notice', text: '这个对象位于复杂剪裁路径内，改写后无法确认它的显示范围，因此不提供修改。', parent: panel });
			}
			return;
		}
		const actions = element(doc, 'div', { cls: 'anyview-pdf-panel-actions', parent: panel });
		const action = (label: string, run: () => Promise<unknown>, hint = label): void => {
			const node = element(doc, 'button', { text: label, cls: 'anyview-button', attr: { type: 'button', title: hint }, parent: actions });
			node.addEventListener('click', () => void run(), { signal });
		};
		if (object.kind === 'text') {
			action('改文字', () => replaceText(pageIndex, object));
			action('字号', () => setTextSize(pageIndex, object));
			action('颜色', () => setTextColor(pageIndex, object));
		} else {
			action('替换图片', () => replaceImage(pageIndex, object), '完整放入或裁满原有位置');
			action('放大', () => commit('放大图片', pageIndex, [{ kind: 'scale-image', object: object.index, expect: expectOf(object), factor: 1.25 }]));
			action('缩小', () => commit('缩小图片', pageIndex, [{ kind: 'scale-image', object: object.index, expect: expectOf(object), factor: 0.8 }]));
			action('旋转90°', () => commit('旋转图片', pageIndex, [{ kind: 'rotate-image', object: object.index, expect: expectOf(object), degrees: 90 }]));
		}
		action(object.kind === 'text' ? '删除文字' : '移除图片', async () => {
			const ok = await viewer.services.confirm({
				title: object.kind === 'text' ? '删除文字' : '移除图片',
				message: '将从这一页移除所选对象。可用撤销恢复。',
				okLabel: '移除',
				danger: true,
			});
			if (ok) await commit('移除对象', pageIndex, [{ kind: 'delete-object', object: object.index, expect: expectOf(object) }]);
		});
	}

	async function buildPanel(body: HTMLElement): Promise<void> {
		if (!active()) {
			setText(body, '选择“编辑原内容”工具后，这里列出当前页的绘制对象。修改原内容会重写这一页的文字与图片对象，不提供脱敏保证。');
			return;
		}
		const pageIndex = Math.max(0, viewer.currentPage);
		const info = await inspectPage(pageIndex).catch((error: unknown) => {
			setText(body, `无法读取第 ${pageIndex + 1} 页的对象：${messageOf(error)}`);
			return null;
		});
		const entry = viewer.pages[pageIndex];
		if (!info || !entry || !active()) return;
		clear(body);
		element(doc, 'h4', { text: `第 ${pageIndex + 1} 页`, parent: body });
		const texts = info.objects.filter((object) => object.kind === 'text' && object.text);
		const images = info.objects.filter((object) => object.kind === 'image');
		// A page that is one big picture and no text is a scan.
		const scanned = texts.length === 0 && images.some((image) => {
			const rect = pageBoxOf(image, pageIndex);
			return !!rect && rect.width * rect.height >= 0.6 * entry.width * entry.height;
		});
		if (scanned) {
			element(doc, 'p', {
				cls: 'anyview-pdf-notice',
				text: '这一页是扫描图片，没有可直接编辑的文字。本编辑器不做文字识别，也不会用识别结果覆盖整页。',
				parent: body,
			});
		}
		if (candidates.length > 1) {
			const chooser = element(doc, 'div', { cls: 'anyview-pdf-candidates', parent: body });
			setText(element(doc, 'strong', { parent: chooser }), '点击处有多个重叠的对象，可选择其中一个：');
			for (const candidate of candidates) {
				const object = info.objects[candidate.index];
				if (!object) continue;
				const node = element(doc, 'button', { text: describe(object), cls: 'anyview-button', attr: { type: 'button' }, parent: chooser });
				node.addEventListener('click', () => select(candidate), { signal });
			}
		}
		const list = element(doc, 'div', { cls: 'anyview-pdf-object-list', parent: body });
		for (const line of linesOf(info.objects, pageIndex)) {
			const row = element(doc, 'div', { cls: 'anyview-pdf-object-line', parent: list });
			for (const object of line) objectChip(row, pageIndex, object);
			if (line.length > 1 && line.every(editable)) {
				const rewrite = element(doc, 'button', { text: '整行重排', cls: 'anyview-button', attr: { type: 'button', 'data-content-action': '整行重排' }, parent: row });
				rewrite.addEventListener('click', () => void rewriteLine(pageIndex, line), { signal });
			}
		}
		for (const object of images) objectChip(element(doc, 'div', { cls: 'anyview-pdf-object-line', parent: list }), pageIndex, object);
		const others = info.objects.filter((object) => object.kind !== 'text' && object.kind !== 'image');
		if (others.length > 0) {
			const counts = new Map<string, number>();
			for (const object of others) counts.set(object.kind, (counts.get(object.kind) ?? 0) + 1);
			const text = [...counts].map(([kind, count]) => `${KIND_LABELS[kind] ?? kind} ${count} 个`).join('、');
			element(doc, 'p', { cls: 'anyview-pdf-muted', text: `另有 ${text}，不属于文字或图片，不提供修改。`, parent: body });
		}
		if (info.objects.length === 0) setText(list, '这一页没有可列出的绘制对象。');
		const current = selected?.pageIndex === pageIndex ? info.objects[selected.index] : undefined;
		if (current) details(body, pageIndex, current);
	}

	// ---- pointer on the page -------------------------------------------------------

	const handlers: ToolHandlers = {
		down({ ref, point }) {
			if (active() && mode === 'insert-image') {
				imageGesture = { pageIndex: viewer.pageIndexOf(ref), ref, start: point, shape: null };
			}
		},
		move({ ref, point }) {
			const g = imageGesture;
			if (!g || g.ref.objectNumber !== ref.objectNumber) return;
			if (!g.shape) g.shape = element(doc, 'div', { cls: 'anyview-pdf-widget-preview' });
			const view = viewer.view(ref);
			const css = viewer.boxToCss(ref, {
				x: Math.min(g.start.x, point.x),
				y: Math.min(g.start.y, point.y),
				width: Math.abs(point.x - g.start.x),
				height: Math.abs(point.y - g.start.y),
			});
			if (view && css) {
				if (g.shape.parentNode !== view.layers.objects) view.layers.objects.appendChild(g.shape);
				viewer.place(g.shape, css);
			}
		},
		async up({ point }) {
			const g = imageGesture;
			imageGesture = null;
			g?.shape?.remove();
			if (!active()) return;
			if (mode === 'insert-text') {
				const pageIndex = viewer.currentPage;
				await insertText(pageIndex, point);
			} else if (mode === 'insert-image' && g) {
				if (Math.abs(point.x - g.start.x) < MIN_BOX || Math.abs(point.y - g.start.y) < MIN_BOX) {
					viewer.options.warn('请拖出一个更大的区域来放置图片');
					return;
				}
				await insertImage(g.pageIndex, g.start, point);
			} else if (mode === 'select') {
				select(null);
			}
		},
		cancel() {
			imageGesture?.shape?.remove();
			imageGesture = null;
		},
	};
	viewer.registerTool('content', handlers);
	viewer.registerPanel('content', buildPanel);

	viewer.onTool((tool) => {
		if (tool === 'content') void enter();
		else if (baseline) leave();
	});
	viewer.onReload(() => {
		if (!active()) return;
		if (!busy && session.revision() !== baseline?.revision) {
			// Something else changed the document (an undo, another tool): the
			// baseline no longer describes it, so export it again.
			leave();
			void enter();
			return;
		}
		void showPage(viewer.currentPage);
	});
	const onPage = (): void => {
		if (active() && shownPage !== viewer.currentPage) void showPage(viewer.currentPage).then(() => viewer.rebuildPanel());
	};
	viewer.scroll.addEventListener('scroll', onPage, { signal, passive: true });

	signal.addEventListener('abort', leave, { once: true });
	return { dispose: leave };
}
