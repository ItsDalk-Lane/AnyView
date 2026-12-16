/**
 * Annotation tools and the annotation list.
 *
 * Every mark is stored as a native PDF annotation through one engine
 * transaction, so other readers can still select, change and delete it. The
 * page picture shows the annotations' own appearance; the overlay adds only
 * transparent hit areas, a selection outline with handles, and the preview of
 * the mark being drawn. A gesture becomes one transaction when the pointer is
 * released. Link annotations are listed nowhere and never activated.
 */
import type { PageRef } from '@embedpdf/engine/portable';
import { clear, documentOf, element, setText } from '../../core/dom';
import { PDF_FALLBACK_FONT_KEY } from './engine';
import {
	annotKey,
	type PageBox,
	type PagePoint,
	type PageQuad,
	type PdfAnnotRef,
	type PdfAnnotation,
	type PdfDraft,
	type PdfPatch,
} from './types';
import type { PdfViewer, PointerContext, ToolHandlers } from './viewer';

const SVG_NS = 'http://www.w3.org/2000/svg';
const MARKUP = ['highlight', 'underline', 'strikeout', 'squiggly'] as const;
type Markup = (typeof MARKUP)[number];
type ShapeTool = 'freetext' | 'square' | 'line' | 'ink';
const PALETTE = ['#ffd54a', '#ff9db5', '#9fdcff', '#b9e88b', '#ffb86b', '#e5484d', '#2f6fed', '#1f1f1f'];
const LABELS: Record<string, string> = {
	text: '便签',
	'free-text': '自由文本',
	ink: '手绘',
	square: '矩形',
	circle: '圆形',
	line: '箭头',
	highlight: '高亮',
	underline: '下划线',
	strikeout: '删除线',
	squiggly: '波浪线',
	stamp: '图章',
	caret: '插入符',
	polygon: '多边形',
	polyline: '折线',
	'file-attachment': '附件',
	redact: '涂黑',
};
const MIN_SIZE = 6;
/** A press that moves less than this many points is a click, not a drag. */
const CLICK_TOLERANCE = 3;

/** The fields of any annotation the layer reads, whatever its kind. */
type AnnotRecord = {
	subtype: string;
	ref: PdfAnnotRef;
	page: PageRef;
	rect: PageBox;
	contents: string | null;
	color: string | null;
	opacity: number | null;
	locked: boolean;
	hidden: boolean;
	quadPoints?: PageQuad[] | null;
	inkList?: PagePoint[][] | null;
	linePoints?: { start: PagePoint; end: PagePoint } | null;
	reply?: { to: PdfAnnotRef; type?: string | null } | null;
};

type Gesture =
	| { kind: 'markup'; tool: Markup; ref: PageRef; start: PagePoint; moved: boolean }
	| { kind: 'note'; ref: PageRef; start: PagePoint; moved: boolean }
	| { kind: 'box'; tool: 'freetext' | 'square'; ref: PageRef; start: PagePoint; shape: SVGRectElement | null }
	| { kind: 'line'; ref: PageRef; start: PagePoint; shape: SVGLineElement | null }
	| { kind: 'ink'; ref: PageRef; points: PagePoint[]; shape: SVGPolylineElement | null };

export type AnnotationLayer = {
	/** The annotation chosen on a page or in the list, if any. */
	selected(): PdfAnnotation | null;
	/** Scrolls to an annotation and selects it. */
	locate(ref: PdfAnnotRef): void;
	dispose(): void;
};

function recordOf(annotation: PdfAnnotation): AnnotRecord {
	return annotation as unknown as AnnotRecord;
}

function isShown(annotation: PdfAnnotation): boolean {
	return annotation.subtype !== 'popup' && annotation.subtype !== 'link' && annotation.subtype !== 'widget';
}

function shifted(box: PageBox, dx: number, dy: number): PageBox {
	return { x: box.x + dx, y: box.y + dy, width: box.width, height: box.height };
}

function shiftedPoint(point: PagePoint, dx: number, dy: number): PagePoint {
	return { x: point.x + dx, y: point.y + dy };
}

function scaledPoint(point: PagePoint, origin: PagePoint, sx: number, sy: number): PagePoint {
	return { x: origin.x + (point.x - origin.x) * sx, y: origin.y + (point.y - origin.y) * sy };
}

function scaledQuad(quad: PageQuad, origin: PagePoint, sx: number, sy: number): PageQuad {
	return {
		upperLeft: scaledPoint(quad.upperLeft, origin, sx, sy),
		upperRight: scaledPoint(quad.upperRight, origin, sx, sy),
		lowerLeft: scaledPoint(quad.lowerLeft, origin, sx, sy),
		lowerRight: scaledPoint(quad.lowerRight, origin, sx, sy),
	};
}

/** The smallest box around the points. */
function boundsOf(points: readonly PagePoint[], pad = 0): PageBox {
	const xs = points.map((point) => point.x);
	const ys = points.map((point) => point.y);
	const left = Math.min(...xs) - pad;
	const top = Math.min(...ys) - pad;
	return { x: left, y: top, width: Math.max(...xs) - left + pad, height: Math.max(...ys) - top + pad };
}

/** The box drawn between two points, at least a minimum size, origin at its top-left. */
function boxBetween(a: PagePoint, b: PagePoint, minWidth: number, minHeight: number): PageBox {
	const left = Math.min(a.x, b.x);
	const top = Math.min(a.y, b.y);
	return {
		x: left,
		y: top,
		width: Math.max(minWidth, Math.abs(a.x - b.x)),
		height: Math.max(minHeight, Math.abs(a.y - b.y)),
	};
}

/** Everything an annotation draws, moved by the same offset. */
function movedPatch(record: AnnotRecord, dx: number, dy: number): PdfPatch {
	const patch: Record<string, unknown> = { rect: shifted(record.rect, dx, dy) };
	if (record.quadPoints?.length) patch.quadPoints = record.quadPoints.map((quad) => ({
		upperLeft: shiftedPoint(quad.upperLeft, dx, dy),
		upperRight: shiftedPoint(quad.upperRight, dx, dy),
		lowerLeft: shiftedPoint(quad.lowerLeft, dx, dy),
		lowerRight: shiftedPoint(quad.lowerRight, dx, dy),
	}));
	if (record.inkList?.length) patch.inkList = record.inkList.map((stroke) => stroke.map((point) => shiftedPoint(point, dx, dy)));
	if (record.linePoints) {
		patch.linePoints = {
			start: shiftedPoint(record.linePoints.start, dx, dy),
			end: shiftedPoint(record.linePoints.end, dx, dy),
		};
	}
	return patch;
}

/** Everything an annotation draws, stretched from its box's top-left to a new box. */
function resizedPatch(record: AnnotRecord, box: PageBox): PdfPatch {
	const origin: PagePoint = { x: record.rect.x, y: record.rect.y };
	const sx = record.rect.width > 0 ? box.width / record.rect.width : 1;
	const sy = record.rect.height > 0 ? box.height / record.rect.height : 1;
	const patch: Record<string, unknown> = { rect: box };
	if (record.quadPoints?.length) patch.quadPoints = record.quadPoints.map((quad) => scaledQuad(quad, origin, sx, sy));
	if (record.inkList?.length) patch.inkList = record.inkList.map((stroke) => stroke.map((point) => scaledPoint(point, origin, sx, sy)));
	if (record.linePoints) {
		patch.linePoints = {
			start: scaledPoint(record.linePoints.start, origin, sx, sy),
			end: scaledPoint(record.linePoints.end, origin, sx, sy),
		};
	}
	return patch;
}

/** The box after one corner is dragged, with the opposite corner held in place. */
function resizedBox(start: PageBox, corner: string, dx: number, dy: number): PageBox {
	const right = start.x + start.width;
	const bottom = start.y + start.height;
	let left = start.x;
	let top = start.y;
	let width = start.width;
	let height = start.height;
	if (corner.includes('w')) {
		left = Math.min(right - MIN_SIZE, start.x + dx);
		width = right - left;
	} else width = Math.max(MIN_SIZE, start.width + dx);
	if (corner.includes('n')) {
		top = Math.min(bottom - MIN_SIZE, start.y + dy);
		height = bottom - top;
	} else height = Math.max(MIN_SIZE, start.height + dy);
	return { x: left, y: top, width, height };
}

export function installAnnotations(viewer: PdfViewer): AnnotationLayer {
	const doc = documentOf(viewer.root);
	const signal = viewer.options.signal;
	let color = '#ffd54a';
	let opacity = 1;
	let selected: PdfAnnotation | null = null;
	let gesture: Gesture | null = null;
	let outline: HTMLElement | null = null;
	const handles: HTMLElement[] = [];

	const canAnnotate = (): boolean => !viewer.readOnly && viewer.session.capabilities.canAnnotate;
	const findAnnotation = (ref: PdfAnnotRef | null): PdfAnnotation | undefined =>
		ref ? viewer.annotations.find((item) => annotKey(item.ref) === annotKey(ref)) : undefined;

	// ---- creating marks -----------------------------------------------------------

	async function create(label: string, page: PageRef, data: PdfDraft): Promise<void> {
		await viewer.apply(label, 'annotate', [{ type: 'annotations.create', page, data }]);
	}

	function svgShape<K extends keyof SVGElementTagNameMap>(tag: K): SVGElementTagNameMap[K] {
		const shape = doc.createElementNS(SVG_NS, tag);
		shape.setAttribute('fill', 'none');
		shape.setAttribute('stroke', color);
		shape.setAttribute('stroke-width', '1.5');
		return shape;
	}

	function previewLayer(ref: PageRef): SVGElement | null {
		return viewer.view(ref)?.layers.marks ?? null;
	}

	function clearPreview(ref: PageRef): void {
		const layer = previewLayer(ref);
		if (layer) clear(layer);
	}

	async function down(context: PointerContext): Promise<void> {
		if (!canAnnotate()) return;
		const { ref, point } = context;
		const tool = viewer.tool;
		if ((MARKUP as readonly string[]).includes(tool)) {
			gesture = { kind: 'markup', tool: tool as Markup, ref, start: point, moved: false };
		} else if (tool === 'note') {
			gesture = { kind: 'note', ref, start: point, moved: false };
		} else if (tool === 'freetext' || tool === 'square') {
			const shape = svgShape('rect');
			(previewLayer(ref))?.appendChild(shape);
			gesture = { kind: 'box', tool, ref, start: point, shape };
		} else if (tool === 'line') {
			const shape = svgShape('line');
			(previewLayer(ref))?.appendChild(shape);
			gesture = { kind: 'line', ref, start: point, shape };
		} else if (tool === 'ink') {
			const shape = svgShape('polyline');
			shape.setAttribute('stroke-linejoin', 'round');
			shape.setAttribute('stroke-linecap', 'round');
			shape.setAttribute('stroke-width', '2');
			(previewLayer(ref))?.appendChild(shape);
			gesture = { kind: 'ink', ref, points: [point], shape };
		}
		await move(context);
	}

	async function move(context: PointerContext): Promise<void> {
		const g = gesture;
		if (!g || !samePage(g.ref, context.ref)) return;
		const { point } = context;
		const dx = point.x - (g.kind === 'ink' ? (g.points[0]?.x ?? point.x) : g.start.x);
		const dy = point.y - (g.kind === 'ink' ? (g.points[0]?.y ?? point.y) : g.start.y);
		if (Math.hypot(dx, dy) > CLICK_TOLERANCE && (g.kind === 'markup' || g.kind === 'note')) g.moved = true;
		if (g.kind === 'markup') {
			if (!g.moved) return;
			viewer.selectRange(g.ref, await viewer.rangeBetween(g.ref, g.start, point));
		} else if (g.kind === 'box') {
			const box = viewer.boxToCss(g.ref, boxBetween(g.start, point, MIN_SIZE, MIN_SIZE));
			if (box && g.shape) viewer.place(g.shape as unknown as HTMLElement, box);
		} else if (g.kind === 'line') {
			const a = viewer.pointToCss(g.ref, g.start);
			const b = viewer.pointToCss(g.ref, point);
			if (a && b && g.shape) {
				g.shape.setAttribute('x1', String(a.x));
				g.shape.setAttribute('y1', String(a.y));
				g.shape.setAttribute('x2', String(b.x));
				g.shape.setAttribute('y2', String(b.y));
			}
		} else if (g.kind === 'ink') {
			const last = g.points[g.points.length - 1];
			// Samples closer than one point add nothing to the stroke.
			if (!last || Math.hypot(point.x - last.x, point.y - last.y) >= 1) g.points.push(point);
			const css = g.points.map((sample) => viewer.pointToCss(g.ref, sample));
			if (g.shape && css.every(Boolean)) {
				g.shape.setAttribute('points', css.map((p) => `${p?.x ?? 0},${p?.y ?? 0}`).join(' '));
			}
		}
	}

	async function up(context: PointerContext): Promise<void> {
		const g = gesture;
		gesture = null;
		if (!g) return;
		clearPreview(g.ref);
		if (!canAnnotate()) return;
		const { point } = context;
		try {
			if (g.kind === 'markup') {
				let range = g.moved && viewer.selection?.ref && samePage(viewer.selection.ref, g.ref) ? viewer.selection.range : null;
				if (!range) {
					// A click marks the word under the pointer.
					const word = (await viewer.layout(g.ref)).wordAt(point);
					range = word ?? null;
				}
				if (!range || range.count === 0) return;
				const quadPoints: PageQuad[] = [];
				for (const segment of await viewer.segmentsFor(g.ref, range)) quadPoints.push(segment.quad);
				if (quadPoints.length === 0) return;
				await create(LABELS[g.tool] ?? '标记', g.ref, { subtype: g.tool, quadPoints, color, opacity });
			} else if (g.kind === 'note') {
				if (g.moved) return;
				const answer = await viewer.services.ask({
					title: '便签内容',
					fields: [{ name: 'contents', label: '内容', type: 'textarea', value: '' }],
				});
				if (!answer) return;
				await create('便签', g.ref, {
					subtype: 'text',
					rect: { x: g.start.x - 12, y: g.start.y - 12, width: 24, height: 24 },
					contents: String(answer.contents ?? ''),
					color,
				});
			} else if (g.kind === 'box') {
				const box = boxBetween(g.start, point, MIN_SIZE, MIN_SIZE);
				if (g.tool === 'square') {
					await create('矩形', g.ref, { subtype: 'square', rect: box, color, strokeWidth: 2, opacity });
					return;
				}
				// A click gives a default-sized text box; a drag draws its frame.
				const rect = Math.hypot(box.width, box.height) < 40 ? { x: box.x, y: box.y, width: 220, height: 48 } : box;
				const answer = await viewer.services.ask({
					title: '自由文本',
					fields: [
						{ name: 'contents', label: '文字', type: 'textarea', value: '' },
						{ name: 'fontSize', label: '字号', type: 'number', value: 14, min: 6, max: 72, step: 1 },
					],
				});
				if (!answer || !String(answer.contents ?? '').trim()) return;
				const fontSize = Number(answer.fontSize) || 14;
				await create('自由文本', g.ref, {
					subtype: 'free-text',
					rect,
					contents: String(answer.contents),
					fontFamily: PDF_FALLBACK_FONT_KEY,
					fontSize,
					fontColor: '#1f1f1f',
					color,
				});
			} else if (g.kind === 'line') {
				const start = g.start;
				if (Math.hypot(point.x - start.x, point.y - start.y) < MIN_SIZE) return;
				await create('箭头', g.ref, {
					subtype: 'line',
					rect: boundsOf([start, point], 2),
					linePoints: { start, end: point },
					lineEndings: { start: 'none', end: 'closed-arrow' },
					color,
					strokeWidth: 2,
					opacity,
				});
			} else if (g.kind === 'ink') {
				const points = g.points.length > 1 ? g.points : [g.points[0] ?? point, point];
				await create('手绘', g.ref, {
					subtype: 'ink',
					rect: boundsOf(points, 2),
					inkList: [points],
					strokeWidth: 2,
					color,
					opacity,
				});
			}
		} catch (error) {
			// The dialog or the text layout failed; the transaction reports its own refusals.
			viewer.setStatus(error instanceof Error ? error.message : String(error), 'error');
		}
	}

	function cancel(): void {
		const g = gesture;
		gesture = null;
		if (g) clearPreview(g.ref);
	}

	const toolHandler = (tool: Markup | ShapeTool | 'note'): ToolHandlers => ({ down, move, up, cancel });
	for (const tool of [...MARKUP, 'note', 'freetext', 'square', 'line', 'ink'] as const) viewer.registerTool(tool, toolHandler(tool));

	// ---- selection, moving and resizing -------------------------------------------

	function removeOutline(): void {
		outline?.remove();
		outline = null;
		for (const handle of handles) handle.remove();
		handles.length = 0;
	}

	function showOutline(ref: PageRef, box: PageBox): void {
		const view = viewer.view(ref);
		if (!view) return;
		if (!outline) {
			outline = element(doc, 'div', { cls: 'anyview-pdf-annot-outline', attr: { 'data-interactive': '' } });
		}
		if (outline.parentNode !== view.layers.annots) view.layers.annots.appendChild(outline);
		const css = viewer.boxToCss(ref, box);
		if (css) viewer.place(outline, css);
	}

	function addHandles(ref: PageRef, record: AnnotRecord): void {
		const view = viewer.view(ref);
		if (!view) return;
		for (const corner of ['nw', 'ne', 'sw', 'se']) {
			const handle = element(doc, 'div', {
				cls: `anyview-pdf-annot-handle is-${corner}`,
				attr: { 'data-interactive': '', 'data-corner': corner },
				parent: view.layers.annots,
			});
			handle.addEventListener('pointerdown', (event) => {
				if (event.button !== 0 || record.locked) return;
				event.stopPropagation();
				event.preventDefault();
				void dragAnnotation(record, corner, event);
			}, { signal });
			handles.push(handle);
		}
		positionHandles();
	}

	function positionHandles(): void {
		for (const handle of handles) {
			const corner = handle.dataset.corner ?? 'se';
			const offset = corner.includes('w') ? 0 : outline?.offsetWidth ?? 0;
			const top = corner.includes('n') ? 0 : outline?.offsetHeight ?? 0;
			handle.style.left = `${(outline?.offsetLeft ?? 0) + offset}px`;
			handle.style.top = `${(outline?.offsetTop ?? 0) + top}px`;
		}
	}

	function select(annotation: PdfAnnotation | null): void {
		selected = annotation && isShown(annotation) ? annotation : null;
		removeOutline();
		const record = selected ? recordOf(selected) : null;
		if (record) {
			showOutline(record.page, record.rect);
			addHandles(record.page, record);
		}
		renderToolbar();
		highlightList();
	}

	/** Moves an annotation with the pointer, or stretches it from one corner; one transaction on release. */
	async function dragAnnotation(record: AnnotRecord, corner: string | null, startEvent: PointerEvent): Promise<void> {
		const ref = record.page;
		const origin = viewer.pagePointFromClient(ref, startEvent.clientX, startEvent.clientY);
		if (!origin) return;
		const startRect = record.rect;
		let box = startRect;
		const latest = (): AnnotRecord => recordOf(findAnnotation(record.ref) ?? (record as unknown as PdfAnnotation));
		const onMove = (event: PointerEvent): void => {
			const point = viewer.pagePointFromClient(ref, event.clientX, event.clientY);
			if (!point) return;
			if (corner) box = resizedBox(startRect, corner, point.x - origin.x, point.y - origin.y);
			else box = shifted(startRect, point.x - origin.x, point.y - origin.y);
			showOutline(ref, box);
			positionHandles();
		};
		const onUp = (event: PointerEvent): void => {
			doc.removeEventListener('pointermove', onMove);
			if (event.cancelable) event.preventDefault();
			const moved = box.x !== startRect.x || box.y !== startRect.y || box.width !== startRect.width || box.height !== startRect.height;
			if (!moved || !canAnnotate()) {
				drawSelection();
				return;
			}
			const current = latest();
			const patch = corner ? resizedPatch(current, box) : movedPatch(current, box.x - startRect.x, box.y - startRect.y);
			void viewer.apply(corner ? '调整批注大小' : '移动批注', 'annotate', [{ type: 'annotations.update', ref: current.ref, patch }]);
		};
		doc.addEventListener('pointermove', onMove, { signal });
		doc.addEventListener('pointerup', onUp, { once: true, signal });
	}

	function drawSelection(): void {
		removeOutline();
		const record = selected ? recordOf(selected) : null;
		if (!record) {
			renderToolbar();
			return;
		}
		if (!findAnnotation(record.ref)) {
			// Undo or deletion removed it.
			selected = null;
			renderToolbar();
			return;
		}
		showOutline(record.page, record.rect);
		addHandles(record.page, record);
		renderToolbar();
	}

	// ---- hit areas ----------------------------------------------------------------

	/** Rebuilds the hit areas of one page, or of every page. */
	function syncHits(page?: PageRef): void {
		for (const view of viewer.pageViews()) {
			if (!page || samePage(page, view.entry.ref)) clear(view.layers.annots);
		}
		const hits: Array<{ node: HTMLElement; annotation: PdfAnnotation }> = [];
		for (const annotation of viewer.annotations) {
			const record = recordOf(annotation);
			if (page && !samePage(page, record.page)) continue;
			const view = viewer.view(record.page);
			if (!view || !isShown(annotation) || record.hidden) continue;
			const add = (): void => {
				const node = element(doc, 'div', {
					cls: `anyview-pdf-annot-hit is-${record.subtype}`,
					attr: { 'data-interactive': '', 'data-annot': annotKey(record.ref), 'data-subtype': record.subtype },
					parent: view.layers.annots,
				});
				hits.push({ node, annotation });
			};
			if (record.quadPoints?.length) {
				for (const quad of record.quadPoints) {
					add();
					viewer.placeQuad(hits[hits.length - 1]!.node, record.page, quad);
				}
			} else {
				const css = viewer.boxToCss(record.page, record.rect);
				if (!css) continue;
				add();
				viewer.place(hits[hits.length - 1]!.node, css);
			}
		}
		for (const { node, annotation } of hits) {
			node.addEventListener('pointerdown', (event) => {
				if (event.button !== 0) return;
				event.stopPropagation();
				select(annotation);
				const record = recordOf(annotation);
				if (canAnnotate() && !record.locked) {
					event.preventDefault();
					void dragAnnotation(record, null, event);
				}
			}, { signal });
		}
		if (!page || (selected && samePage(page, recordOf(selected).page))) drawSelection();
		else renderToolbar();
	}

	function highlightList(): void {
		viewer.panelHost.querySelectorAll<HTMLElement>('[data-annot]').forEach((item) => {
			item.classList.toggle('is-selected', !!selected && item.dataset.annot === annotKey(selected.ref));
		});
	}

	// ---- property bar -------------------------------------------------------------

	function colorControl(parent: HTMLElement, current: string, onPick: (color: string) => void): void {
		for (const swatch of PALETTE) {
			const button = element(doc, 'button', {
				cls: 'anyview-pdf-swatch',
				attr: { type: 'button', title: swatch, 'aria-label': `颜色 ${swatch}` },
				parent,
			});
			button.style.background = swatch;
			button.classList.toggle('is-active', swatch.toLowerCase() === current.toLowerCase());
			button.addEventListener('click', () => onPick(swatch), { signal });
		}
		const custom = element(doc, 'input', { cls: 'anyview-pdf-color-input', attr: { type: 'color', title: '自定义颜色', 'aria-label': '自定义颜色' }, parent });
		custom.value = normalizeColor(current);
		custom.addEventListener('change', () => onPick(custom.value), { signal });
	}

	function opacityControl(parent: HTMLElement, current: number, onChange: (opacity: number) => void): void {
		const wrap = element(doc, 'label', { cls: 'anyview-pdf-opacity', parent });
		wrap.appendChild(element(doc, 'span', { text: '透明度' }));
		const range = element(doc, 'input', { attr: { type: 'range', min: '0.2', max: '1', step: '0.05', 'aria-label': '不透明度' }, parent: wrap });
		range.value = String(current);
		range.addEventListener('change', () => onChange(Number(range.value)), { signal });
	}

	function renderToolbar(): void {
		// The original-content tool owns the bar while it is active.
		if (viewer.tool === 'content') return;
		clear(viewer.toolbar);
		const record = selected ? recordOf(selected) : null;
		if (record && !viewer.readOnly && viewer.session.capabilities.canAnnotate) {			const bar = element(doc, 'div', { cls: 'anyview-pdf-propbar', parent: viewer.toolbar });
			bar.appendChild(element(doc, 'span', { cls: 'anyview-pdf-propbar-title', text: LABELS[record.subtype] ?? record.subtype }));
			const update = (patch: PdfPatch, label: string): void => {
				void viewer.apply(label, 'annotate', [{ type: 'annotations.update', ref: record.ref, patch }]);
			};
			if (record.subtype === 'text' || record.subtype === 'free-text') {
				const contents = element(doc, 'textarea', {
					cls: 'anyview-pdf-annot-contents',
					attr: { rows: '2', 'aria-label': '批注内容', placeholder: record.subtype === 'text' ? '便签内容' : '文字' },
					parent: bar,
				});
				contents.value = record.contents ?? '';
				contents.addEventListener('change', () => update({ contents: contents.value }, '修改批注内容'), { signal });
			}
			colorControl(bar, record.color ?? '#ffd54a', (picked) => update({ color: picked }, '修改批注颜色'));
			opacityControl(bar, record.opacity ?? 1, (value) => update({ opacity: value }, '修改批注透明度'));
			if (!record.locked) {
				const reply = element(doc, 'button', { text: '回复', cls: 'anyview-button', attr: { type: 'button' }, parent: bar });
				reply.addEventListener('click', () => void replyTo(record), { signal });
				const remove = element(doc, 'button', { text: '删除', cls: 'anyview-button', attr: { type: 'button' }, parent: bar });
				remove.addEventListener('click', () => void removeAnnotation(record), { signal });
			}
			return;
		}
		const tool = viewer.tool;
		const styling = (MARKUP as readonly string[]).includes(tool) || tool === 'square' || tool === 'line' || tool === 'ink' || tool === 'note' || tool === 'freetext';
		const hint = tool === 'select';
		viewer.toolbar.classList.toggle('anyview-pdf-hint', hint);
		if (!styling || !canAnnotate()) {
			if (hint) setText(viewer.toolbar, '拖动可选择文字；点击批注可选中、移动或调整大小');
			return;
		}
		const bar = element(doc, 'div', { cls: 'anyview-pdf-propbar', parent: viewer.toolbar });
		bar.appendChild(element(doc, 'span', { cls: 'anyview-pdf-propbar-title', text: LABELS[tool] ?? tool }));
		colorControl(bar, color, (picked) => {
			color = picked;
			renderToolbar();
		});
		opacityControl(bar, opacity, (value) => {
			opacity = value;
			renderToolbar();
		});
	}

	async function replyTo(record: AnnotRecord): Promise<void> {
		const answer = await viewer.services.ask({
			title: '回复批注',
			fields: [{ name: 'contents', label: '回复', type: 'textarea', value: '' }],
		});
		const contents = String(answer?.contents ?? '').trim();
		if (!answer || !contents) return;
		const rect = record.rect;
		await create('回复', record.page, {
			subtype: 'text',
			rect: { x: rect.x + rect.width + 6, y: rect.y, width: 24, height: 24 },
			contents,
			reply: { to: record.ref, type: 'reply' },
		});
	}

	/** Deletes an annotation and the replies attached to it, in one transaction. */
	async function removeAnnotation(record: AnnotRecord): Promise<void> {
		const replies = viewer.annotations.filter((item) => {
			const other = recordOf(item);
			return other.reply?.to && annotKey(other.reply.to) === annotKey(record.ref);
		});
		const ok = await viewer.services.confirm({
			title: '删除批注',
			message: replies.length > 0 ? `这条批注有 ${replies.length} 条回复，会一并删除。` : '删除后可用撤销恢复。',
			okLabel: '删除',
			danger: true,
		});
		if (!ok) return;
		const ops = replies.map((item) => ({ type: 'annotations.delete' as const, ref: item.ref }));
		ops.push({ type: 'annotations.delete', ref: record.ref });
		await viewer.apply('删除批注', 'annotate', ops);
	}

	// ---- list panel ---------------------------------------------------------------

	function listItem(parent: HTMLElement, annotation: PdfAnnotation, reply: boolean): void {
		const record = recordOf(annotation);
		const page = viewer.pageIndexOf(record.page) + 1;
		const button = element(doc, 'button', {
			cls: 'anyview-pdf-list-item',
			attr: { type: 'button', 'data-annot': annotKey(record.ref), title: `第 ${page} 页` },
			parent,
		});
		button.classList.toggle('is-reply', reply);
		const dot = element(doc, 'span', { cls: 'anyview-pdf-list-dot', parent: button });
		dot.style.background = record.color ?? '#888888';
		button.appendChild(element(doc, 'span', { cls: 'anyview-pdf-list-kind', text: LABELS[record.subtype] ?? record.subtype }));
		button.appendChild(element(doc, 'span', { cls: 'anyview-pdf-list-text', text: (record.contents ?? '').slice(0, 60) }));
		button.appendChild(element(doc, 'span', { cls: 'anyview-pdf-list-page', text: `第 ${page} 页` }));
		button.addEventListener('click', () => locate(record.ref), { signal });
	}

	function buildPanel(body: HTMLElement): void {
		const shown = viewer.annotations.filter(isShown);
		if (shown.length === 0) {
			setText(body, '这份文件还没有批注');
			return;
		}
		const repliesOf = (parent: PdfAnnotRef): PdfAnnotation[] => shown.filter((item) => {
			const reply = recordOf(item).reply;
			return !!reply?.to && annotKey(reply.to) === annotKey(parent) && reply.type !== 'group';
		});
		const roots = shown.filter((item) => !recordOf(item).reply);
		for (const entry of viewer.pages) {
			const onPage = roots.filter((item) => samePage(recordOf(item).page, entry.ref));
			if (onPage.length === 0) continue;
			const group = element(doc, 'section', { cls: 'anyview-pdf-list-group', parent: body });
			setText(element(doc, 'h4', { parent: group }), `第 ${entry.index + 1} 页`);
			for (const root of onPage) {
				listItem(group, root, false);
				for (const reply of repliesOf(root.ref)) listItem(group, reply, true);
			}
		}
		highlightList();
	}

	viewer.registerPanel('annotations', buildPanel);

	function locate(ref: PdfAnnotRef): void {
		const annotation = findAnnotation(ref);
		if (!annotation) return;
		viewer.goToRef(recordOf(annotation).page);
		select(annotation);
	}

	// ---- wiring -------------------------------------------------------------------

	viewer.onReload(() => {
		syncHits();
		renderToolbar();
	});
	viewer.onPicture((ref) => syncHits(ref));
	viewer.onTool(() => renderToolbar());
	const onKeyDown = (event: KeyboardEvent): void => {
		if (!selected || !canAnnotate()) return;
		const target = event.target as HTMLElement | null;
		if (target?.closest('input, textarea, select, [contenteditable="true"]')) return;
		if (event.key === 'Delete' || event.key === 'Backspace') {
			event.preventDefault();
			void removeAnnotation(recordOf(selected));
		} else if (event.key === 'Escape') select(null);
	};
	doc.addEventListener('keydown', onKeyDown, { signal });
	signal.addEventListener('abort', () => removeOutline(), { once: true });

	return {
		selected: () => selected,
		locate,
		dispose() {
			removeOutline();
			doc.removeEventListener('keydown', onKeyDown);
		},
	};
}

function normalizeColor(color: string): string {
	return /^#[0-9a-f]{6}$/i.test(color) ? color : '#ffd54a';
}

function samePage(a: PageRef | undefined, b: PageRef | undefined): boolean {
	return !!a && !!b && a.objectNumber === b.objectNumber;
}
