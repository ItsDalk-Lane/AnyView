/**
 * Page management and the outline. Pages are addressed by their reference,
 * never by position: a reference survives reordering, so a page chosen in the
 * list is still the same page when the operation runs, and the page list is
 * read again after every structural change.
 *
 * Copying pages and inserting another PDF bring form fields along under new
 * names, so a copy never shares a value with the field it came from. Two
 * fields are linked only when the user deliberately renames one to the
 * other's name. Extraction and splitting write new files; the open document
 * is left as it is. Outline entries that are not page jumps are listed but
 * never run.
 */
import type { PageRef } from '@embedpdf/engine/portable';
import { AppError } from '../../core/contracts';
import { documentOf, element, setText } from '../../core/dom';
import {
	fieldWidgets,
	type PdfChangeOp,
	type PdfFieldRef,
	type PdfOutlineItem,
	type PdfPosition,
} from './types';
import { quarterTurn, refKey, type PdfViewer } from './viewer';

const THUMB_WIDTH = 96;
/** Thumbnails are drawn one after another; beyond this many pages the list shows numbers only. */
const MAX_THUMBNAILS = 200;
const MAX_SPLIT_FILES = 50;

export type PageLayer = {
	dispose(): void;
};

type OutlineNode = { item: PdfOutlineItem; children: OutlineNode[] };
type Affected = {
	bookmarks: number;
	links: number;
	annotations: number;
	/** Fields with a control on a deleted page. */
	fields: string[];
	/** Fields whose every control is on a deleted page: nothing would be left of them. */
	orphaned: PdfFieldRef[];
};

/** The page an outline entry jumps to; null for anything else (URL, named action). */
function pageTargetOf(item: PdfOutlineItem): PageRef | null {
	const target = item.target as { kind?: string; destination?: { page?: PageRef } } | null;
	if (target?.kind === 'goto' && target.destination?.page) return target.destination.page;
	return null;
}

/** The flat outline as a tree, by each item's parent reference. */
function outlineTree(items: PdfOutlineItem[]): OutlineNode[] {
	const nodes = new Map<string, OutlineNode>();
	const roots: OutlineNode[] = [];
	for (const item of items) {
		const node: OutlineNode = { item, children: [] };
		nodes.set(JSON.stringify(item.ref), node);
		const parent = item.parent ? nodes.get(JSON.stringify(item.parent)) : undefined;
		if (parent) parent.children.push(node);
		else roots.push(node);
	}
	return roots;
}

export function installPages(viewer: PdfViewer): PageLayer {
	const doc = documentOf(viewer.root);
	const signal = viewer.options.signal;
	const selection = new Set<string>();
	const thumbs = new Map<string, { url: string; revoke: () => void; key: string }>();
	let renderQueue: Promise<void> = Promise.resolve();
	let generation = 0;
	let disposed = false;

	const canAssemble = (): boolean => !viewer.readOnly && viewer.session.capabilities.canAssemble;
	const selectedEntries = () => viewer.pages.filter((entry) => selection.has(refKey(entry.ref)));
	/** Operations are anchored to the first selected page, or to the page on screen. */
	const anchor = (): PageRef | undefined => selectedEntries()[0]?.ref ?? viewer.pages[viewer.currentPage]?.ref;
	const fileStem = (): string => {
		const name = (viewer.options.filePath ?? 'document.pdf').split('/').pop() ?? 'document.pdf';
		return name.replace(/\.[^.]+$/, '') || 'document';
	};
	const folder = (): string => {
		const path = viewer.options.filePath ?? '';
		const cut = path.lastIndexOf('/');
		return cut > 0 ? `${path.slice(0, cut)}/` : '';
	};

	function releaseThumbs(): void {
		for (const thumb of thumbs.values()) thumb.revoke();
		thumbs.clear();
	}

	// ---- outline ------------------------------------------------------------------

	function outlineRow(parent: HTMLElement, node: OutlineNode, depth: number): void {
		const target = pageTargetOf(node.item);
		const row = element(doc, 'button', {
			cls: 'anyview-pdf-list-item anyview-pdf-outline-item',
			attr: { type: 'button', 'data-outline-depth': depth },
			parent,
		});
		row.style.paddingLeft = `${8 + depth * 14}px`;
		setText(row, node.item.title || '（无标题）');
		if (!target) {
			row.disabled = true;
			row.title = '这个目录项不是页内跳转，不会被执行';
		}
		row.addEventListener('click', () => {
			if (target) viewer.goToRef(target);
		}, { signal });
		for (const child of node.children) outlineRow(parent, child, depth + 1);
	}

	function buildOutline(body: HTMLElement): void {
		const roots = outlineTree(viewer.outline?.items ?? []);
		if (roots.length === 0) {
			setText(body, '这份文件没有目录。');
			return;
		}
		const list = element(doc, 'div', { cls: 'anyview-pdf-list', parent: body });
		for (const node of roots) outlineRow(list, node, 0);
	}
	viewer.registerPanel('outline', buildOutline);

	// ---- thumbnails ---------------------------------------------------------------

	function thumbKey(entry: { ref: PageRef; rotation: number }): string {
		return `${generation}:${entry.rotation}:${viewer.viewRotation}`;
	}

	/** Draws one thumbnail when its turn comes; a picture nobody waits for any more is dropped. */
	function requestThumb(index: number): void {
		renderQueue = renderQueue.then(async () => {
			if (disposed) return;
			const entry = viewer.pages[index];
			if (!entry) return;
			const keyOf = thumbKey(entry);
			const cached = thumbs.get(refKey(entry.ref));
			if (cached?.key === keyOf) return;
			const image = await viewer.session.doc().page(entry.ref).render.image({
				viewport: { kind: 'width', width: THUMB_WIDTH },
				rotation: viewer.displayRotation(entry),
				includeFormFields: true,
			});
			const object = await image.objectUrl();
			if (disposed || thumbKey(entry) !== keyOf) {
				object.revoke();
				return;
			}
			cached?.revoke();
			thumbs.set(refKey(entry.ref), { url: object.url, revoke: () => object.revoke(), key: keyOf });
			const img = viewer.panelHost.querySelector<HTMLImageElement>(`[data-thumb="${entry.ref.objectNumber}"] img`);
			if (img) img.src = object.url;
		}).catch(() => undefined);
	}

	// ---- panel --------------------------------------------------------------------

	function buildPanel(body: HTMLElement): void {
		const live = new Set(viewer.pages.map((entry) => refKey(entry.ref)));
		for (const key of [...selection]) if (!live.has(key)) selection.delete(key);
		if (!canAssemble()) {
			element(doc, 'p', { cls: 'anyview-pdf-notice', text: '这份文件不允许整理页面；可以查看缩略图和跳转。', parent: body });
		}
		const refreshers: Array<() => void> = [];
		const has = (): boolean => selectedEntries().length > 0;
		const tools = element(doc, 'div', { cls: 'anyview-pdf-panel-actions anyview-pdf-page-actions', parent: body });
		const button = (label: string, hint: string, run: () => void | Promise<unknown>, enabled: () => boolean): void => {
			const node = element(doc, 'button', {
				text: label,
				cls: 'anyview-button',
				attr: { type: 'button', title: hint, 'data-page-action': label },
				parent: tools,
			});
			// Through the viewer, so a failed action is reported instead of left as an unhandled rejection.
			node.addEventListener('click', () => void viewer.run(label, async () => run()), { signal });
			const refresh = (): void => {
				node.disabled = !enabled();
			};
			refreshers.push(refresh);
			refresh();
		};
		button('上移', '把所选页往前移一位', () => moveSelected(-1), () => canAssemble() && has());
		button('下移', '把所选页往后移一位', () => moveSelected(1), () => canAssemble() && has());
		button('左转90°', '改变文件里所选页面的方向', () => rotateSelected(-90), () => canAssemble() && has());
		button('右转90°', '改变文件里所选页面的方向', () => rotateSelected(90), () => canAssemble() && has());
		button('复制', '复制所选页；带入的表单字段会自动改名', () => copySelected(), () => canAssemble() && has());
		button('插入空白页', '插入一页或多页空白页', () => insertBlank(), () => canAssemble() && viewer.pages.length > 0);
		button('插入PDF', '把库内另一个 PDF 的页面接进来', () => insertPdf(), () => canAssemble() && !!viewer.services.pickFile && viewer.pages.length > 0);
		button('删除', '删除所选页', () => deleteSelected(), () => canAssemble() && has() && selectedEntries().length < viewer.pages.length);
		button('提取为新文件', '把所选页写入一个新文件，本文档不变', () => extractSelected(), () => has() && !!viewer.services.createFile);
		button('拆分', '把文档拆成新文件，本文档不变', () => split(), () => viewer.pages.length > 1 && !!viewer.services.createFile);

		const tip = element(doc, 'p', { cls: 'anyview-pdf-muted', parent: body });
		const updateTip = (): void => {
			const count = selectedEntries().length;
			setText(tip, count === 0
				? `共 ${viewer.pages.length} 页。勾选缩略图可整页操作；拖动缩略图可重排。`
				: `已选 ${count} 页：第 ${selectedEntries().map((entry) => entry.index + 1).join('、')} 页。`);
		};
		updateTip();
		const refresh = (): void => {
			for (const run of refreshers) run();
			updateTip();
		};

		const list = element(doc, 'div', { cls: 'anyview-pdf-thumbs', parent: body });
		let dragging: string | null = null;
		viewer.pages.forEach((entry, index) => {
			const key = refKey(entry.ref);
			const row = element(doc, 'div', {
				cls: 'anyview-pdf-thumb',
				attr: { draggable: canAssemble() ? 'true' : 'false', 'data-thumb': entry.ref.objectNumber, 'data-page-index': index },
				parent: list,
			});
			row.classList.toggle('is-current', index === viewer.currentPage);
			row.classList.toggle('is-selected', selection.has(key));
			const box = element(doc, 'input', { cls: 'anyview-pdf-thumb-check', attr: { type: 'checkbox', 'aria-label': `选择第 ${index + 1} 页` }, parent: row });
			box.checked = selection.has(key);
			box.addEventListener('click', (event) => event.stopPropagation(), { signal });
			box.addEventListener('change', () => {
				if (box.checked) selection.add(key);
				else selection.delete(key);
				row.classList.toggle('is-selected', box.checked);
				refresh();
			}, { signal });
			const open = element(doc, 'button', { cls: 'anyview-pdf-thumb-open', attr: { type: 'button', title: `第 ${index + 1} 页` }, parent: row });
			const img = element(doc, 'img', { attr: { alt: `第 ${index + 1} 页`, draggable: 'false' }, parent: open });
			const cached = thumbs.get(key);
			if (cached) img.src = cached.url;
			open.appendChild(element(doc, 'span', { cls: 'anyview-pdf-thumb-label', text: String(index + 1) }));
			if (entry.label) open.appendChild(element(doc, 'span', { cls: 'anyview-pdf-thumb-page-label', text: entry.label }));
			open.addEventListener('click', () => viewer.goToPage(index), { signal });
			if (index < MAX_THUMBNAILS) void requestThumb(index);
			row.addEventListener('dragstart', (event) => {
				if (!canAssemble()) return;
				// Dragging an unselected page makes it the only selected page.
				if (!selection.has(key)) {
					selection.clear();
					selection.add(key);
					for (const other of Array.from(list.querySelectorAll<HTMLElement>('.anyview-pdf-thumb'))) {
						const check = other.querySelector<HTMLInputElement>('.anyview-pdf-thumb-check');
						if (check) check.checked = other === row;
						other.classList.toggle('is-selected', other === row);
					}
					refresh();
				}
				dragging = key;
				if (event.dataTransfer) {
					event.dataTransfer.setData('text/plain', key);
					event.dataTransfer.effectAllowed = 'move';
				}
			}, { signal });
			row.addEventListener('dragover', (event) => {
				if (!dragging || selection.has(key)) return;
				event.preventDefault();
				row.classList.add('is-drop-target');
			}, { signal });
			row.addEventListener('dragleave', () => row.classList.remove('is-drop-target'), { signal });
			row.addEventListener('drop', (event) => {
				event.preventDefault();
				row.classList.remove('is-drop-target');
				if (!dragging) return;
				dragging = null;
				void dropOn(entry.ref);
			}, { signal });
			row.addEventListener('dragend', () => {
				dragging = null;
				for (const node of Array.from(list.querySelectorAll('.is-drop-target'))) node.classList.remove('is-drop-target');
			}, { signal });
		});
		if (viewer.pages.length > MAX_THUMBNAILS) {
			element(doc, 'p', { cls: 'anyview-pdf-muted', text: `页面较多，只为前 ${MAX_THUMBNAILS} 页绘制缩略图。`, parent: body });
		}
	}
	viewer.registerPanel('pages', buildPanel);

	// ---- operations ---------------------------------------------------------------

	/** Moves the selected pages one step; pages moving together are not stepped through each other. */
	async function moveSelected(direction: -1 | 1): Promise<void> {
		const order = [...viewer.pages];
		const chosen = new Set(selectedEntries().map((entry) => refKey(entry.ref)));
		const indices = order.map((entry, index) => (chosen.has(refKey(entry.ref)) ? index : -1)).filter((index) => index >= 0);
		// Upward moves run top-down and downward moves bottom-up, so earlier steps make room for later ones.
		const steps = direction < 0 ? indices : indices.reverse();
		const ops: PdfChangeOp[] = [];
		for (const index of steps) {
			const entry = order[index];
			const neighbour = order[index + direction];
			if (!entry || !neighbour || chosen.has(refKey(neighbour.ref))) continue;
			ops.push({
				type: 'pages.reorder',
				pages: [entry.ref],
				position: direction < 0 ? { before: neighbour.ref } : { after: neighbour.ref },
			});
		}
		if (ops.length > 0) await viewer.apply('移动页面', 'pages', ops);
	}

	async function rotateSelected(degrees: number): Promise<void> {
		const byResult = new Map<number, PageRef[]>();
		for (const entry of selectedEntries()) {
			const result = quarterTurn(entry.rotation + degrees);
			byResult.set(result, [...(byResult.get(result) ?? []), entry.ref]);
		}
		const ops: PdfChangeOp[] = [...byResult].map(([rotation, pages]) => ({
			type: 'pages.rotate',
			pages,
			rotation: rotation as 0 | 90 | 180 | 270,
		}));
		if (ops.length > 0) await viewer.apply('旋转页面', 'pages', ops);
	}

	const whereOptions = (): Array<{ label: string; value: string }> => {
		const options: Array<{ label: string; value: string }> = [];
		if (anchor()) options.push({ label: '所选页之前', value: 'before' }, { label: '所选页之后', value: 'after' });
		options.push({ label: '最前面', value: 'start' }, { label: '最后面', value: 'end' });
		return options;
	};

	function positionFrom(choice: string): PdfPosition {
		const anchorRef = anchor();
		if (choice === 'before' && anchorRef) return { before: anchorRef };
		if (choice === 'after' && anchorRef) return { after: anchorRef };
		return choice === 'start' ? 'start' : 'end';
	}

	async function insertBlank(): Promise<void> {
		const anchorRef = anchor() ?? viewer.pages[0]?.ref;
		const base = (anchorRef ? viewer.entryOf(anchorRef) : undefined) ?? viewer.pages[0];
		const answer = await viewer.services.ask({
			title: '插入空白页',
			fields: [
				{ name: 'width', label: '宽度（磅）', type: 'number', value: Math.round(base?.width ?? 595), min: 72, max: 14400, step: 1 },
				{ name: 'height', label: '高度（磅）', type: 'number', value: Math.round(base?.height ?? 842), min: 72, max: 14400, step: 1 },
				{ name: 'count', label: '页数', type: 'number', value: 1, min: 1, max: 50, step: 1 },
				{ name: 'where', label: '插入位置', type: 'select', value: 'after', options: whereOptions() },
			],
		});
		if (!answer) return;
		const size = { width: Math.round(Number(answer.width)), height: Math.round(Number(answer.height)) };
		const count = Math.trunc(Number(answer.count));
		if (!(size.width >= 72 && size.width <= 14400 && size.height >= 72 && size.height <= 14400) || !(count >= 1 && count <= 50)) {
			viewer.options.warn('空白页的尺寸或页数不合法');
			return;
		}
		await viewer.apply('插入空白页', 'pages', [{
			type: 'pages.insertBlank',
			spec: { size, count },
			position: positionFrom(String(answer.where ?? 'end')),
		}]);
	}

	async function insertPdf(): Promise<void> {
		const pick = viewer.services.pickFile;
		if (!pick) return;
		const file = await pick(['pdf'], '选择要插入的 PDF');
		if (!file) return;
		// The file is opened and closed on its own first: what cannot be read here is not inserted.
		let pageCount = 0;
		try {
			const probe = await viewer.session.engine.open({ kind: 'bytes', bytes: file.bytes.slice(0) });
			try {
				if (probe.security.state.encryption.requiresPassword === true) {
					throw new AppError('encrypted', '不支持插入需要打开密码的 PDF');
				}
				pageCount = (await probe.pages.list()).pageCount;
			} finally {
				await probe.close();
			}
		} catch (error) {
			viewer.options.warn(`这个文件不能作为 PDF 插入：${error instanceof Error ? error.message : String(error)}`);
			return;
		}
		const answer = await viewer.services.ask({
			title: '插入PDF',
			message: `${file.path} 共 ${pageCount} 页。插入页面上的表单字段会自动改名，不与现有字段联动。`,
			fields: [{ name: 'where', label: '插入位置', type: 'select', value: 'end', options: whereOptions() }],
		});
		if (!answer) return;
		await viewer.apply('插入PDF', 'pages', [{
			type: 'pages.insert',
			source: file.bytes.slice(0),
			position: positionFrom(String(answer.where ?? 'end')),
		}]);
	}

	async function copySelected(): Promise<void> {
		const refs = selectedEntries().map((entry) => entry.ref);
		if (refs.length === 0) return;
		const ok = await viewer.services.confirm({
			title: '复制页面',
			message: `将在最后追加这 ${refs.length} 页的副本。副本上的表单字段会自动改名，与原字段互不联动；要联动可把副本字段改成与原字段相同的名称。`,
			okLabel: '复制',
		});
		if (ok) await viewer.apply('复制页面', 'pages', [{ type: 'pages.copy', pages: refs, position: 'end' }]);
	}

	/** Drops the selected pages relative to an unselected one, in one transaction. */
	async function dropOn(target: PageRef): Promise<void> {
		const order = viewer.pages.map((entry) => entry.ref);
		const moving = selectedEntries().map((entry) => entry.ref);
		if (moving.length === 0 || moving.some((ref) => refKey(ref) === refKey(target))) return;
		const firstMoving = Math.min(...moving.map((ref) => order.findIndex((other) => refKey(other) === refKey(ref))));
		const targetIndex = order.findIndex((other) => refKey(other) === refKey(target));
		const position: PdfPosition = targetIndex > firstMoving ? { before: target } : { after: target };
		await viewer.apply('重排页面', 'pages', [{ type: 'pages.reorder', pages: moving, position }]);
	}

	/** What deleting these pages takes with them. */
	function affectedBy(refs: PageRef[]): Affected {
		const doomed = new Set(refs.map(refKey));
		const hit = (ref: PageRef | null | undefined): boolean => !!ref && doomed.has(refKey(ref));
		let bookmarks = 0;
		const walk = (nodes: OutlineNode[]): void => {
			for (const node of nodes) {
				if (hit(pageTargetOf(node.item))) bookmarks++;
				walk(node.children);
			}
		};
		walk(outlineTree(viewer.outline?.items ?? []));
		let links = 0;
		let annotations = 0;
		for (const annotation of viewer.annotations) {
			const record = annotation as unknown as {
				subtype: string;
				page: PageRef;
				target?: { kind?: string; destination?: { page?: PageRef } };
			};
			const pointsThere = record.target?.kind === 'goto' && hit(record.target.destination?.page);
			if (record.subtype === 'link') {
				if (hit(record.page) || pointsThere) links++;
			} else if (hit(record.page)) {
				annotations++;
			}
		}
		const fields: string[] = [];
		const orphaned: PdfFieldRef[] = [];
		for (const field of viewer.forms?.fields ?? []) {
			const widgets = fieldWidgets(field);
			if (widgets.length === 0 || !widgets.some((widget) => hit(widget.page))) continue;
			fields.push(field.name);
			if (widgets.every((widget) => hit(widget.page))) orphaned.push(field.ref);
		}
		return { bookmarks, links, annotations, fields, orphaned };
	}

	async function deleteSelected(): Promise<void> {
		const entries = selectedEntries();
		if (entries.length === 0) return;
		if (entries.length >= viewer.pages.length) {
			viewer.options.warn('不能删除全部页面：文件至少要保留一页');
			return;
		}
		const affected = affectedBy(entries.map((entry) => entry.ref));
		const lines = [`将删除第 ${entries.map((entry) => entry.index + 1).join('、')} 页。`];
		if (affected.bookmarks > 0) lines.push(`${affected.bookmarks} 个书签的目标页在被删除的页面中，这些书签将失效。`);
		if (affected.links > 0) lines.push(`${affected.links} 个链接会随页面删除或失去目标。`);
		if (affected.annotations > 0) lines.push(`${affected.annotations} 条批注会被删除。`);
		if (affected.fields.length > 0) {
			const removed = viewer.session.capabilities.canModifyForms ? '将随页面一并删除' : '会失去控件';
			lines.push(`表单字段 ${affected.fields.join('、')} ${removed}。`);
		}
		lines.push('可用撤销恢复。');
		const ok = await viewer.services.confirm({ title: '删除页面', message: lines.join(' '), okLabel: '删除', danger: true });
		if (!ok) return;
		const refs = entries.map((entry) => entry.ref);
		// A field all of whose controls go with the pages is deleted in the same
		// step, so it does not linger in the form without anywhere to appear.
		const ops: PdfChangeOp[] = [{ type: 'pages.delete', pages: refs }];
		if (viewer.session.capabilities.canModifyForms) {
			for (const field of affected.orphaned) ops.push({ type: 'forms.delete', field });
		}
		if (ops.length === 1 || await viewer.apply('删除页面', 'pages', ops)) return;
		// The form could not be changed along with the pages; the pages still go.
		await viewer.apply('删除页面', 'pages', [ops[0]!]);
	}

	function normalizePath(path: string): string {
		return path.split('/').map((part) => part.trim()).filter((part) => part && part !== '.' && part !== '..').join('/');
	}

	/** Writes a new file, asking again when the name is taken; resolves the path written, or null. */
	async function writeNewFile(path: string, bytes: Uint8Array): Promise<string | null> {
		const create = viewer.services.createFile;
		if (!create) return null;
		let candidate = path;
		for (let attempt = 0; attempt < 4; attempt++) {
			try {
				const written = await create(candidate, bytes);
				return written;
			} catch (error) {
				if (attempt === 3) {
					viewer.setStatus(`写入新文件失败：${error instanceof Error ? error.message : String(error)}`, 'error');
					return null;
				}
				const answer = await viewer.services.ask({
					title: '换一个文件名',
					message: `无法写入 ${candidate}：${error instanceof Error ? error.message : String(error)}`,
					fields: [{ name: 'path', label: '新文件路径', type: 'text', value: `${candidate.slice(0, Math.max(0, candidate.length - 4))}-副本.pdf` }],
				});
				candidate = normalizePath(String(answer?.path ?? ''));
				if (!answer || !candidate) return null;
			}
		}
		return null;
	}

	async function extractSelected(): Promise<void> {
		const entries = selectedEntries();
		if (entries.length === 0) return;
		const name = entries.length === 1 ? `${fileStem()}-第${(entries[0]?.index ?? 0) + 1}页.pdf` : `${fileStem()}-提取${entries.length}页.pdf`;
		const answer = await viewer.services.ask({
			title: '提取为新文件',
			message: '新文件只包含所选页面及其批注、表单；本文档不变。',
			fields: [{ name: 'path', label: '新文件路径', type: 'text', value: `${folder()}${name}` }],
		});
		const path = normalizePath(String(answer?.path ?? ''));
		if (!answer || !path) return;
		const refs = entries.map((entry) => entry.ref);
		const bytes = await viewer.run('提取页面', () => viewer.session.doc().pages.extract(refs));
		const written = bytes ? await writeNewFile(path, bytes) : null;
		if (written) viewer.setStatus(`已写入 ${written}`, 'success');
	}

	async function split(): Promise<void> {
		const pages = viewer.pages;
		if (pages.length < 2) return;
		const answer = await viewer.services.ask({
			title: '拆分文档',
			message: '拆分结果写成新文件；本文档不变。',
			fields: [
				{
					name: 'mode',
					label: '拆分方式',
					type: 'select',
					value: 'range',
					options: [{ label: '从第 N 页之后分成两份', value: 'range' }, { label: '每页一个文件', value: 'each' }],
				},
				{ name: 'at', label: 'N（从第 N 页之后分开）', type: 'number', value: Math.max(1, Math.ceil(pages.length / 2) - 1), min: 1, max: pages.length - 1, step: 1 },
			],
		});
		if (!answer) return;
		let parts: PageRef[][];
		if (answer.mode === 'each') {
			if (pages.length > MAX_SPLIT_FILES) {
				viewer.options.warn(`页数超过 ${MAX_SPLIT_FILES}，请改用“从第 N 页之后分成两份”`);
				return;
			}
			parts = pages.map((entry) => [entry.ref]);
		} else {
			const at = Math.trunc(Number(answer.at));
			if (!(at >= 1 && at < pages.length)) {
				viewer.options.warn('拆分位置要在第 1 页之后、最后一页之前');
				return;
			}
			parts = [pages.slice(0, at).map((entry) => entry.ref), pages.slice(at).map((entry) => entry.ref)];
		}
		let written = 0;
		for (const part of parts) {
			const bytes = await viewer.run('拆分文档', () => viewer.session.doc().pages.extract(part));
			const target = await (bytes ? writeNewFile(`${folder()}${fileStem()}-拆分-${written + 1}.pdf`, bytes) : Promise.resolve(null));
			if (!target) return;
			written++;
		}
		viewer.setStatus(`已拆分为 ${written} 个新文件`, 'success');
	}

	// ---- wiring -------------------------------------------------------------------

	viewer.onReload(() => {
		generation++;
		if (viewer.panel !== 'pages') return;
		// The list was rebuilt; refresh the thumbnails of pages whose picture changed.
		for (const row of Array.from(viewer.panelHost.querySelectorAll<HTMLElement>('.anyview-pdf-thumb'))) requestThumb(Number(row.dataset.pageIndex));
	});
	function dispose(): void {
		disposed = true;
		releaseThumbs();
	}
	signal.addEventListener('abort', dispose, { once: true });

	return { dispose };
}
