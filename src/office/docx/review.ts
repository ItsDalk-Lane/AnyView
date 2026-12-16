/**
 * Review: the comments and the revisions of a document, as the plugin offers
 * them. A comment is put on the text that is selected; the engine anchors it
 * where the text is found once in its paragraph, and where it is not — the
 * text a paragraph holds twice, or a selection that crosses paragraphs — it
 * is written to the package by the range. What the engine has no way to do
 * with a comment — to change what it says, to reopen it, to take it away —
 * is done in the package too. Revisions are the engine's to resolve, at the
 * caret, one by one or all of them; what they are is read from the package,
 * as the engine does not tell.
 */
import type { DocxSelectionInfo } from '@betteroffice/docx-react';
import { AppError } from '../../core/contracts';
import { askDialog, confirmDialog } from '../../core/dialog';
import { clear, element, setText } from '../../core/dom';
import type { PackageView, WordDocument } from './word';
import type { WordTools } from './toolbar';
import type { WordOperationContext } from './operations';
import { NS, elementsIn, type XmlElement } from './package';
import { addComment, commentAnchors, commentsIn, removeComment, setCommentDone, setCommentText, shownTextOf, type CommentAt } from './comments';
import { countRevisions, revisionsIn, type RevisionAt } from './revisions';

/** A comment thread as the panel shows it: its first comment, its replies, and the text it is anchored to. */
export type Thread = { head: CommentAt; replies: CommentAt[]; anchors: string[] };

/** What the document's comments and revisions are, as the panel lists them. */
type Review = { threads: Thread[]; revisions: RevisionAt[] };

/** What a revision records, as it is said. */
const KIND_LABELS: Record<RevisionAt['kind'], string> = { insertion: '插入', deletion: '删除', replacement: '替换', moveFrom: '移出', moveTo: '移入', format: '格式', paragraphMark: '段落标记', row: '表格行', cell: '表格单元格' };

/** Where the caret is, with the paragraph it is in; refuses when it is in no paragraph of the document. */
async function caretIn(word: WordDocument): Promise<DocxSelectionInfo & { paraId: string }> {
	const info = await word.caret();
	if (!info?.paraId) throw new AppError('unsupported', '请先把光标放到段落里');
	return { ...info, paraId: info.paraId };
}

/** The paragraph of the package the editor names; refuses when the editor's paragraph is not in it. */
function paragraphAt(view: PackageView, paraId: string) {
	const at = view.paragraph(paraId);
	if (!at) throw new AppError('unsupported', '文档里找不到光标所在的段落；请把光标移到正文里再试');
	return at;
}

/** Whether a character is part of a word: a letter, a digit or an underscore in any script. */
const inWord = (character: string | undefined): boolean => character !== undefined && character !== '' && /[\p{L}\p{N}_]/u.test(character);

/** What a comment is put on: the text selected, or the word the caret is in when nothing is; with the offset where it begins in what the paragraph shows. Null when there is none. */
export type Anchor = { text: string; lines: string[]; from: number };

export function anchorOf(info: DocxSelectionInfo): Anchor | null {
	if (info.selectedText !== '') return { text: info.selectedText, lines: info.selectedText.split('\n'), from: info.before.length };
	let start = info.before.length;
	while (start > 0 && inWord(info.before.charAt(start - 1))) start -= 1;
	let end = 0;
	while (end < info.after.length && inWord(info.after.charAt(end))) end += 1;
	const word = info.before.slice(start) + info.after.slice(0, end);
	return word === '' ? null : { text: word, lines: [word], from: start };
}

/** How many times a text is found in another. */
function occurrences(text: string, part: string): number {
	if (part === '') return 0;
	let found = 0;
	for (let at = text.indexOf(part); at >= 0; at = text.indexOf(part, at + part.length)) found++;
	return found;
}

/** A date as it is told: the day and the time in this device's zone; what cannot be read is told as it is written. */
function told(date: string | null): string {
	if (!date) return '';
	const parsed = new Date(date);
	return Number.isNaN(parsed.getTime()) ? date : parsed.toLocaleString();
}

/** Puts a comment on the text that is selected, asking what it says. */
export async function newComment(word: WordDocument, tools: WordTools): Promise<void> {
	const info = await caretIn(word);
	const anchor = anchorOf(info);
	if (!anchor) throw new AppError('unsupported', '请先选中要评论的文字，或把光标放在一个词里');
	const shown = anchor.text.length > 40 ? anchor.text.slice(0, 40) + '…' : anchor.text;
	const answer = await askDialog(word.host, {
		title: '新建批注',
		message: `批注的文字：「${shown}」\n署名：${word.author}`,
		fields: [{ name: 'text', label: '批注内容', type: 'textarea', rows: 3, placeholder: '写下意见' }],
	});
	if (!answer) return;
	const text = String(answer.text ?? '').trim();
	if (text === '') throw new AppError('unsupported', '批注内容不能为空');
	// The engine anchors a comment by text that one paragraph holds once.
	if (anchor.lines.length === 1 && occurrences(info.paragraphText, anchor.text) === 1) {
		const id = await word.insertComment({ paraId: info.paraId, text, search: anchor.text });
		if (id !== null) {
			tools.say('已新建批注：' + shown);
			return;
		}
	}
	// Otherwise the comment is written by the range: where the selection is in what the paragraphs show.
	await word.operate('新建批注', (pkg, view) => {
		const start = paragraphAt(view, info.paraId);
		if (shownTextOf(start.element).text !== info.paragraphText) throw new AppError('unsupported', '这段文字里有无法按位置对应的内容（如域或特殊符号），请选中一段不重复的文字再试');
		const from = { paragraph: start.element, offset: anchor.from };
		let to: { paragraph: XmlElement; offset: number };
		if (anchor.lines.length === 1) to = { paragraph: start.element, offset: anchor.from + anchor.lines[0]!.length };
			else {
				// A selection across paragraphs ends in the paragraph as many further on as there are lines after the first, as far before that paragraph's end as the text the editor says follows the selection there.
				const doc = pkg.xml(start.part);
				const paragraphs = doc ? elementsIn(doc, NS.w, 'p') : [];
				const end = paragraphs[paragraphs.indexOf(start.element) + anchor.lines.length - 1];
				const shownEnd = end ? shownTextOf(end).text : '';
				const offset = shownEnd.length - info.after.length;
				const last = anchor.lines.at(-1)!;
				if (!end || offset < 0 || !shownEnd.endsWith(info.after) || !shownEnd.slice(0, offset).endsWith(last)) throw new AppError('unsupported', '选区跨过的段落无法按位置对应，请分段批注');
				to = { paragraph: end, offset };
			}
		addComment(pkg, { part: start.part, from, to }, { author: word.author, date: new Date().toISOString(), text });
		return { label: '新建批注' };
	});
	tools.say('已新建批注：' + shown);
}

/** The comments as threads, with the text each is anchored to, and the revisions, read from the package as it would be saved. */
async function reviewOf(word: WordDocument): Promise<Review> {
	return word.read((pkg) => {
		const all = commentsIn(pkg);
		return {
			threads: all
				.filter((one) => one.parent === null)
				.map((head) => ({ head, replies: all.filter((each) => each.parent === head.id), anchors: commentAnchors(pkg, head.id).map((each) => each.text) })),
			revisions: revisionsIn(pkg),
		};
	});
}

/** The list of comments and revisions beside the document, with what can be done to each; opened and closed by its control. */
export class ReviewPanel {
	private el: HTMLElement | null = null;
	private timer: number | null = null;
	private reading = false;
	private again = false;
	private watching: (() => void) | null = null;

	constructor(
		private readonly word: WordDocument,
		private readonly tools: WordTools,
	) {}

	get open(): boolean {
		return this.el !== null;
	}

	toggle(): void {
		if (this.el) this.close();
		else void this.show();
	}

	private async show(): Promise<void> {
		const doc = this.tools.el.ownerDocument;
		const el = element(doc, 'div', { cls: 'anyview-word-review', attr: { role: 'region', 'aria-label': '审阅面板' } });
		// The list stands beside the document, which keeps the rest of the width; nothing is taken from the document's height.
		const editor = this.tools.editorHost;
		editor.classList.add('anyview-word-reviewing');
		editor.appendChild(el);
		this.el = el;
		// From its first opening, the list follows the document: it is read again a moment after each change.
		this.watching ??= this.word.engine.onDocumentChange(() => this.soon());
		await this.refresh();
	}

	close(): void {
		this.stop();
		this.el?.remove();
		this.el = null;
		this.tools.editorHost.classList.remove('anyview-word-reviewing');
	}

	/** Reads the list again a moment after the document stops changing. */
	soon(): void {
		if (!this.el) return;
		this.stop();
		this.timer = window.setTimeout(() => {
			this.timer = null;
			void this.refresh();
		}, 700);
	}

	private stop(): void {
		if (this.timer !== null) window.clearTimeout(this.timer);
		this.timer = null;
	}

	/** Reads the comments and the revisions again and draws the list; a read asked for while one runs follows it. */
	async refresh(): Promise<void> {
		if (!this.el || this.word.busy) return;
		if (this.reading) {
			this.again = true;
			return;
		}
		this.reading = true;
		try {
			const review = await reviewOf(this.word);
			if (this.el) this.draw(review);
		} catch {
			// The document changed while it was read; it is read again when it has stopped changing.
		} finally {
			this.reading = false;
			if (this.again) {
				this.again = false;
				void this.refresh();
			}
		}
	}

	private draw(review: Review): void {
		const el = this.el;
		if (!el) return;
		clear(el);
		const doc = el.ownerDocument;
		const counts = countRevisions(review.revisions);
		const authors = [...new Set(review.revisions.map((one) => one.author))];
		const head = element(doc, 'div', { cls: 'anyview-word-review-head', parent: el });
		setText(
			element(doc, 'p', { parent: head }),
			`批注 ${review.threads.length} 条（已解决 ${review.threads.filter((one) => one.head.done).length} 条）· 修订 ${counts.total} 处（插入 ${counts.insertions}、删除 ${counts.deletions}、格式 ${counts.formats}、其他 ${counts.others}）` +
				(authors.length > 0 ? `，修订作者：${authors.join('、')}` : ''),
		);
		element(doc, 'button', { text: '关闭面板', cls: 'anyview-button', attr: { type: 'button' }, parent: head }).addEventListener('click', () => this.close());
		const comments = element(doc, 'section', { cls: 'anyview-word-review-section', attr: { 'aria-label': '批注' }, parent: el });
		setText(element(doc, 'h4', { parent: comments }), '批注');
		if (review.threads.length === 0) setText(element(doc, 'p', { cls: 'anyview-word-review-empty', parent: comments }), '没有批注。选中文字后点“新建批注”。');
		for (const thread of review.threads) comments.appendChild(this.commentItem(thread));
		const revisions = element(doc, 'section', { cls: 'anyview-word-review-section', attr: { 'aria-label': '修订' }, parent: el });
		setText(element(doc, 'h4', { parent: revisions }), '修订');
		if (review.revisions.length === 0) setText(element(doc, 'p', { cls: 'anyview-word-review-empty', parent: revisions }), '没有修订。');
		for (const one of review.revisions) revisions.appendChild(this.revisionItem(one));
	}

	/** A button of the panel; what it does is said in the status line, never thrown on, and the list is read again. */
	private button(parent: HTMLElement, label: string, run: () => Promise<void>, why?: string): void {
		const button = element(parent.ownerDocument, 'button', { text: label, cls: 'anyview-button anyview-word-review-action', attr: { type: 'button', ...(why ? { title: why } : {}) }, parent });
		button.addEventListener('click', () =>
			void this.tools.safe(async () => {
				await run();
				await this.refresh();
			}),
		);
	}

	/** One comment of a thread and what can be done to it. */
	private commentLine(item: HTMLElement, one: CommentAt, head: CommentAt, actions: Array<[string, () => Promise<void>, string?]>): HTMLElement {
		const doc = item.ownerDocument;
		const row = element(doc, 'div', { cls: 'anyview-word-review-comment', attr: { 'data-comment-id': String(one.id) }, parent: item });
		if (one.parent !== null) row.setAttribute('data-reply', 'true');
		setText(element(doc, 'div', { cls: 'anyview-word-review-meta', parent: row }), one.author + (one.date ? ' · ' + told(one.date) : '') + (one.id === head.id && head.done ? ' · 已解决' : ''));
		setText(element(doc, 'div', { cls: 'anyview-word-review-body', parent: row }), one.paragraphs.join('\n'));
		const buttons = element(doc, 'div', { cls: 'anyview-word-review-actions', parent: row });
		for (const [label, run, why] of actions) this.button(buttons, label, run, why);
		return row;
	}

	/** A thread: its first comment with the text it is anchored to, and its replies. */
	private commentItem(thread: Thread): HTMLElement {
		const { head, replies, anchors } = thread;
		const doc = this.tools.el.ownerDocument;
		const item = element(doc, 'article', { cls: 'anyview-word-review-item', attr: { 'data-comment-id': String(head.id), ...(head.done ? { 'data-done': 'true' } : {}) } });
		const first = this.commentLine(item, head, head, [
			['跳转', () => this.goTo(head.id), '在文档里选中这段文字'],
			['回复…', () => this.reply(head.id)],
			['编辑…', () => this.edit(head.id)],
			[head.done ? '重新打开' : '解决', () => this.resolve(head.id, !head.done)],
			['删除', () => this.remove(head.id, replies.length), '连同回复一起删除'],
		]);
		// What a comment is anchored to, as it is quoted: no more than 120 characters.
		const quoted = anchors.join(' … ').slice(0, 120);
		if (anchors.length > 0) setText(element(doc, 'blockquote', { cls: 'anyview-word-review-anchor', parent: first }), quoted);
		for (const one of replies) this.commentLine(item, one, head, [
			['跳转', () => this.goTo(one.id), '在文档里选中这段文字'],
			['编辑…', () => this.edit(one.id)],
			['删除', () => this.remove(one.id, 0)],
		]);
		return item;
	}

	/** One revision and what can be done to it. */
	private revisionItem(one: RevisionAt): HTMLElement {
		const doc = this.tools.el.ownerDocument;
		const item = element(doc, 'article', { cls: 'anyview-word-review-item', attr: { 'data-revision-id': String(one.id) } });
		setText(element(doc, 'div', { cls: 'anyview-word-review-meta', parent: item }), `${KIND_LABELS[one.kind]}${one.kind === 'format' ? '（' + one.detail + '）' : ''} · ${one.author}${one.date ? ' · ' + told(one.date) : ''}`);
		setText(element(doc, 'div', { cls: 'anyview-word-review-body', parent: item }), one.text === '' ? '（没有文字）' : one.text);
		const buttons = element(doc, 'div', { cls: 'anyview-word-review-actions', parent: item });
		this.button(buttons, '跳转', () => this.goToRevision(one));
		this.button(buttons, '接受', () => this.resolveRevision(one, true));
		this.button(buttons, '拒绝', () => this.resolveRevision(one, false));
		return item;
	}

	private async goTo(id: number): Promise<void> {
		if (!(await this.word.goToComment(id))) throw new AppError('unsupported', '这条批注在文档里的位置已经找不到');
	}

	private async goToRevision(one: RevisionAt): Promise<void> {
		if (!(await this.word.goToRevision(one))) throw new AppError('unsupported', '这条修订已经不在了');
	}

	private async reply(id: number): Promise<void> {
		const answer = await askDialog(this.word.host, { title: '回复批注', fields: [{ name: 'text', label: '回复', type: 'textarea', rows: 2 }] });
		if (!answer) return;
		const text = String(answer.text ?? '').trim();
		if (text === '') throw new AppError('unsupported', '回复不能为空');
		const added = await this.word.replyComment(id, text);
		if (added === null) throw new AppError('unsupported', '编辑器没有加上这条回复');
		this.tools.say('已回复批注');
	}

	private async edit(id: number): Promise<void> {
		const known = this.word.comments().find((one) => one.id === id);
		if (!known) throw new AppError('unsupported', '这条批注已经不在了');
		const answer = await askDialog(this.word.host, { title: '编辑批注', fields: [{ name: 'text', label: '批注内容', type: 'textarea', rows: 3, value: known.text }] });
		if (!answer) return;
		const text = String(answer.text ?? '').trim();
		if (text === '') throw new AppError('unsupported', '批注内容不能为空');
		await this.word.operate('编辑批注', (pkg) => {
			setCommentText(pkg, id, text);
			return { label: '编辑批注' };
		});
		this.tools.say('已修改批注');
	}

	private async resolve(id: number, done: boolean): Promise<void> {
		// Resolving is the engine's; reopening is written to the package, as the engine has no way to.
		if (done) await this.word.resolveComment(id);
		else {
			await this.word.operate('重新打开批注', (pkg) => {
				setCommentDone(pkg, id, false);
				return { label: '重新打开批注' };
			});
		}
		this.tools.say(done ? '已标记为解决' : '已重新打开批注');
	}

	private async remove(id: number, replies: number): Promise<void> {
		const agreed = await confirmDialog(this.word.host, { title: '删除批注', message: replies > 0 ? `这条批注的 ${replies} 条回复会一起删除。` : '这条批注会从文档里删除。', okLabel: '删除', danger: true });
		if (!agreed) return;
		await this.word.operate('删除批注', (pkg) => {
			removeComment(pkg, id);
			return { label: '删除批注' };
		});
		this.tools.say('已删除批注');
	}

	private async resolveRevision(one: RevisionAt, accept: boolean): Promise<void> {
		await this.word.resolveRevision(one, accept);
		this.tools.say(accept ? '已接受一处修订' : '已拒绝一处修订');
	}
}

/** Puts the controls of comments and revisions on the document's toolbar, with the panel that lists them. */
export function addReviewControls(context: WordOperationContext): void {
	const { word, tools } = context;
	if (word.readOnly) return;
	const writing = (): boolean => word.settings.mode !== 'viewing';
	const panel = new ReviewPanel(word, tools);
	const resolves = (id: 'reviewNext' | 'reviewPrevious' | 'reviewAccept' | 'reviewReject'): boolean => writing() && word.reviewReason(id) === null;
	const resolveAll =
		(accept: boolean) =>
		async (): Promise<void> => {
			const count = await word.resolveAllRevisions(accept);
			tools.say(`已${accept ? '接受' : '拒绝'} ${count} 处修订`);
		};
	tools.add({
		label: '批注与修订',
		items: [
			{ label: '新建批注', title: '给选中的文字加批注；没有选中时，给光标所在的词加', enabled: writing, run: () => newComment(word, tools) },
			{
				label: '审阅面板',
				title: '批注与修订的清单：跳转、回复、编辑、解决、重新打开、删除；接受或拒绝',
				enabled: () => !word.busy,
				run: () => {
					panel.toggle();
					tools.refresh();
				},
			},
			{ label: '上一处修订', title: '把光标移到上一处修订', enabled: () => resolves('reviewPrevious'), run: () => word.goThroughRevisions('previous') },
			{ label: '下一处修订', title: '把光标移到下一处修订', enabled: () => resolves('reviewNext'), run: () => word.goThroughRevisions('next') },
			{ label: '接受修订', title: '接受光标所在的修订', enabled: () => resolves('reviewAccept'), run: () => word.resolveRevisionAtCaret(true) },
			{ label: '拒绝修订', title: '拒绝光标所在的修订', enabled: () => resolves('reviewReject'), run: () => word.resolveRevisionAtCaret(false) },
			{ label: '全部接受', title: '接受文档里的每一处修订', enabled: () => resolves('reviewNext'), run: resolveAll(true) },
			{ label: '全部拒绝', title: '拒绝文档里的每一处修订', enabled: () => resolves('reviewNext'), run: resolveAll(false) },
		],
	});
}
