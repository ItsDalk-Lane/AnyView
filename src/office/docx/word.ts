/**
 * A Word document in the editor, with what the engine leaves out.
 *
 * The engine owns typing, formatting, tables, images, sections, comments and
 * revisions. What it has no way to do is done to the package itself: the
 * document is exported, changed as a tree of parts, checked, and loaded back
 * into the same editor. Every such operation is one step in a history that
 * reaches across those reloads, and what the engine lets drop is put back
 * whenever the document is saved.
 */
import type { DocxEditorRef, DocxSelectionInfo, SelectionState } from '@betteroffice/docx-react';
import { AppError } from '../../core/contracts';
import { DocxPackage, mainPartOf } from './package';
import { normalisePackage, type PackageNormalisation } from './normalize';
import { paragraphById, type ParagraphAt } from './paragraphs';
import { objectIndex, objectsInPackage, type ObjectKind } from './objects';
import { tableProblems } from './tables';
import { revisionsIn, type RevisionAt } from './revisions';
import { compareOoxml, inspectOoxml, type OoxmlInfo } from '../validate';

export type WordMode = 'editing' | 'suggesting' | 'viewing';

/** What an operation on the package says about its change. */
export type Operation = {
	/** One line for the history and for the user, as "替换图片". */
	label: string;
	/**
	 * The paragraph the caret goes to when the one it was in did not survive
	 * the operation: the cell that a merge made, or the row that is left.
	 */
	follow?: string;
	/**
	 * Parts the operation wrote itself that are not the engine's to keep, as
	 * the workbook a chart embeds. The check of a changed document holds the
	 * engine to what it did to unknown parts; these were changed on purpose.
	 */
	touches?: string[];
};

/** How an operation finds in the package what the editor shows: by the id the editor knows a paragraph by. */
export type PackageView = {
	/** The paragraph the editor names, as it is in the package; null when the editor's paragraph is not in it. */
	paragraph(paraId: string): ParagraphAt | null;
};

/** A change made to a package by an operation. Refuses with an AppError when it cannot be done; nothing is loaded then. */
export type PackageChange = (pkg: DocxPackage, view: PackageView) => Operation | Promise<Operation>;

export type WordDocumentOptions = {
	/** The document's element; the editor's shaded tree hangs in it. */
	host: HTMLElement;
	readOnly: boolean;
	signal: AbortSignal;
	/** The name comments and revisions are recorded under. */
	author: string;
	/** Called whenever the document is not the one that was opened, for the host's save state. */
	changed(): void;
	/** Says what the document is doing, and when it is doing nothing, for its own controls. */
	report(message: string): void;
};

/** A comment as the editor has it: the id the file gives it, who wrote it, what it says, the comment it answers, and whether its thread is resolved. */
export type CommentRead = { id: number; author: string; date: string | null; text: string; parentId: number | null; done: boolean };

/** The text of what a comment says, from the editor's own description of it. */
function commentText(content: unknown): string {
	const lines: string[] = [];
	const walk = (node: unknown): void => {
		if (Array.isArray(node)) {
			for (const one of node) walk(one);
			return;
		}
		if (!node || typeof node !== 'object') return;
		const one = node as { type?: string; text?: unknown; content?: unknown };
		if (one.type === 'text' && typeof one.text === 'string') lines.push(one.text);
		if (one.content !== undefined) walk(one.content);
	};
	walk(content);
	return lines.join('');
}

/** The settings of the editor the user changes from outside the engine. */
export class WordSettings {
	private modeValue: WordMode = 'editing';
	private listeners = new Set<() => void>();

	get mode(): WordMode {
		return this.modeValue;
	}

	set mode(mode: WordMode) {
		if (mode === this.modeValue) return;
		this.modeValue = mode;
		for (const listener of this.listeners) listener();
	}

	subscribe = (listener: () => void): (() => void) => {
		this.listeners.add(listener);
		return () => this.listeners.delete(listener);
	};

	snapshot = (): WordMode => this.modeValue;
}

/** Where the document was when an operation began, to be put back after the reload. */
type View = { page: number; zoom: number; selection: DocxSelectionInfo | null };

type Generation = { label: string; bytes: Uint8Array };

/** What the document asks of the engine's commands; the ids are the engine's own. */
type CommandStore = {
	execute(id: string, args: unknown): Promise<unknown>;
	getState(id: string, args?: unknown): { enabled: boolean; disabledReason?: { code: string } };
};

/** The engine's commands that walk the revisions and resolve one, at the caret or by the id the file gives it. */
type ReviewCommand = 'reviewNext' | 'reviewPrevious' | 'reviewAccept' | 'reviewReject';

/** Whether two readings of a revision are of the same one: what it records, where, by whom and when. */
const sameRevision = (one: RevisionAt, other: RevisionAt): boolean =>
	one.kind === other.kind &&
	one.detail === other.detail &&
	one.author === other.author &&
	one.date === other.date &&
	one.text === other.text &&
	one.part === other.part &&
	one.paraId === other.paraId;

/** How many documents the history keeps whole. Each is the package as the editor loaded it; an operation keeps two when the engine's own edits went before it. */
export const HISTORY_LIMIT = 16;

/** A modification an operation left in the document that the engine would let drop on a later save. */
export type Controlled = {
	/** Names the object it belongs to, as the part it changed. */
	key: string;
	/** Puts the change back; false when the object is no longer there. */
	apply(pkg: DocxPackage): boolean;
};

const nextFrame = (host: HTMLElement): Promise<void> =>
	new Promise((resolve) => {
		host.ownerDocument.defaultView?.requestAnimationFrame(() => resolve());
	});

/**
 * Puts the caret back where it was: the text the document shows is also in the
 * page as invisible text, so the place of the paragraph and offset in it can
 * be measured, and a pointer event there moves the caret as a tap would.
 */
export function placeCaret(shadow: ShadowRoot | null | undefined, paraId: string, offset: number): boolean {
	if (!shadow) return false;
	const paragraph = Array.from(shadow.querySelectorAll<HTMLElement>('.layout-paragraph')).find((one) => one.getAttribute('data-block-id') === paraId);
	if (!paragraph) return false;
	const page = paragraph.closest<HTMLElement>('.paged-editor__page');
	if (!page) return false;
	const walker = shadow.ownerDocument.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT);
	// The marker of a list item is in the page too, but not in the paragraph's text.
	const nextText = (): Node | null => {
		let found = walker.nextNode();
		while (found && (found.parentElement)?.closest('.layout-list-marker, .docx-deletion')) found = walker.nextNode();
		return found;
	};
	let remaining = offset;
	let node = nextText();
	while (node && remaining > (node.textContent?.length ?? 0)) {
		remaining -= node.textContent?.length ?? 0;
		node = nextText();
	}
	let rect: DOMRect;
	if (node) {
		const range = shadow.ownerDocument.createRange();
		range.setStart(node, remaining);
		range.setEnd(node, remaining);
		rect = range.getBoundingClientRect();
	} else {
		// A paragraph without text has a line of its own, where a tap finds it all the same.
		const line = Array.from(paragraph.querySelectorAll<HTMLElement>('.layout-run, .layout-mirror-structural-anchor')).find((one) => one.getBoundingClientRect().height > 0);
		if (!line) return false;
		rect = line.getBoundingClientRect();
	}
	if (rect.width === 0 && rect.height === 0) return false;
	const x = rect.x + 0.5;
	const y = rect.y + rect.height / 2;
	for (const type of ['pointerdown', 'mousedown', 'pointerup', 'mouseup', 'click']) {
		const EventClass = type.startsWith('pointer') ? PointerEvent : MouseEvent;
		page.dispatchEvent(new EventClass(type, { bubbles: true, cancelable: true, clientX: x, clientY: y, button: 0, buttons: type.endsWith('down') ? 1 : 0, pointerId: 1, pointerType: 'mouse', isPrimary: true }));
	}
	return true;
}

export class WordDocument {
	readonly settings = new WordSettings();
	private api: DocxEditorRef | null = null;
	private unsubscribe: (() => void) | null = null;
	private generations: Generation[] = [];
	private index = 0;
	private working = false;
	private settling = false;
	private disposed = false;
	private controlled: Controlled[] = [];

	constructor(private readonly options: WordDocumentOptions) {
		options.signal.addEventListener('abort', () => this.dispose(), { once: true });
	}

	/** The document as it was opened; the first of the history. */
	opened(bytes: Uint8Array): void {
		this.generations = [{ label: '打开', bytes: new Uint8Array(bytes) }];
		this.index = 0;
		void this.rememberObjects();
	}

	/** The engine's API, once the editor holds the document. */
	attach(api: DocxEditorRef): void {
		this.api = api;
		this.unsubscribe?.();
		this.unsubscribe = api.onDocumentChange(() => this.engineChanged());
		api.onSelectionChange?.((state) => {
			this.selection = state;
			void this.refreshCaret();
		});
		void this.rememberParagraphs();
	}

	/** What the editor last said of the caret, once its selection had settled; null when it is in no paragraph. */
	caretInfo: DocxSelectionInfo | null = null;
	private caretReads = 0;

	/** Reads where the caret is; a read that is answered after a newer one began is let go. */
	private async refreshCaret(): Promise<void> {
		const read = ++this.caretReads;
		const info = await this.api?.readSelectionInfo().catch(() => null);
		if (read !== this.caretReads || this.disposed) return;
		this.caretInfo = info ?? null;
		void this.trackObjects();
	}

	/** The pictures and charts of every paragraph the document has, by the id the editor knows the paragraph by. */
	private objects: Map<string, ObjectKind[]> = new Map();
	private reading = false;

	/** Reads the pictures and charts of the paragraphs of the document as it was last loaded. */
	private async rememberObjects(bytes = this.generations[this.index]?.bytes): Promise<void> {
		if (!bytes) return;
		const pkg = await DocxPackage.open(bytes).catch(() => null);
		if (pkg) this.objects = objectsInPackage(pkg);
	}

	/**
	 * A paragraph the engine made since the document was loaded is not among
	 * those the pictures and charts were read of: when the caret is in one
	 * that is not known and holds an object, the document is read again from
	 * what the engine would save, so that the object can be found.
	 */
	private async trackObjects(): Promise<void> {
		const info = this.caretInfo;
		if (this.reading || this.working || this.disposed || !this.api || !info?.paraId) return;
		if (!info.paragraphText.includes('\uFFFC') || this.objects.has(info.paraId)) return;
		this.reading = true;
		try {
			await this.rememberObjects(await this.exported());
		} catch {
			// The objects are read again when the caret moves next.
		} finally {
			this.reading = false;
		}
	}

	/** The pictures and charts of a paragraph, in their order, as the document was last read; null when the paragraph holds none or is not known. */
	objectsIn(paraId: string): ObjectKind[] | null {
		const objects = this.objects.get(paraId);
		return objects && objects.length > 0 ? objects : null;
	}

	/**
	 * The object of its paragraph the caret names: the one that is selected,
	 * or the one the caret stands right after, or the only one of the
	 * paragraph. Null when the caret names none.
	 */
	objectAt(info: DocxSelectionInfo | null = this.caretInfo): { kind: ObjectKind; index: number } | null {
		if (!info?.paraId) return null;
		const objects = this.objectsIn(info.paraId);
		if (!objects) return null;
		const index = objectIndex(info, objects.length);
		return index < 0 ? null : { kind: objects[index]!, index };
	}

	/**
	 * Reads the document as it would be saved, without changing it: what the
	 * reader returns from the package. It is the same package an operation
	 * would change, found the same way.
	 */
	async read<T>(reader: (pkg: DocxPackage, view: PackageView) => T | Promise<T>): Promise<T> {
		const names = await this.paragraphNames();
		const pkg = await DocxPackage.open(await this.exported());
		return reader(pkg, { paragraph: (paraId) => paragraphById(pkg, names.get(paraId) ?? paraId) });
	}

	/** The ids of every paragraph the document has had, to tell a paragraph made since from one brought back by undo or redo. */
	private seen = new Set<string>();
	private checking = false;

	/** Takes note of the paragraphs the document has now, so that none of them is taken for new. */
	private async rememberParagraphs(): Promise<void> {
		if (this.checking || this.disposed || !this.api) return;
		this.checking = true;
		try {
			await this.api.whenLayoutComplete({ timeoutMs: 15_000 }).catch(() => undefined);
			const read = await this.engine.readParagraphs({ view: 'accepted' }).catch(() => null);
			this.seen = new Set(read?.ok ? read.paragraphs.map((one) => one.paraId) : []);
		} catch {
			this.seen = new Set();
		} finally {
			this.checking = false;
		}
	}

	/**
	 * The engine leaves a paragraph made with Enter at the end of a list item
	 * without its numbering, and keeps the numbering of an item that was left
	 * empty. Word goes on with the list, and ends it on an empty item. So does
	 * the document here, with the engine's own list commands, as soon as the
	 * change that made the paragraph is in. A paragraph an undo or a redo
	 * brings back is known already, and is left to the history.
	 */
	private async continueLists(): Promise<void> {
		if (this.checking || this.disposed || !this.api || this.working || this.seen.size === 0) return;
		this.checking = true;
		try {
			for (let round = 0; round < 3; round++) {
				const api = this.engine;
				const commands: CommandStore = api.commands;
				const read = await api.readParagraphs({ view: 'accepted' }).catch(() => null);
				if (!read?.ok) return;
				const paragraphs = read.paragraphs;
				const fresh = paragraphs.filter((one) => !this.seen.has(one.paraId));
				for (const one of paragraphs) this.seen.add(one.paraId);
				if (fresh.length === 0) return;
				const caret = await api.readSelectionInfo().catch(() => null);
				let acted = false;
				for (const one of fresh) {
					const before = paragraphs[paragraphs.indexOf(one) - 1];
					if (!before || before.story !== one.story || !before.list) continue;
					const list = commands.execute.bind(commands, before.list.format === 'bullet' ? 'bulletList' : 'numberedList', null);
					// Enter at the end of an item that has text: the paragraph after it is the next item.
					if (!one.list && before.text !== '' && caret?.paraId === one.paraId) {
						await list();
						for (let level = 0; level < before.list.level; level++) await commands.execute('indent', null);
						acted = true;
						break;
					}
					// Enter on an item left empty: the list ends there, and the item is a plain paragraph again.
					if (one.text === '' && before.text === '' && placeCaret(this.shadow, before.paraId, 0)) {
						await list();
						placeCaret(this.shadow, one.paraId, 0);
						acted = true;
						break;
					}
				}
				if (!acted) return;
			}
		} catch {
			// The list is left as the engine made it; nothing of the text is at stake.
		} finally {
			this.checking = false;
		}
	}

	/** What the editor reports of the selection: whether there is one, and over how many paragraphs. */
	selection: SelectionState | null = null;

	/** Where the caret is, in the paragraph the editor names and at its offset; null when it is in no paragraph. */
	async caret(): Promise<DocxSelectionInfo | null> {
		return this.engine.readSelectionInfo().catch(() => null);
	}

	/** The comments as the editor has them. */
	comments(): CommentRead[] {
		return this.engine.getComments().map((one) => {
			const paragraphs = Array.isArray(one.content) ? one.content : [];
			return { id: one.id, author: one.author, date: one.date ?? null, text: paragraphs.map((paragraph) => commentText(paragraph)).join('\n'), parentId: one.parentId ?? null, done: one.done === true || one.status === 'resolved' };
		});
	}

	/**
	 * Inserts a comment on the text a paragraph holds once, as the engine
	 * does it. Null when the engine did not: the text is not found there, or
	 * is found more than once, or the editor is only viewed.
	 */
	async insertComment(options: { paraId: string; text: string; search: string }): Promise<number | null> {
		const id = await this.engine.insertComment({ ...options, author: this.author });
		return typeof id === 'number' ? id : null;
	}

	/** Adds a reply to a comment. Null when the editor is only viewed. */
	async replyComment(id: number, text: string): Promise<number | null> {
		const added = await this.engine.insertCommentReply(id, text, this.author);
		return typeof added === 'number' ? added : null;
	}

	/** Marks a thread resolved, and waits until the editor says it is. */
	async resolveComment(id: number): Promise<void> {
		this.engine.resolveComment(id);
		for (let waited = 0; waited < 30; waited++) {
			const one = this.comments().find((each) => each.id === id);
			if (one?.done) return;
			await new Promise((resolve) => {
				window.setTimeout(resolve, 100);
			});
		}
		throw new AppError('engine-unavailable', '编辑器没有把这条批注标为已解决');
	}

	/** Brings a comment's range into view and selects it; false when it is gone. */
	async goToComment(id: number): Promise<boolean> {
		return this.engine.scrollToComment(id);
	}

	/**
	 * Whether the engine knows a revision by the id the file gives it, so
	 * that it can be gone to and resolved by that id. A revision the
	 * document came with is known so a moment after the document is loaded;
	 * one made since has no such id until the document is loaded again.
	 */
	revisionKnown(id: number): boolean {
		if (this.working || this.disposed || !this.api) return false;
		const commands: CommandStore = this.api.commands;
		return commands.getState('reviewAccept', { revisionId: String(id) }).enabled;
	}

	/** Waits until the engine knows a revision, for as long as it is asked; says whether it does. */
	private async revisionKnownLater(id: number, rounds: number): Promise<boolean> {
		for (let round = 0; round < rounds; round++) {
			if (this.revisionKnown(id)) return true;
			await new Promise((resolve) => {
				window.setTimeout(resolve, 50);
			});
		}
		return this.revisionKnown(id);
	}

	/**
	 * Loads the document as it stands, as an operation does. The engine
	 * then knows every revision by the id the file gives it; one made since
	 * the document was loaded has none the engine can be asked for until
	 * then. The engine's own edits that went before are kept as a step of
	 * their own, so that one undo takes back what is resolved after this.
	 */
	private async reload(): Promise<void> {
		if (this.options.readOnly) throw new AppError('permission', '只读显示不能修改文档；请在标签页中打开后编辑');
		if (this.working) throw new AppError('engine-unavailable', '上一项操作还没有结束');
		this.working = true;
		this.settling = true;
		this.options.report('正在整理修订…');
		try {
			await this.engine.flushPendingInput();
			const view = await this.capture();
			const base = await this.prepared(await this.exported());
			const before = this.edited ? [{ label: '此前的编辑', bytes: base }] : [];
			await this.load(new Uint8Array(base));
			this.generations = [...this.generations.slice(0, this.index + 1), ...before];
			if (this.generations.length > HISTORY_LIMIT) this.generations = this.generations.slice(this.generations.length - HISTORY_LIMIT);
			this.index = this.generations.length - 1;
			await this.restore(view);
		} finally {
			this.settling = false;
			this.working = false;
			this.options.report('');
		}
	}

	/** Why the engine lets a review command not run now; null when it lets it. */
	reviewReason(id: ReviewCommand): string | null {
		if (this.working || this.disposed || !this.api) return 'editor-unavailable';
		const state = this.api.commands.getState(id);
		return state.enabled ? null : (state.disabledReason?.code ?? 'unsupported');
	}

	/** Waits until the engine lets a review command run, for as long as it is asked; says whether it does. */
	private async reviewAllows(id: ReviewCommand, rounds: number): Promise<boolean> {
		for (let round = 0; round < rounds; round++) {
			if (this.reviewReason(id) === null) return true;
			await new Promise((resolve) => {
				window.setTimeout(resolve, 50);
			});
		}
		return this.reviewReason(id) === null;
	}

	/** Runs one of the engine's review commands, at the caret or on the revision it names by the id the file gives it; refuses with the engine's reason when it did not do it. */
	async review(id: ReviewCommand, revisionId?: number): Promise<void> {
		const commands: CommandStore = this.engine.commands;
		const args = revisionId === undefined ? null : { revisionId: String(revisionId) };
		const run: () => Promise<unknown> = commands.execute.bind(commands, id, args);
		const result = (await run()) as { ok: boolean; failure?: { message?: string } } | undefined;
		if (!result || result.ok === false) throw new AppError('unsupported', result?.failure?.message ?? '编辑器没有完成这项修订操作');
	}

	/** Accepts or rejects the revision the caret is in. */
	resolveRevisionAtCaret(accept: boolean): Promise<void> {
		return this.review(accept ? 'reviewAccept' : 'reviewReject');
	}

	/** Brings the next or the previous revision to the caret. */
	async goThroughRevisions(direction: 'next' | 'previous'): Promise<void> {
		await this.review(direction === 'next' ? 'reviewNext' : 'reviewPrevious');
	}

	/**
	 * The id the file gives a revision now. One the document came with keeps
	 * its id; one made since the document was loaded is given an id only
	 * when the document is exported, and again at every export, so it is
	 * found by what it records. Null when there is no such revision.
	 */
	private async revisionIdNow(target: RevisionAt): Promise<number | null> {
		return this.read((pkg) => {
			const all = revisionsIn(pkg);
			const byId = all.find((one) => one.id === target.id);
			if (byId && sameRevision(byId, target)) return byId.id;
			return all.find((one) => sameRevision(one, target))?.id ?? null;
		});
	}

	/**
	 * Brings a revision into view and selects it; false when it is gone. A
	 * revision the engine cannot select, as a deletion nothing displays, has
	 * its paragraph brought into view instead.
	 */
	async goToRevision(target: RevisionAt): Promise<boolean> {
		let id = await this.revisionIdNow(target);
		if (id === null) return false;
		if (await this.engine.scrollToChange(id).catch(() => false)) return true;
		// The engine knows the revisions a document came with a moment after loading it; one made since is known by an id only once the document is loaded again.
		if (!(await this.revisionKnownLater(id, 12))) await this.reload();
		id = (await this.revisionIdNow(target)) ?? -1;
		if (id >= 0 && (await this.revisionKnownLater(id, 40)) && (await this.engine.scrollToChange(id).catch(() => false))) return true;
		if (!target.paraId) return false;
		return this.engine.scrollToParagraph(target.paraId).catch(() => false);
	}

	/**
	 * Accepts or rejects one revision: the engine resolves every place its
	 * id marks, whatever kind of change it records.
	 */
	async resolveRevision(target: RevisionAt, accept: boolean): Promise<void> {
		const resolve = accept ? 'reviewAccept' : 'reviewReject';
		let id = await this.revisionIdNow(target);
		// A revision made since the document was loaded is not known by any id until the document is loaded again, and then it is.
		if (id === null || !(await this.revisionKnownLater(id, 12))) {
			await this.reload();
			id = await this.revisionIdNow(target);
			if (id === null || !(await this.revisionKnownLater(id, 40))) throw new AppError('unsupported', '这条修订已经不在了');
		}
		await this.review(resolve, id);
	}

	/**
	 * Accepts or rejects every revision of the document, each by the id the
	 * file gives it; gives how many were resolved. The engine's own walk
	 * from one revision to the next leaves out a deletion nothing displays,
	 * so the revisions are taken from the file instead.
	 */
	async resolveAllRevisions(accept: boolean): Promise<number> {
		const ids = async (): Promise<number[]> => this.read((pkg) => revisionsIn(pkg).map((one) => one.id));
		let wanted = await ids();
		if (wanted.length > 0 && wanted.some((id) => !this.revisionKnown(id))) {
			await this.reload();
			wanted = await ids();
		}
		let resolved = 0;
		for (const id of wanted) {
			if (!(await this.revisionKnownLater(id, 12))) continue;
			await this.review(accept ? 'reviewAccept' : 'reviewReject', id);
			resolved++;
		}
		return resolved;
	}

	private engineChanged(): void {
		// An edit after going back in the history begins a new branch: what was ahead of it is let go.
		if (this.settling) return;
		this.edited = true;
		if (this.index < this.generations.length - 1) this.generations = this.generations.slice(0, this.index + 1);
		void this.continueLists();
	}

	/** Whether the engine made an edit since the document was last loaded: the document as it then stands is kept before an operation changes it. */
	private edited = false;

	get readOnly(): boolean {
		return this.options.readOnly;
	}

	/** The name comments and revisions are recorded under. */
	get author(): string {
		return this.options.author || '本地用户';
	}

	/** The document's element, where a question to the user is put. */
	get host(): HTMLElement {
		return this.options.host;
	}

	get busy(): boolean {
		return this.working;
	}

	/** The engine's API, once the editor holds the document. */
	get engine(): DocxEditorRef {
		if (this.disposed || !this.api) throw new AppError('engine-unavailable', '文档引擎尚未就绪');
		return this.api;
	}

	/** The engine holds the document and can be asked for it. */
	get engineReady(): boolean {
		return this.api !== null && !this.disposed;
	}

	get shadow(): ShadowRoot | null {
		return this.options.host.querySelector('.anyview-office-shadow-host')?.shadowRoot ?? null;
	}

	/** The pages of the document; 0 until it is laid out in full. */
	pageCount(): number {
		return this.api?.getTotalPages() ?? 0;
	}

	currentPage(): number {
		return this.api?.getCurrentPage() ?? 0;
	}

	zoom(): number {
		return this.api?.getZoom() ?? 1;
	}

	/** Shows the document at a scale; 1 is the size Word prints it. */
	setZoom(scale: number): void {
		if (!this.api) return;
		this.api.setZoom(Math.max(0.1, Math.min(5, scale)));
	}

	/**
	 * The scale at which the page in view is as wide as the space it is shown
	 * in. Zoom is how the page is shown: the document's own sizes are not touched.
	 */
	fitWidth(): boolean {
		const shadow = this.shadow;
		if (!shadow || !this.api) return false;
		const scroller = shadow.querySelector<HTMLElement>('.docx-editor__scroll-container');
		const pages = Array.from(shadow.querySelectorAll<HTMLElement>('.paged-editor__page'));
		if (!scroller || pages.length === 0) return false;
		const top = scroller.getBoundingClientRect().top;
		const inView = pages.find((one) => one.getBoundingClientRect().bottom > top) ?? pages[0]!;
		const shown = inView.getBoundingClientRect().width;
		const zoom = this.api.getZoom();
		if (shown <= 0 || zoom <= 0) return false;
		const style = shadow.ownerDocument.defaultView?.getComputedStyle(scroller);
		const spare = (parseFloat(style?.paddingLeft ?? '0') || 0) + (parseFloat(style?.paddingRight ?? '0') || 0) + 24;
		this.setZoom((scroller.clientWidth - spare) / (shown / zoom));
		return true;
	}

	/** Shows the page in view; resolves once the engine reports that page, or gives up waiting for it. */
	async goToPage(page: number): Promise<void> {
		const count = this.pageCount();
		const target = Math.max(1, Math.min(count || 1, Math.round(page)));
		this.engine.scrollToPage(target);
		for (let waited = 0; waited < 40 && this.api && this.api.getCurrentPage() !== target; waited++) {
			await new Promise((resolve) => {
				window.setTimeout(resolve, 50);
			});
		}
	}

	/**
	 * Changes the package with an operation. The document is exported, changed
	 * and checked, then loaded back with the caret and the page put where they
	 * were. When the change cannot be made or its result does not stand the
	 * check, nothing is loaded and the document is as it was.
	 */
	async operate(label: string, change: PackageChange): Promise<void> {
		if (this.options.readOnly) throw new AppError('permission', '只读显示不能修改文档；请在标签页中打开后编辑');
		const api = this.engine;
		if (this.working) throw new AppError('engine-unavailable', '上一项操作还没有结束');
		this.working = true;
		this.settling = true;
		this.options.report(`正在${label}…`);
		try {
			await api.flushPendingInput();
			const view = await this.capture();
			// How the editor's paragraphs are named in the package it exports, read before anything is changed.
			const names = await this.paragraphNames();
			const base = await this.exported();
			const pkg = await DocxPackage.open(base);
			const operation = await change(pkg, { paragraph: (paraId) => paragraphById(pkg, names.get(paraId) ?? paraId) });
			const bytes = await this.prepared(await this.checked(pkg, base, operation.touches ?? []));
			// The engine's own edits that went before the operation are kept as a step of their own, so that one undo takes back the operation alone.
			const before = this.edited ? [{ label: '此前的编辑', bytes: await this.prepared(base) }] : [];
			await this.load(bytes);
			this.generations = [...this.generations.slice(0, this.index + 1), ...before, { label: operation.label, bytes }];
			if (this.generations.length > HISTORY_LIMIT) this.generations = this.generations.slice(this.generations.length - HISTORY_LIMIT);
			this.index = this.generations.length - 1;
			await this.restore(view, operation.follow);
			this.options.changed();
		} finally {
			this.settling = false;
			this.working = false;
			this.options.report('');
		}
	}

	/**
	 * Undoes the last change: the engine's own last edit while it has one,
	 * and otherwise the operation before it, by loading the document as it
	 * stood then. False when there is nothing to undo.
	 */
	async undo(): Promise<boolean> {
		const api = this.engine;
		if (this.options.readOnly) throw new AppError('permission', '只读显示不能撤销');
		if (api.commands.getState('undo').enabled) {
			await api.commands.execute('undo', null);
			return true;
		}
		return this.step(-1);
	}

	async redo(): Promise<boolean> {
		const api = this.engine;
		if (this.options.readOnly) throw new AppError('permission', '只读显示不能重做');
		if (api.commands.getState('redo').enabled) {
			await api.commands.execute('redo', null);
			return true;
		}
		return this.step(1);
	}

	/** Whether the engine itself has an edit to take back or bring back; false while the document is busy. */
	private engineCan(id: 'undo' | 'redo'): boolean {
		if (this.working || this.disposed || !this.api) return false;
		try {
			return this.api.commands.getState(id).enabled;
		} catch {
			// Between a document going and the next one showing there is nothing to read yet.
			return false;
		}
	}

	/** Whether anything can be undone: the engine's own last edit, or else the operation before it. */
	canUndo(): boolean {
		return this.engineCan('undo') || this.canStep(-1);
	}

	canRedo(): boolean {
		return this.engineCan('redo') || this.canStep(1);
	}

	/** Whether a step back or ahead over an operation is possible, beyond what the engine itself can undo or redo. */
	canStep(direction: -1 | 1): boolean {
		if (this.working || !this.api) return false;
		if (direction < 0) return this.index > 0;
		return this.index + 1 < this.generations.length;
	}

	private async step(direction: -1 | 1): Promise<boolean> {
		if (this.working || !this.canStep(direction)) return false;
		const api = this.engine;
		const target = this.index + direction;
		this.working = true;
		this.settling = true;
		this.options.report(direction < 0 ? '正在撤销…' : '正在重做…');
		try {
			await api.flushPendingInput();
			const view = await this.capture();
			await this.load(this.generations[target]!.bytes);
			this.index = target;
			await this.restore(view);
			this.options.changed();
			return true;
		} finally {
			this.settling = false;
			this.working = false;
			this.options.report('');
		}
	}

	/** Keeps a change an operation made and puts it back at every save, for what the engine would let drop. */
	control(one: Controlled): void {
		this.controlled = this.controlled.filter((known) => known.key !== one.key);
		this.controlled.push(one);
	}

	/** Forgets a change kept for the saves; its object is gone or the engine keeps it itself. */
	release(key: string): void {
		this.controlled = this.controlled.filter((known) => known.key !== key);
	}

	/**
	 * The document as it will be on the disk: what the engine exports, with
	 * every paragraph given an id, the dates in Word's form, and what was kept
	 * for the saves put back. Says which parts differ from the engine's export,
	 * and what is wrong with a table's grid, for the host to tell the user.
	 */
	async export(): Promise<{ bytes: Uint8Array; parts: string[]; normalisation: PackageNormalisation; notes: string[] }> {
		if (this.working) throw new AppError('engine-unavailable', '一项操作还没有结束，现在不能保存');
		const raw = await this.exported();
		const pkg = await DocxPackage.open(raw);
		const before = new Map([...pkg.parts].map(([name, bytes]) => [name, bytes]));
		const normalisation = normalisePackage(pkg);
		for (const one of [...this.controlled]) {
			if (!one.apply(pkg)) this.controlled = this.controlled.filter((known) => known !== one);
		}
		const notes = tableProblems(pkg);
		const bytes = await pkg.bytes();
		const parts = [...pkg.parts].filter(([name, data]) => before.get(name) !== data).map(([name]) => name);
		return { bytes, parts, normalisation, notes };
	}

	private async exported(): Promise<Uint8Array> {
		const buffer = await this.engine.save();
		if (!buffer || buffer.byteLength === 0) throw new AppError('export-failed', '引擎没有导出文档');
		return new Uint8Array(buffer);
	}

	/**
	 * For each paragraph the editor names, the id it has in the package the
	 * editor exports: its own id when the package it was opened from gave it
	 * one, and otherwise the id the engine prepared, which appears on save.
	 */
	private async paragraphNames(): Promise<Map<string, string>> {
		const names = new Map<string, string>();
		const snapshot = await this.engine.getParagraphIdentities().catch(() => null);
		for (const one of snapshot?.paragraphs ?? []) {
			const paraId = one.session?.paraId;
			if (paraId && one.ooxmlParaId) names.set(paraId, one.ooxmlParaId);
		}
		return names;
	}

	private async capture(): Promise<View> {
		const api = this.engine;
		return { page: api.getCurrentPage(), zoom: api.getZoom(), selection: await api.readSelectionInfo().catch(() => null) };
	}

	/**
	 * The package as the editor is given it, and as the history keeps it:
	 * every paragraph with an id, and the dates in Word's form, as a saved
	 * file has them. A paragraph the engine loads without an id saves without
	 * one, and no operation could find it again.
	 */
	private async prepared(bytes: Uint8Array): Promise<Uint8Array> {
		const pkg = await DocxPackage.open(bytes);
		normalisePackage(pkg);
		return pkg.bytes();
	}

	private async load(bytes: Uint8Array): Promise<void> {
		const api = this.engine;
		// A copy: the engine takes the buffer it is given, and the history keeps its own.
		await api.loadDocumentBuffer(new Uint8Array(bytes));
		await api.whenLayoutComplete({ timeoutMs: 15_000 });
		this.edited = false;
		await Promise.all([this.rememberParagraphs(), this.rememberObjects(bytes)]);
	}

	/**
	 * Puts the document back where it was: the page and the zoom, and the
	 * caret where it was. A paragraph the operation took away sends the caret
	 * to the one the operation names instead, as the cell a merge made.
	 */
	private async restore(view: View, follow?: string): Promise<void> {
		const api = this.engine;
		if (view.zoom !== api.getZoom()) api.setZoom(view.zoom);
		api.scrollToPage(Math.min(view.page, api.getTotalPages() || 1));
		await nextFrame(this.options.host);
		const selection = view.selection;
		if (selection?.paraId) {
			try {
				await api.scrollToParagraph(selection.paraId);
				await nextFrame(this.options.host);
				if (placeCaret(this.shadow, selection.paraId, selection.before.length) || !follow) return;
			} catch {
				// The paragraph is gone; the page it was on is still shown.
			}
		}
		if (!follow) return;
		try {
			await api.scrollToParagraph(follow);
			await nextFrame(this.options.host);
			placeCaret(this.shadow, follow, 0);
		} catch {
			// The paragraph named is gone too; the page it was on is still shown.
		}
	}

	/** The package as a container, after the same check a saved file gets; refuses what does not stand it. The parts an operation wrote itself are not held against the engine. */
	private async checked(pkg: DocxPackage, base: Uint8Array, touches: string[]): Promise<Uint8Array> {
		mainPartOf(pkg);
		const bytes = await pkg.bytes();
		let before: OoxmlInfo;
		let after: OoxmlInfo;
		try {
			[before, after] = await Promise.all([inspectOoxml(base, 'docx'), inspectOoxml(bytes, 'docx')]);
		} catch (error) {
			throw new AppError('verify-failed', error instanceof Error ? error.message : '改过的文档无法重新打开');
		}
		const comparison = compareOoxml(before, after);
		const reasons = [...comparison.problems, ...comparison.unknownChanged.filter((name) => !touches.includes(name)).map((name) => `改动了无法确认的部件：${name}`)];
		if (reasons.length > 0) throw new AppError('verify-failed', reasons.join('；'));
		return bytes;
	}

	dispose(): void {
		if (this.disposed) return;
		this.disposed = true;
		this.unsubscribe?.();
		this.unsubscribe = null;
		this.api = null;
		this.generations = [];
	}
}
