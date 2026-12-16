/**
 * A presentation as a tab shows it: the engine that edits its slides, and what the engine cannot do, done in the file itself.
 *
 * Adding, copying, moving and taking away slides and writing their notes are the engine's own, and stay in its history; so are choosing an
 * object, moving it, setting its fill and its order, and every edit of its text. Hiding a slide, and taking one away that a section, a custom
 * show or a link on another slide still names, are made in the package after the engine has written it, and the changed file is opened in the
 * engine in place of the old one, so that what the user sees is what the file holds — as are putting objects in a group and taking them out,
 * turning them, copying and pasting them, taking them away cleanly, and what is set in their own parts: their text, bullets, the spacing of
 * their lines, the see-through of a fill, the crop of a picture, the cells of a table. Each such change keeps the file as it was before it, so
 * that it can be undone across the reopening, where the engine's own history ends; the engine's own edits that went before are kept as a step
 * of their own, so that one undo takes back the change alone.
 */
import type { PptxAsyncEditorApi } from '@betteroffice/pptx-react';
import type { PptxReadResult, ShapeSnapshot, SlideSnapshot } from '@betteroffice/pptx';
import { AppError } from '../../core/contracts';
import { DocxPackage } from '../docx/package';
import { compareOoxml, inspectOoxml } from '../validate';
import { DeckView } from './plugin';
import { cropPictureIn, type Crop, duplicateIn, groupIn, type Order, mergeCellsIn, pasteInto, removeShapesIn, reorderIn, replacePictureIn, type Bullet, setBulletIn, setFillAlphaIn, setLineSpacingIn, setRotationIn, setTableStyleIn, setTextIn, slideSizeIn, type Cell, type TableStyle, ungroupIn } from './shapes';
import { addMasterPictureIn, copyMasterIn, inheritanceIn, layoutChangeIn, mastersIn, resetSlideIn, setHolderBoxIn, setLayoutIn, setMasterBackgroundIn, setMasterTextIn, setThemeFontsIn, type Inheritance, type LayoutChange, type MasterCopy, type MasterRecord, type Place, type Placeholder, themeIn, type LayoutRecord, type Theme } from './masters';
import { castIn, type Cast, type Pixels } from './playback';
import { deckProblems, linksToSlide, removeSlideIn, setSlideHidden, slidesIn, type SlideLinks } from './slides';
import { addEffectIn, effectName, effectsIn, moveEffectIn, removeEffectIn, setTransitionIn, transitionIn, transitionName, unknownIn, updateEffectIn, type EffectChange, type EffectDraft, type EffectRecord, type TransitionRecord } from './timing';

/** A slide as the deck is edited: the engine's id of it, where the user counts it, and what the file says of it. */
export type DeckSlide = {
	/** The engine's id of the slide; it stays with the slide while the deck is open, through moving, copying, undoing and redoing. */
	id: string;
	/** Where the user counts the slide, from 1; a hidden slide is counted. */
	number: number;
	hidden: boolean;
	/** The part of the slide in the file, when the file has one for it yet; null for a slide made since the deck was loaded. */
	part: string | null;
	layout: string | null;
	notes: string;
	/** The first text on the slide, as a list shows it beside its picture. */
	title: string;
};

/** An object of a slide as the deck is edited: where it stands, how it is turned, and what it says. */
export type DeckShape = {
	/** The engine's id of the object; it lasts as long as the deck is open without being reopened. */
	id: string;
	/** The number the file gives the object on its slide; it is what names the object in the file. */
	sourceId: number;
	kind: 'text' | 'shape' | 'picture' | 'group' | 'table' | 'chart';
	name: string;
	/** In EMU, from the top left corner of the slide: where the object stands, by its own transform or — a placeholder — by what it takes from its layout or master. */
	x: number;
	y: number;
	width: number;
	height: number;
	/** Clockwise, in degrees. */
	rotationDeg: number;
	/** Where the object stands by its own transform in the file; null while it takes its place from its layout or master, as a placeholder does that was not moved on its page. */
	own: { x: number; y: number; width: number; height: number } | null;
	/** What makes the object a placeholder of its layout, when it is one: a title, a body, the date, the number of the slide … */
	placeholder: Placeholder | null;
	/** What the object says, a line for each paragraph; for a table, of every cell. */
	text: string;
	/** The stories the editor writes the object's text by: a text box has one, a table one for each cell. */
	stories: Array<{ id: string; text: string }>;
};

/** Where objects are lined up: with each other, or — one alone — with the slide. */
export type Alignment = 'left' | 'hcenter' | 'right' | 'top' | 'vcenter' | 'bottom';

/** What a step of the arrow keys moves an object by, in EMU: two points, and one with Shift held. */
const NUDGE = 25_400;
const NUDGE_FINE = 12_700;
/** The units a slide is drawn in, to a pixel of its display list. */
const EMU_PER_PIXEL = 9525;

/** What a change made in the package is told of the deck as the editor holds it. */
export type DeckViewOfChange = {
	/** The part of the slide at a position, as the file the editor wrote names it: the editor's own ids do not survive the reopening. */
	partAt(index: number): string | null;
	/** The position of the slide in view, from 0. */
	current: number;
};

/** A change made to the package of a deck. Refuses with an AppError when it cannot be done; nothing is loaded then. */
export type DeckChange<T> = (pkg: DocxPackage, view: DeckViewOfChange) => T | Promise<T>;

/** How a copy of a deck is drawn as the editor would draw it, on an editor of its own kept out of sight: the slide at a position, as the pixels of its canvas — of at least the size given, in its pixels, when one is. */
export type DeckPainter = (bytes: Uint8Array, slide: number, size?: { width: number; height: number }) => Promise<Pixels>;
/** Asked before objects that an effect moves are taken away; false keeps them. */
export type RemovalAsker = (shapes: DeckShape[], effects: EffectRecord[]) => Promise<boolean>;

/** How many decks the history keeps whole. Each is the package as the editor loaded it. */
export const HISTORY_LIMIT = 16;

type Generation = { label: string; bytes: Uint8Array };
type Loader = (bytes: Uint8Array) => Promise<void>;
/** The engine's operations on slides, as its asynchronous access gives them. */
type Mutation = Record<string, (...args: unknown[]) => Promise<unknown>>;
type Content = Extract<PptxReadResult, { ok: true }>;
/** Where an object stands as the editor is asked to put it. */
type Placing = { id: string; x: number; y: number; width: number; height: number };

/** The first text on a slide — in a title when it has one, as the shapes come — for a list to show beside its picture. */
function titleOf(slide: SlideSnapshot): string {
	const text = (shape: ShapeSnapshot): string =>
		shape.textStories.map((story) => story.paragraphs.map((paragraph) => paragraph.runs.map((run) => run.text).join('')).join('\n')).join('\n').trim();
	const first = (shapes: ShapeSnapshot[]): string => {
		for (const one of shapes) {
			const own = text(one);
			if (own !== '') return own;
			const within = first(one.children);
			if (within !== '') return within;
		}
		return '';
	};
	return first(slide.shapes);
}

/** What the editor says makes an object a placeholder, as the deck names it. */
function placeholderOf(shape: ShapeSnapshot): Placeholder | null {
	const said = shape.placeholder as { placeholderType?: unknown; index?: unknown } | null;
	if (!said || typeof said !== 'object') return null;
	return { type: typeof said.placeholderType === 'string' ? said.placeholderType : 'obj', index: typeof said.index === 'number' ? said.index : null };
}

/** An object as the deck shows it, from what the editor says of it. A placeholder the page did not place itself draws where its layout or its master places it. */
function shapeOf(shape: ShapeSnapshot): DeckShape {
	const says = (story: ShapeSnapshot['textStories'][number]): string => story.paragraphs.map((paragraph) => paragraph.runs.map((run) => run.text).join('')).join('\n');
	const stories = shape.textStories.map((story) => ({ id: story.id, text: says(story) }));
	const own = shape.inherited ? null : { x: shape.x, y: shape.y, width: shape.width, height: shape.height };
	const drawn = shape.inherited ?? shape;
	return {
		id: shape.id,
		sourceId: shape.sourceId,
		kind: shape.kind === 'shape' ? (shape.textBox ? 'text' : 'shape') : shape.kind === 'picture' ? 'picture' : shape.kind === 'group' ? 'group' : stories.length > 0 ? 'table' : 'chart',
		name: shape.name,
		x: drawn.x,
		y: drawn.y,
		width: drawn.width,
		height: drawn.height,
		rotationDeg: shape.rotationDeg,
		own,
		placeholder: placeholderOf(shape),
		text: stories.map((one) => one.text).join('\n'),
		stories,
	};
}

/** The room an object takes on its slide with its turn: its box turned is a box again, about the same centre. */
export function turnedOf(one: { x: number; y: number; width: number; height: number; rotationDeg: number }): { x: number; y: number; width: number; height: number } {
	if (one.rotationDeg % 180 === 0) return one;
	const turn = (one.rotationDeg * Math.PI) / 180;
	const width = Math.abs(one.width * Math.cos(turn)) + Math.abs(one.height * Math.sin(turn));
	const height = Math.abs(one.width * Math.sin(turn)) + Math.abs(one.height * Math.cos(turn));
	return { x: one.x + one.width / 2 - width / 2, y: one.y + one.height / 2 - height / 2, width, height };
}

/** What several objects take together. */
export function roomOfAll(one: { x: number; y: number; width: number; height: number }[]): { x: number; y: number; width: number; height: number } {
	const x = Math.min(...one.map((it) => it.x));
	const y = Math.min(...one.map((it) => it.y));
	return { x, y, width: Math.max(...one.map((it) => it.x + it.width)) - x, height: Math.max(...one.map((it) => it.y + it.height)) - y };
}

/** The centre of a box. */
const centreOf = (one: { x: number; y: number; width: number; height: number }): { x: number; y: number } => ({ x: one.x + one.width / 2, y: one.y + one.height / 2 });

/** What the objects are called when the deck says what it did with them: the one by its name, several by how many. */
function namedOf(picked: DeckShape[]): string {
	if (picked.length === 1) return `「${picked[0]?.name || '对象'}」`;
	if (picked.length === 2) return `${picked.map((one) => `「${one.name || '对象'}」`).join('和')}`;
	return `${picked.length} 个对象`;
}

export class DeckDocument {
	/** What the editor says of the slide in view. */
	readonly view = new DeckView();
	/** The size of a slide, in EMU, as the file says it; it does not change while the deck is edited. */
	readonly size = { width: 0, height: 0 };
	/** Whether a tap on the canvas adds to the choice instead of replacing it: for a phone, which has no Shift to hold. */
	additive = false;
	private api: PptxAsyncEditorApi | null = null;
	private loader: Loader | null = null;
	private generations: Generation[] = [];
	private index = 0;
	private working = false;
	private settling = false;
	private edited = false;
	private disposed = false;
	private reporter: ((message: string) => void) | null = null;
	/** The objects chosen on the slide in view, by the engine's ids, in the order they were chosen; the last is the one the engine shows as chosen. */
	private chosen: string[] = [];
	private chosenOn: string | null = null;
	/** Set while the deck itself has the engine choose, so that what the engine then says is not followed as the user's choice. */
	private holding = false;
	/** The objects of a slide as last read, with the version of the deck they were read at. */
	private seen: { version: string; slideId: string; shapes: DeckShape[] } | null = null;
	/** What was copied, by the numbers the file gives the objects and the slide they stand on; how many times it has been pasted since. */
	private clipboard: { slide: number; ids: number[] } | null = null;
	private pasted = 0;
	private stopListening: (() => void) | null = null;
	/** How the canvas has the editor show an object as the one chosen; the editor's own navigation until the canvas says otherwise. */
	private selecting: ((slideId: string, id: string, point: { x: number; y: number } | null) => Promise<void>) | null = null;
	private painter: DeckPainter | null = null;
	private removalAsker: RemovalAsker | null = null;
	/** The drawings asked of the painter, one after another: the hidden editor draws one copy at a time. */
	private painting: Promise<unknown> = Promise.resolve();
	/** Set while a show is on: nothing may change the deck until it ends. */
	private locked = false;

	constructor(
		/** The deck's element, where a question to the user is put. */
		readonly host: HTMLElement,
		/** Whether the deck is only viewed. */
		readonly readOnly: boolean,
		/** Called whenever the deck is not the one that was opened, for the host's save state. */
		private readonly changed: () => void,
	) {}

	/** Says what the deck is doing, and when it is doing nothing, for its own controls. */
	setReporter(reporter: ((message: string) => void) | null): void {
		this.reporter = reporter;
	}

	private report(message: string): void {
		this.reporter?.(message);
	}

	/** The deck as it was opened; the first of the history. */
	opened(bytes: Uint8Array): void {
		this.generations = [{ label: '打开', bytes: new Uint8Array(bytes) }];
		this.index = 0;
		// The size of the slides is read once from the presentation part; until it is, the editor's own display size stands in for it.
		this.size.width = 0;
		this.size.height = 0;
		void DocxPackage.open(bytes)
			.then(slideSizeIn)
			.then((size) => {
				if (this.disposed || size.width <= 0 || size.height <= 0) return;
				this.size.width = size.width;
				this.size.height = size.height;
			})
			.catch(() => undefined);
	}

	/** The engine's API, once the editor holds the deck — again after a changed file was opened in place of the old one. */
	attach(api: PptxAsyncEditorApi): void {
		this.api = api;
		this.edited = false;
		this.stopListening ??= this.view.listen(() => this.follow());
	}

	/** How a changed file is shown in place of the one the editor holds; resolves once it is on screen. */
	setLoader(loader: Loader | null): void {
		this.loader = loader;
	}

	get busy(): boolean {
		return this.working;
	}

	/** The room of a slide, in EMU: as the file says it, or — until that is read — as the editor draws it. */
	get room(): { width: number; height: number } {
		const layout = this.view.snapshot?.layout;
		if (this.size.width > 0 && this.size.height > 0) return this.size;
		return { width: (layout?.width ?? 0) * EMU_PER_PIXEL, height: (layout?.height ?? 0) * EMU_PER_PIXEL };
	}

	/** The engine's API, once the editor holds the deck. */
	get engine(): PptxAsyncEditorApi {
		if (this.disposed || !this.api) throw new AppError('engine-unavailable', '演示文稿引擎尚未就绪');
		return this.api;
	}

	/** The engine holds the deck and can be asked for it. */
	get engineReady(): boolean {
		return this.api !== null && !this.disposed;
	}

	/** Called by the editor when it changed the deck itself. */
	engineChanged(): void {
		// An edit after going back in the history begins a new branch: what was ahead of it is let go.
		if (this.settling) return;
		this.edited = true;
		if (this.index < this.generations.length - 1) this.generations = this.generations.slice(0, this.index + 1);
		this.view.announce();
	}

	/** The slides and their stories as the editor holds them; refused while a change is under way, as the deck is then between two openings. */
	private async content(): Promise<Content> {
		if (this.working) throw new AppError('engine-unavailable', '上一项操作还没有结束');
		const access = await this.engine.handleAsync();
		const content = await access.readContent();
		if (!content.ok) throw new AppError('engine-unavailable', `编辑器没有说出幻灯片：${content.failure.message ?? ''}`);
		return content;
	}

	/** The slides as the editor holds them, in their order; the user counts them from 1. Refused while a change is under way. */
	async read(): Promise<DeckSlide[]> {
		const content = await this.content();
		return content.slides.map((one, index) => ({
			id: one.id,
			number: index + 1,
			hidden: one.hidden === true,
			part: one.sourcePartPath,
			layout: one.layoutPartPath,
			notes: one.notes ?? '',
			title: titleOf(one),
		}));
	}

	/** The slide in view: its engine's id and where the user counts it; null while the editor shows none. */
	current(): { id: string; number: number } | null {
		const id = this.view.current;
		return id ? { id, number: this.view.number } : null;
	}

	/** Shows a slide by the number the user counts it by; a number beyond the deck shows the last or the first. */
	async goTo(number: number): Promise<void> {
		const count = (await this.read()).length;
		await this.engine.goToSlideAsync(Math.max(1, Math.min(count || 1, Math.round(number))));
		this.view.announce();
	}

	/** The slide with an engine's id, as the editor holds the deck now; refuses when there is none. */
	async slide(id: string): Promise<DeckSlide> {
		const one = (await this.read()).find((each) => each.id === id);
		if (!one) throw new AppError('unsupported', '这一页幻灯片已经不在了');
		return one;
	}

	private async invoke(name: string, args: unknown[]): Promise<unknown> {
		const access = (await this.engine.handleAsync()) as unknown as Mutation;
		const run = access[name];
		if (typeof run !== 'function') throw new AppError('engine-unavailable', `编辑器没有“${name}”这项操作`);
		try {
			return await run(...args);
		} catch (error) {
			throw new AppError('engine-unavailable', `编辑器没有完成这项操作：${error instanceof Error ? error.message : String(error)}`);
		}
	}

	private refuse(message: string): void {
		if (this.locked) throw new AppError('permission', `放映中不能${message}；请先退出放映`);
		if (this.readOnly) throw new AppError('permission', `只读显示不能${message}；请在标签页中打开后编辑`);
		if (this.working) throw new AppError('engine-unavailable', '上一项操作还没有结束');
	}

	/** Keeps every change from the deck while a show is on, and lets them back when it ends. Reading and going to a slide stay. */
	setLocked(locked: boolean): void {
		this.locked = locked;
		this.view.announce();
	}

	get isLocked(): boolean {
		return this.locked;
	}

	/** Adds a slide after the one at a position, from 0, taking its layout; -1 adds it in front of the first. Gives the new slide's id and shows it. */
	async insert(after: number): Promise<string> {
		this.refuse('新建幻灯片');
		const slides = await this.read();
		const at = Math.max(-1, Math.min(slides.length - 1, Math.round(after)));
		const layout = slides[at]?.layout ?? null;
		const receipt = (await this.invoke('insertSlide', [at + 1, ...(layout ? [layout] : [])])) as { slideId?: string } | null;
		const id = receipt?.slideId;
		if (!id) throw new AppError('engine-unavailable', '编辑器没有新建幻灯片');
		await this.goTo(at + 2);
		this.report(`新建了第 ${at + 2} 页幻灯片`);
		return id;
	}

	/** Copies a slide, with its notes, to right after it; gives the copy's id and shows it. */
	async duplicate(id: string): Promise<string> {
		this.refuse('复制幻灯片');
		const one = await this.slide(id);
		const receipt = (await this.invoke('duplicateSlide', [id, one.number])) as { slideId?: string } | null;
		const copy = receipt?.slideId;
		if (!copy) throw new AppError('engine-unavailable', '编辑器没有复制幻灯片');
		await this.goTo(one.number + 1);
		this.report(`复制了第 ${one.number} 页幻灯片`);
		return copy;
	}

	/** Moves a slide to a position, from 0: before the slide that is there. */
	async move(id: string, to: number): Promise<void> {
		this.refuse('移动幻灯片');
		const slides = await this.read();
		const one = slides.find((each) => each.id === id);
		if (!one) throw new AppError('unsupported', '这一页幻灯片已经不在了');
		const target = Math.max(0, Math.min(slides.length - 1, Math.round(to)));
		if (target === one.number - 1) return;
		await this.invoke('moveSlide', [id, target]);
		await this.goTo(target + 1);
		this.report(`把第 ${one.number} 页移到了第 ${target + 1} 页`);
	}

	/** Writes the notes of a slide; empty text clears them. */
	async setNotes(id: string, text: string): Promise<void> {
		this.refuse('改备注');
		await this.slide(id);
		await this.invoke('setSlideNotes', [id, text]);
		this.report(text === '' ? '清空了备注' : '改了备注');
	}

	/**
	 * Hides a slide, or shows it again. The engine cannot: the mark is written in the file and the changed file is opened in place of the old one,
	 * with the slide in view still in view. One undo takes back this alone.
	 */
	async setHidden(id: string, hidden: boolean): Promise<void> {
		this.refuse(hidden ? '隐藏幻灯片' : '取消隐藏');
		const slides = await this.read();
		const at = slides.findIndex((one) => one.id === id);
		if (at < 0) throw new AppError('unsupported', '这一页幻灯片已经不在了');
		const number = at + 1;
		await this.operate(hidden ? '隐藏幻灯片' : '取消隐藏', (pkg, view) => {
			const part = view.partAt(at);
			if (!part) throw new AppError('unsupported', '这一页幻灯片在文件里还没有自己的部件');
			setSlideHidden(pkg, part, hidden);
		});
		this.report(`第 ${number} 页幻灯片${hidden ? '已隐藏' : '已显示'}`);
	}

	/**
	 * Takes a slide away. Nothing naming it, the engine does it and the step stays in its history. A section, a custom show or a link on another
	 * slide naming it, the file is changed as a whole — the slide out of each of them too — and opened again. Gives what named it, and whether the
	 * file was changed for it; nothing names the slide when the engine did it.
	 */
	async delete(id: string): Promise<{ named: SlideLinks; inFile: boolean }> {
		this.refuse('删除幻灯片');
		const slides = await this.read();
		const at = slides.findIndex((one) => one.id === id);
		if (at < 0) throw new AppError('unsupported', '这一页幻灯片已经不在了');
		if (slides.length === 1) throw new AppError('unsupported', '演示文稿至少要留一页幻灯片');
		const number = at + 1;
		const pkg = await DocxPackage.open(await this.exported());
		const part = slidesIn(pkg)[at]?.part;
		const named: SlideLinks = part ? linksToSlide(pkg, part) : { sections: [], shows: [], links: [] };
		if (named.sections.length === 0 && named.shows.length === 0 && named.links.length === 0) {
			await this.invoke('deleteSlide', [id]);
			await this.goTo(number);
			this.report(`删除了第 ${number} 页幻灯片`);
			return { named, inFile: false };
		}
		await this.operate('删除幻灯片', (changed, view) => removeSlideIn(changed, view.partAt(at)!));
		const what = [...named.shows.map((one) => `自定义放映「${one}」`), ...named.sections.map((one) => `节「${one}」`), ...(named.links.length > 0 ? ['指向它的超链接'] : [])];
		this.report(`删除了第 ${number} 页幻灯片，并清理了${what.join('、')}`);
		return { named, inFile: true };
	}

	/** Whether a tap on the canvas adds to the choice from now on, instead of replacing it. */
	setAdditive(on: boolean): void {
		this.additive = on;
		this.report(on ? '加选已开启：点选会加上对象' : '加选已关闭：点选会换成所点的对象');
	}

	/** Keeps the chosen objects in step with what the editor says is selected, unless the deck itself is having the engine choose. */
	private follow(): void {
		const slideId = this.view.current;
		if (slideId !== this.chosenOn) {
			this.chosenOn = slideId;
			this.chosen = [];
		}
		if (this.holding) return;
		const target = this.view.selection?.target;
		// While the focus is elsewhere — on a button of the tools, in a dialog — the editor says nothing is selected; what was chosen stays.
		if (!target) return;
		if (target.kind === 'text') {
			// The caret has taken over from the objects.
			this.chosen = [];
			return;
		}
		if (target.kind === 'shape') {
			if (!this.chosen.includes(target.shapeId)) this.chosen = [target.shapeId];
			return;
		}
		// The editor says the slide itself is what is selected. It says so while the focus is on a dialog or on a button of the tools, as
		// well as after a press it took itself on an empty place; the deck clears the choice itself when the user does that — by a press on the
		// canvas, by Esc — so here what was chosen is left as it is.
	}

	/** What is chosen on the slide in view: the slide, and the objects chosen on it, the last being the one the engine shows as chosen. */
	selection(): { slideId: string | null; shapes: string[] } {
		return { slideId: this.view.current, shapes: [...this.chosen] };
	}

	/**
	 * Chooses objects on the slide in view — none, one or several — and has the editor show the last of them as the one chosen, so that
	 * its handles and its formatting follow it. The point, when there is one, is where the user pressed, on the screen.
	 */
	async choose(ids: string[], point?: { x: number; y: number }): Promise<void> {
		const slideId = this.view.current;
		this.chosenOn = slideId;
		this.chosen = [...new Set(ids)];
		// What the editor says of its selection meanwhile is this choice being made, not the user's own.
		this.holding = true;
		try {
			if (ids.length > 0 && slideId) await (this.selecting?.(slideId, ids[ids.length - 1] ?? '', point ?? null) ?? this.chooseThroughNavigation(slideId, ids[ids.length - 1] ?? ''));
			else await this.engine.clearSelection();
			await new Promise<void>((resolve) => window.setTimeout(resolve, 0));
		} finally {
			this.holding = false;
		}
	}

	/**
	 * How the canvas has the editor show an object as the one chosen. An object the editor is made to choose through its navigation — what is done
	 * when there is no canvas to give a press back to — leaves it unable to start the editing of a text on a double click afterwards; so the
	 * canvas gives back the press it took on the object instead, as the editor's own.
	 */
	setSelecting(how: ((slideId: string, id: string, point: { x: number; y: number } | null) => Promise<void>) | null): void {
		this.selecting = how;
	}

	/** Has the editor show an object as the one chosen by its navigation: what the editor offers a plugin, for when no press can be given back. */
	async chooseThroughNavigation(slideId: string, shapeId: string): Promise<void> {
		const navigation = this.view.context?.navigation;
		if (!navigation) throw new AppError('engine-unavailable', '编辑器还没有准备好接受选择');
		const result = await navigation.selectShape({ slideId, shapeId }, { expectVersion: await this.engine.version(), focus: true });
		if (!result.ok) throw new AppError('engine-unavailable', `编辑器没有选中这个对象：${JSON.stringify(result).slice(0, 160)}`);
	}

	/** The objects of the slide in view as last read, when they are of the version the editor is at; null when they are not at hand. */
	peekShapes(): DeckShape[] | null {
		const snapshot = this.view.snapshot;
		if (!snapshot || !this.seen || this.seen.version !== snapshot.version || this.seen.slideId !== (this.view.selection?.slideId ?? snapshot.layout?.slideId ?? null)) return null;
		return this.seen.shapes;
	}

	/** The objects of a slide as the editor holds them — the slide in view when none is named — the slide's own choice or none; the objects at the top of its tree, in their order. */
	async shapesOf(number?: number): Promise<DeckShape[]> {
		if (number === undefined) {
			const peeked = this.peekShapes();
			if (peeked) return peeked;
		}
		const content = await this.content();
		// Until the editor has said which slide it shows, it is the first.
		const at = number === undefined ? (this.view.current ? content.slides.findIndex((one) => one.id === this.view.current) : 0) : number - 1;
		const slide = content.slides[at];
		if (!slide) throw new AppError('unsupported', '没有在看的幻灯片');
		const shapes = slide.shapes.map(shapeOf);
		if (number === undefined) this.seen = { version: content.version, slideId: slide.id, shapes };
		return shapes;
	}

	/** The objects of the slide in view, at the top of its tree and in their order — the last over all the others. */
	async shapes(): Promise<DeckShape[]> {
		return this.shapesOf();
	}

	/** The objects chosen on the slide in view, as the editor holds them; refuses when there are none. */
	private async picked(): Promise<DeckShape[]> {
		const selection = this.view.selection?.target;
		const ids = this.chosen.length > 0 ? this.chosen : selection?.kind === 'shape' ? [selection.shapeId] : [];
		const shapes = await this.shapes();
		return shapes.filter((one) => ids.includes(one.id));
	}

	/** Has the engine choose the objects a slide has with the numbers the file gives them, the last as the one shown as chosen. */
	private async chooseByFile(numbers: number[]): Promise<void> {
		this.seen = null;
		const shapes = await this.shapes();
		await this.choose(shapes.filter((one) => numbers.includes(one.sourceId)).map((one) => one.id));
	}

	/**
	 * Puts objects where they are asked to stand, in one step of the engine's history: every object of the step or none. A box that is
	 * no bigger than nothing is refused.
	 */
	private async place(steps: Placing[]): Promise<void> {
		if (steps.length === 0) return;
		const slideId = this.view.current;
		if (!slideId) throw new AppError('unsupported', '没有在看的幻灯片');
		const version = await this.engine.version();
		const result = await this.engine.applyEdits({
			expectVersion: version,
			steps: steps.map((one) => ({ op: 'setShapeRect', target: { slideId, shapeId: one.id }, rect: { x: Math.round(one.x), y: Math.round(one.y), width: Math.round(one.width), height: Math.round(one.height) } })),
		});
		if (!result.ok) throw new AppError('engine-unavailable', `编辑器没有移动对象：${result.failure.message ?? ''}`);
	}

	/** Moves objects of the slide in view by a distance, in EMU: those named, or else the ones chosen; what turns stays turned. */
	async moveBy(dx: number, dy: number, ids?: string[]): Promise<void> {
		this.refuse('移动对象');
		if (dx === 0 && dy === 0) return;
		const picked = ids ? (await this.shapes()).filter((one) => ids.includes(one.id)) : await this.picked();
		if (picked.length === 0) throw new AppError('unsupported', '先选择一个对象');
		await this.place(picked.map((one) => ({ ...one, x: one.x + dx, y: one.y + dy })));
		this.view.announce();
	}

	/** Moves the objects chosen one step of the arrow keys: two points, or one with Shift held. */
	async nudge(direction: 'left' | 'right' | 'up' | 'down', fine: boolean): Promise<void> {
		const step = fine ? NUDGE_FINE : NUDGE;
		await this.moveBy(direction === 'left' ? -step : direction === 'right' ? step : 0, direction === 'up' ? -step : direction === 'down' ? step : 0);
	}

	/** Lines up the objects chosen with each other — one alone, with the slide. */
	async align(where: Alignment): Promise<void> {
		this.refuse('对齐对象');
		const picked = await this.picked();
		if (picked.length === 0) throw new AppError('unsupported', '先选择一个对象');
		const room = this.room;
		const against = picked.length > 1 ? roomOfAll(picked.map(turnedOf)) : { x: 0, y: 0, width: room.width, height: room.height };
		const steps = picked.map((one) => {
			// The room the object takes with its turn is what lines up.
			const taken = turnedOf(one);
			let dx = 0;
			let dy = 0;
			if (where === 'left') dx = against.x - taken.x;
			else if (where === 'hcenter') dx = against.x + against.width / 2 - (taken.x + taken.width / 2);
			else if (where === 'right') dx = against.x + against.width - (taken.x + taken.width);
			else if (where === 'top') dy = against.y - taken.y;
			else if (where === 'vcenter') dy = against.y + against.height / 2 - (taken.y + taken.height / 2);
			else dy = against.y + against.height - (taken.y + taken.height);
			return { ...one, x: one.x + dx, y: one.y + dy };
		});
		await this.place(steps);
		this.view.announce();
		this.report(picked.length > 1 ? '把所选对象对齐了' : '把对象和幻灯片对齐了');
	}

	/** Spreads the objects chosen evenly, from the first to the last of them across or down; three at least. */
	async distribute(axis: 'horizontal' | 'vertical'): Promise<void> {
		this.refuse('分布对象');
		const picked = await this.picked();
		if (picked.length < 3) throw new AppError('unsupported', '分布至少要选择三个对象');
		const across = axis === 'horizontal';
		const sorted = [...picked].sort((one, other) => centreOf(turnedOf(one))[across ? 'x' : 'y'] - centreOf(turnedOf(other))[across ? 'x' : 'y']);
		const first = centreOf(turnedOf(sorted[0]!));
		const last = centreOf(turnedOf(sorted[sorted.length - 1]!));
		const steps = sorted.map((one, at) => {
			const share = at / (sorted.length - 1);
			const centre = centreOf(turnedOf(one));
			return { ...one, x: one.x + (first.x + (last.x - first.x) * share - centre.x), y: one.y + (first.y + (last.y - first.y) * share - centre.y) };
		});
		await this.place(steps);
		this.view.announce();
		this.report(across ? '把所选对象横向均匀分布了' : '把所选对象纵向均匀分布了');
	}

	/** Moves the objects chosen over all the others, under all of them, or one place up or down. */
	async order(where: Order): Promise<void> {
		this.refuse('改变层级');
		const picked = await this.picked();
		if (picked.length === 0) throw new AppError('unsupported', '先选择一个对象');
		// One object is the engine's own, in its own history.
		if (picked.length === 1) {
			const result = await this.engine.commands.execute('zOrder', { value: where });
			if (!result.ok) {
				const edge = where === 'front' ? '最上' : where === 'back' ? '最下' : where === 'forward' ? '上面' : '下面';
				throw new AppError('unsupported', result.failure.code === 'z-order-boundary' ? `对象已经在${edge}一层了` : `编辑器没有改变层级：${result.failure.message ?? ''}`);
			}
			this.view.announce();
			return;
		}
		await this.inFile('改变层级', (pkg, part) => reorderIn(pkg, part, picked.map((one) => one.sourceId), where));
		await this.chooseByFile(picked.map((one) => one.sourceId));
	}

	/** Copies the objects chosen onto the slide beside what they copy, a step down and to the right, and chooses the copies. Gives the copies' numbers in the file. */
	async duplicateShapes(): Promise<number[]> {
		this.refuse('复制对象');
		const picked = await this.picked();
		if (picked.length === 0) throw new AppError('unsupported', '先选择一个对象');
		const made = await this.inFile('复制对象', (pkg, part) => duplicateIn(pkg, part, picked.map((one) => one.sourceId)));
		await this.chooseByFile(made);
		this.report(`复制了${namedOf(picked)}，副本在右下方`);
		return made;
	}

	/** Remembers the objects chosen, to be pasted — on this slide or another — from the file as it stands. */
	async copy(): Promise<void> {
		this.refuse('复制对象');
		const picked = await this.picked();
		if (picked.length === 0) throw new AppError('unsupported', '先选择一个对象');
		this.clipboard = { slide: this.view.number, ids: picked.map((one) => one.sourceId) };
		this.pasted = 0;
		this.report(`已复制${namedOf(picked)}，可以粘贴到任意一页`);
	}

	/** Pastes what was copied onto the slide in view, a step further down and to the right each time, and chooses the copies. */
	async paste(): Promise<void> {
		this.refuse('粘贴对象');
		const copied = this.clipboard;
		if (!copied) throw new AppError('unsupported', '还没有复制对象');
		this.pasted += 1;
		const steps = this.pasted;
		const made = await this.inFile('粘贴对象', (pkg, part) => {
			const from = slidesIn(pkg)[copied.slide - 1]?.part;
			if (!from) throw new AppError('unsupported', '复制时所在的那一页幻灯片已经不在了');
			return pasteInto(pkg, from, part, copied.ids, steps);
		});
		await this.chooseByFile(made);
		this.report('粘贴了对象');
	}

	/** Puts the objects chosen in a group that takes the room they take, and chooses the group. */
	async group(): Promise<void> {
		this.refuse('组合对象');
		const picked = await this.picked();
		if (picked.length < 2) throw new AppError('unsupported', '至少选择两个对象才能组合');
		if (picked.some((one) => one.kind === 'table' || one.kind === 'chart')) throw new AppError('unsupported', '表格和图表不能与其它对象组合');
		// A placeholder stands on its page by leave of its layout; in a group it would have none to stand by.
		if (picked.some((one) => one.placeholder)) throw new AppError('unsupported', '标题和正文占位符不能组合');
		const group = await this.inFile('组合对象', (pkg, part) => groupIn(pkg, part, picked.map((one) => one.sourceId)));
		await this.chooseByFile([group]);
		this.report('把所选对象组合起来了');
	}

	/** Takes the groups chosen apart, each object standing where it stood in its group, and chooses what they held. */
	async ungroup(): Promise<void> {
		this.refuse('取消组合');
		const picked = await this.picked();
		if (picked.length === 0) throw new AppError('unsupported', '先选择一个组合');
		if (picked.some((one) => one.kind !== 'group')) throw new AppError('unsupported', '所选的不都是组合');
		const children = await this.inFile('取消组合', (pkg, part) => picked.flatMap((one) => ungroupIn(pkg, part, one.sourceId)));
		await this.chooseByFile(children);
		this.report('取消了组合');
	}

	/** Turns the objects chosen to a number of degrees clockwise, or a quarter of a turn from where they stand; the slide's bottom is 180. */
	async rotate(turn: number | 'left' | 'right'): Promise<void> {
		this.refuse('旋转对象');
		const picked = await this.picked();
		if (picked.length === 0) throw new AppError('unsupported', '先选择一个对象');
		const turns = picked.map((one) => ({ id: one.sourceId, deg: typeof turn === 'number' ? ((turn % 360) + 360) % 360 : (one.rotationDeg + (turn === 'right' ? 90 : 270)) % 360 }));
		await this.inFile('旋转对象', (pkg, part) => {
			for (const one of turns) setRotationIn(pkg, part, one.id, one.deg);
		});
		await this.chooseByFile(turns.map((one) => one.id));
		this.report(typeof turn === 'number' ? `把对象转到了 ${turns[0]?.deg ?? 0}°` : turn === 'right' ? '把对象向右转了 90°' : '把对象向左转了 90°');
	}

	/**
	 * Takes the objects chosen away. A picture, a chart or a workbook that only they led to goes with them; what anything else leads to stays.
	 * The effects that move them go with them too, and are listed before anything is taken away. The step is kept for undoing across the
	 * reopening.
	 */
	async remove(): Promise<void> {
		this.refuse('删除对象');
		const picked = await this.picked();
		if (picked.length === 0) throw new AppError('unsupported', '先选择要删除的对象');
		const effects = await this.effects(picked.map((one) => one.sourceId));
		if (effects.length > 0 && this.removalAsker && !(await this.removalAsker(picked, effects))) throw new AppError('cancelled', '已取消');
		await this.inFile('删除对象', (pkg, part) => removeShapesIn(pkg, part, picked.map((one) => one.sourceId)));
		await this.choose([]);
		this.report(`删除了${namedOf(picked)}${effects.length > 0 ? `，以及它们的 ${effects.length} 个动画` : ''}`);
	}

	/** Says what an object says, in paragraphs, keeping the size, the colour and the bullet of what it said first. */
	async setText(id: string, paragraphs: string[]): Promise<void> {
		this.refuse('改文字');
		const one = (await this.shapes()).find((each) => each.id === id);
		if (!one) throw new AppError('unsupported', '这个对象已经不在了');
		await this.inFile('改文字', (pkg, part) => setTextIn(pkg, part, one.sourceId, paragraphs));
		await this.choose([id]);
		this.report(`改了「${one.name}」的文字`);
	}

	/** Gives every paragraph of what the objects chosen say a bullet — a dot, a dash or a number — or none. */
	async setBullet(bullet: Bullet): Promise<void> {
		this.refuse('设置项目符号');
		const picked = await this.picked();
		if (picked.length === 0) throw new AppError('unsupported', '先选择一个对象');
		await this.inFile('设置项目符号', (pkg, part) => {
			for (const one of picked) setBulletIn(pkg, part, one.sourceId, bullet);
		});
		await this.chooseByFile(picked.map((one) => one.sourceId));
		this.report(bullet === 'none' ? '去掉了项目符号' : '设置了项目符号');
	}

	/** Sets the spacing of the lines of what the objects chosen say, as a percentage of a line; null leaves it to the defaults. */
	async setSpacing(percent: number | null): Promise<void> {
		this.refuse('设置行距');
		const picked = await this.picked();
		if (picked.length === 0) throw new AppError('unsupported', '先选择一个对象');
		await this.inFile('设置行距', (pkg, part) => {
			for (const one of picked) setLineSpacingIn(pkg, part, one.sourceId, percent);
		});
		await this.chooseByFile(picked.map((one) => one.sourceId));
		this.report(percent === null ? '恢复了默认行距' : `行距设为 ${percent}%`);
	}

	/** Sets how see-through the fill of the objects chosen is, as a percentage that shows; null takes the setting away. */
	async setAlpha(percent: number | null): Promise<void> {
		this.refuse('设置透明度');
		const picked = await this.picked();
		if (picked.length === 0) throw new AppError('unsupported', '先选择一个对象');
		await this.inFile('设置透明度', (pkg, part) => {
			for (const one of picked) setFillAlphaIn(pkg, part, one.sourceId, percent);
		});
		await this.chooseByFile(picked.map((one) => one.sourceId));
		this.report(percent === null ? '填充不再透明' : `填充透明度设为 ${100 - percent}%`);
	}

	/** The one object chosen, when it is of a kind; refuses when not exactly one of that kind is. */
	private async oneOf(kind: 'picture' | 'table', what: string): Promise<DeckShape> {
		const picked = await this.picked();
		const one = picked.length === 1 ? picked[0] : undefined;
		if (!one || one.kind !== kind) throw new AppError('unsupported', `先选择一${what}`);
		return one;
	}

	/** Cuts the sides off the picture chosen, in percent of the picture; it keeps its box. */
	async crop(crop: Crop): Promise<void> {
		this.refuse('裁剪图片');
		const one = await this.oneOf('picture', '张图片');
		await this.inFile('裁剪图片', (pkg, part) => cropPictureIn(pkg, part, one.sourceId, crop));
		await this.chooseByFile([one.sourceId]);
		this.report('裁剪了图片');
	}

	/** Shows another picture in the place of the one chosen: a part is added for it; its box stays. */
	async replacePicture(bytes: Uint8Array, contentType: string): Promise<void> {
		this.refuse('替换图片');
		const one = await this.oneOf('picture', '张图片');
		await this.inFile('替换图片', (pkg, part) => replacePictureIn(pkg, part, one.sourceId, bytes, contentType));
		await this.chooseByFile([one.sourceId]);
		this.report('替换了图片');
	}

	/** Merges the cells of the table chosen from one to another, a rectangle; what each held stays, in the cell that remains. */
	async mergeCells(first: Cell, last: Cell): Promise<void> {
		this.refuse('合并单元格');
		const one = await this.oneOf('table', '个表格');
		await this.inFile('合并单元格', (pkg, part) => mergeCellsIn(pkg, part, one.sourceId, first, last));
		await this.chooseByFile([one.sourceId]);
		this.report('合并了单元格');
	}

	/** Gives the table chosen one of the styles PowerPoint keeps for tables, or none. */
	async setTableStyle(style: TableStyle): Promise<void> {
		this.refuse('设置表格样式');
		const one = await this.oneOf('table', '个表格');
		await this.inFile('设置表格样式', (pkg, part) => setTableStyleIn(pkg, part, one.sourceId, style));
		await this.chooseByFile([one.sourceId]);
		this.report('设置了表格样式');
	}

	/** A row or a column of the table chosen, by the number the user counts it by. */
	private async tablePart(kind: 'row' | 'column', number: number): Promise<{ slideId: string; one: DeckShape; at: number }> {
		const one = await this.oneOf('table', '个表格');
		const slideId = this.view.current;
		const at = Math.round(number) - 1;
		if (!slideId || at < 0) throw new AppError('unsupported', `${kind === 'row' ? '行' : '列'}的编号从 1 开始`);
		return { slideId, one, at };
	}

	/** Adds a row to the table chosen before or after a row the user counts by; its cells are empty, or say what is given. */
	async insertTableRow(row: number, position: 'before' | 'after', cells?: string[]): Promise<void> {
		this.refuse('插入表格行');
		const { slideId, one, at } = await this.tablePart('row', row);
		await this.invoke('insertTableRow', [slideId, one.id, at, position, ...(cells ? [cells] : [])]);
		this.view.announce();
		this.report(`在第 ${at + 1} 行${position === 'after' ? '后' : '前'}插入了一行`);
	}

	/** Takes a row of the table chosen away, by the number the user counts it by. */
	async deleteTableRow(row: number): Promise<void> {
		this.refuse('删除表格行');
		const { slideId, one, at } = await this.tablePart('row', row);
		await this.invoke('deleteTableRow', [slideId, one.id, at]);
		this.view.announce();
		this.report(`删除了第 ${at + 1} 行`);
	}

	/** Adds a column to the table chosen before or after a column the user counts by, its width split from the one beside it or copied from it. */
	async insertTableColumn(column: number, position: 'before' | 'after', cells?: string[], width: 'split' | 'copy' = 'split'): Promise<void> {
		this.refuse('插入表格列');
		const { slideId, one, at } = await this.tablePart('column', column);
		await this.invoke('insertTableColumn', [slideId, one.id, at, position, ...(cells ? [cells] : []), width]);
		this.view.announce();
		this.report(`在第 ${at + 1} 列${position === 'after' ? '后' : '前'}插入了一列`);
	}

	/** Takes a column of the table chosen away, by the number the user counts it by. */
	async deleteTableColumn(column: number): Promise<void> {
		this.refuse('删除表格列');
		const { slideId, one, at } = await this.tablePart('column', column);
		await this.invoke('deleteTableColumn', [slideId, one.id, at]);
		this.view.announce();
		this.report(`删除了第 ${at + 1} 列`);
	}

	/**
	 * Changes what the slide in view holds in the file itself, as `operate` does it, on the slide the user is on; gives what the change gave.
	 * The slide in view is the slide changed, by the part the file gives it.
	 */
	private async inFile<T>(label: string, change: (pkg: DocxPackage, part: string) => T): Promise<T> {
		if (this.readOnly) throw new AppError('permission', '只读显示不能修改演示文稿；请在标签页中打开后编辑');
		const slideId = this.view.current;
		const slides = await this.read();
		const at = slides.findIndex((one) => one.id === slideId);
		if (at < 0) throw new AppError('unsupported', '没有在看的幻灯片');
		return this.operate(label, (pkg, view) => {
			const part = view.partAt(at);
			if (!part) throw new AppError('unsupported', '这一页幻灯片在文件里还没有自己的部件');
			return change(pkg, part);
		});
	}

	/**
	 * Changes the package of the deck. It is exported, changed and checked, then opened in place of the old one with the slide in view — or the
	 * one that took its place — in view. When the change cannot be made or its result does not stand the check, nothing is opened and the deck
	 * is as it was.
	 */
	async operate<T>(label: string, change: DeckChange<T>): Promise<T> {
		if (this.readOnly) throw new AppError('permission', '只读显示不能修改演示文稿；请在标签页中打开后编辑');
		if (this.working) throw new AppError('engine-unavailable', '上一项操作还没有结束');
		this.working = true;
		this.settling = true;
		this.report(`正在${label}…`);
		// Said at once, so that nothing offers a change while the deck is between two openings.
		this.view.announce();
		try {
			const at = this.view.number;
			const base = await this.exported();
			const pkg = await DocxPackage.open(base);
			const listed = slidesIn(pkg);
			const result = await change(pkg, { partAt: (index) => listed[index]?.part ?? null, current: at - 1 });
			const bytes = await this.checked(pkg, base);
			// The engine's own edits that went before the change are kept as a step of their own, so that one undo takes back the change alone.
			const before = this.edited ? [{ label: '此前的编辑', bytes: base }] : [];
			await this.load(bytes);
			// What was read of the slide is of the deck that was closed; the next asking reads the one opened.
			this.seen = null;
			this.generations = [...this.generations.slice(0, this.index + 1), ...before, { label, bytes }];
			if (this.generations.length > HISTORY_LIMIT) this.generations = this.generations.slice(this.generations.length - HISTORY_LIMIT);
			this.index = this.generations.length - 1;
			// The slide in view — or the one that took its place, when a slide was taken away — is shown again: by the number of slides there are now.
			await this.engine.goToSlideAsync(Math.max(1, Math.min(slidesIn(pkg).length, at)));
			this.changed();
			return result;
		} finally {
			this.settling = false;
			this.working = false;
			this.view.announce();
		}
	}

	/** Undoes the last change: the engine's own last edit while it has one, and otherwise the change made before it in the file, by opening the deck as it stood then. False when there is nothing to undo. */
	async undo(): Promise<boolean> {
		this.refuse('撤销');
		if (this.engineCan('undo')) {
			await this.engine.commands.execute('undo', null);
			return true;
		}
		return this.step(-1);
	}

	async redo(): Promise<boolean> {
		this.refuse('重做');
		if (this.engineCan('redo')) {
			await this.engine.commands.execute('redo', null);
			return true;
		}
		return this.step(1);
	}

	/** Whether anything can be undone: the engine's own last edit, or else the change made in the file before it. */
	canUndo(): boolean {
		return this.engineCan('undo') || this.canStep(-1);
	}

	canRedo(): boolean {
		return this.engineCan('redo') || this.canStep(1);
	}

	/** Whether the engine itself has an edit to take back or bring back; false while the deck is busy. */
	private engineCan(id: 'undo' | 'redo'): boolean {
		if (this.working || this.disposed || !this.api) return false;
		try {
			return this.api.commands.getState(id, null).enabled;
		} catch {
			// Between a deck going and the next one showing there is nothing to read yet.
			return false;
		}
	}

	/** Whether a step back or ahead over a change made in the file is possible, beyond what the engine itself undoes or redoes. */
	private canStep(direction: -1 | 1): boolean {
		if (this.working || !this.api || this.disposed) return false;
		return direction < 0 ? this.index > 0 : this.index + 1 < this.generations.length;
	}

	private async step(direction: -1 | 1): Promise<boolean> {
		if (!this.canStep(direction)) return false;
		const target = this.index + direction;
		const at = this.view.number;
		this.working = true;
		this.settling = true;
		this.report(direction < 0 ? '正在撤销…' : '正在重做…');
		// Said at once, so that nothing offers a change while the deck is between two openings.
		this.view.announce();
		try {
			await this.load(this.generations[target]!.bytes);
			this.seen = null;
			this.index = target;
			await this.engine.goToSlideAsync(Math.max(1, at));
			this.changed();
			return true;
		} finally {
			this.settling = false;
			this.working = false;
			this.view.announce();
		}
	}

	/*
	 * Masters, layouts and themes. The editor draws what a slide takes from them and offers no way to change any of it: every change here
	 * is made in the package and the changed file is opened in place of the old one. What a page sets itself — the colour of its text, its
	 * background — is the editor's own where it can write it, and stays in its history.
	 */

	/** The package of the deck as it stands now, the engine's own edits included. */
	private async standing(): Promise<DocxPackage> {
		if (this.working) throw new AppError('engine-unavailable', '上一项操作还没有结束');
		return DocxPackage.open(await this.exported());
	}

	/** The masters as the deck stands now: each with its layouts, the slides each serves and its theme. */
	async masters(): Promise<MasterRecord[]> {
		return mastersIn(await this.standing());
	}

	/** The master of the slide in view and the layout the slide uses. */
	async chain(): Promise<{ master: MasterRecord; layout: LayoutRecord }> {
		const slide = (await this.read())[this.view.number - 1];
		if (!slide?.part) throw new AppError('unsupported', '这一页幻灯片在文件里还没有自己的部件');
		for (const master of await this.masters()) {
			const layout = master.layouts.find((one) => one.part === slide.layout);
			if (layout) return { master, layout };
		}
		throw new AppError('unsupported', '找不到这一页幻灯片所用的布局');
	}

	/** What each placeholder of the slide in view inherits, and what the page sets itself. */
	async inheritance(): Promise<Inheritance[]> {
		const slide = (await this.read())[this.view.number - 1];
		return slide?.part ? inheritanceIn(await this.standing(), slide.part) : [];
	}

	/** The theme a master leads to. */
	async theme(masterPart: string): Promise<Theme | null> {
		return themeIn(await this.standing(), masterPart);
	}

	/** How the slide in view would take to another layout; nothing is written. */
	async layoutChange(layoutPart: string): Promise<LayoutChange> {
		const slide = (await this.read())[this.view.number - 1];
		if (!slide?.part) throw new AppError('unsupported', '这一页幻灯片在文件里还没有自己的部件');
		return layoutChangeIn(await this.standing(), slide.part, layoutPart);
	}

	/** Fills the master of the slide in view with one colour; every page that sets no background of its own shows it. */
	async setMasterBackground(colour: string): Promise<void> {
		this.refuse('设置母版背景');
		const { master } = await this.chain();
		await this.operate('设置母版背景', (pkg) => setMasterBackgroundIn(pkg, master.part, colour));
		this.report(`母版的背景已设置，${master.slides.length} 页随之改变`);
	}

	/** Sets the colour and the size of the titles or the bodies of the master of the slide in view; what the pages inherit follows. */
	async setMasterText(kind: 'title' | 'body', style: { colour?: string; size?: number }): Promise<void> {
		this.refuse('设置母版文字样式');
		const { master } = await this.chain();
		await this.operate('设置母版文字样式', (pkg) => setMasterTextIn(pkg, master.part, kind, style));
		this.report(`母版的${kind === 'title' ? '标题' : '正文'}样式已设置，${master.slides.length} 页中未自行设置的随之改变`);
	}

	/** Moves and resizes a placeholder where its master or its layout keeps it. */
	async setHolderBox(part: string, placeholder: Placeholder, place: Place): Promise<void> {
		this.refuse('调整占位符位置');
		const served = (await this.masters()).flatMap((one) => [one, ...one.layouts]).find((one) => 'part' in one && one.part === part);
		if (!served) throw new AppError('unsupported', `${part} 不是这份演示文稿的母版或布局`);
		await this.operate('调整占位符位置', (pkg) => setHolderBoxIn(pkg, part, placeholder, place));
		this.report(`占位符的位置已设置，${served.slides.length} 页中未自行移动的随之改变`);
	}

	/** Puts a picture on the master of the slide in view, where every page shows it. Gives the id of the object in the master. */
	async addMasterPicture(image: { bytes: Uint8Array; contentType: string }, place: Place, name: string): Promise<number> {
		this.refuse('插入共享图标');
		const { master } = await this.chain();
		const id = await this.operate('插入共享图标', (pkg) => addMasterPictureIn(pkg, master.part, image, place, name));
		this.report(`图标已放到母版上，${master.slides.length} 页都会显示它`);
		return id;
	}

	/** Sets the fonts of the theme of the slide in view: the ones titles take and the ones bodies take. */
	async setThemeFonts(fonts: { majorLatin?: string; majorEastAsian?: string; minorLatin?: string; minorEastAsian?: string }): Promise<void> {
		this.refuse('设置主题字体');
		const { master } = await this.chain();
		if (!master.theme) throw new AppError('unsupported', '这份演示文稿的母版没有主题');
		await this.operate('设置主题字体', (pkg) => setThemeFontsIn(pkg, master.theme!, fonts));
		this.report('主题字体已设置');
	}

	/** Takes off the slide in view what it set itself on its placeholders — on those named, or on all of them — so that each takes what its layout and master give. */
	async resetSlide(ids?: number[]): Promise<{ reset: number[]; skipped: number[] }> {
		this.refuse('重置本页覆盖');
		const result = await this.inFile('重置本页覆盖', (pkg, part) => resetSlideIn(pkg, part, ids));
		this.report(result.reset.length > 0 ? `已把 ${result.reset.length} 个占位符恢复为继承的样式` : '这一页没有可重置的占位符');
		return result;
	}

	/** Moves the slide in view to another layout: what matches a placeholder there stays one, and what does not is kept as an object of the page's own. */
	async setLayout(layoutPart: string): Promise<LayoutChange> {
		this.refuse('切换布局');
		const change = await this.inFile('切换布局', (pkg, part) => setLayoutIn(pkg, part, layoutPart));
		const named = (await this.masters()).flatMap((one) => one.layouts).find((one) => one.part === layoutPart)?.name ?? '另一个布局';
		this.report(change.kept.length > 0 ? `已切到布局「${named}」；${change.kept.map((one) => `「${one.name}」`).join('、')} 保留为本页的独立对象` : `已切到布局「${named}」`);
		return change;
	}

	/** Copies the master of the slide in view, with the layout it uses, for that slide alone: a style set on the copy reaches that page and no other. */
	async copyMaster(): Promise<MasterCopy> {
		this.refuse('复制母版');
		const { master, layout } = await this.chain();
		const made = await this.operate('复制母版', (pkg, view) => copyMasterIn(pkg, master.part, [layout.part], [view.partAt(view.current) ?? '']));
		this.report('已为这一页复制了一份母版；之后对母版的修改只影响这一页');
		return made;
	}

	/** Gives the text of the objects chosen — or of the objects named — a colour of the page's own, by the editor's own edit. */
	async setSlideColour(colour: string, ids?: number[]): Promise<void> {
		this.refuse('设置文字颜色');
		if (!/^[0-9A-Fa-f]{6}$/.test(colour)) throw new AppError('unsupported', '颜色要写成六位十六进制');
		const slideId = this.view.current;
		if (!slideId) throw new AppError('unsupported', '没有在看的幻灯片');
		const slide = (await this.content()).slides.find((one) => one.id === slideId);
		const wanted = ids ?? (await this.picked()).map((one) => one.sourceId);
		if (wanted.length === 0) throw new AppError('unsupported', '先选择有文字的对象');
		// A paragraph break takes a place of its own in a story, which a range may not run over: each paragraph is a range of its own.
		const patch = { color: `#${colour.toUpperCase()}` };
		const steps = (slide?.shapes ?? []).filter((one) => wanted.includes(one.sourceId)).flatMap((shape) =>
			shape.textStories.flatMap((story) => {
				const made: Array<{ op: 'formatText'; target: { kind: 'range'; slideId: string; shapeId: string; storyId: string; start: number; end: number }; patch: { color: string } }> = [];
				let start = 0;
				for (const paragraph of story.paragraphs) {
					const length = paragraph.runs.reduce((sum, run) => sum + run.text.length, 0);
					if (length > 0) made.push({ op: 'formatText', target: { kind: 'range', slideId, shapeId: shape.id, storyId: story.id, start, end: start + length }, patch });
					start += length + 1;
				}
				return made;
			}),
		);
		if (steps.length === 0) throw new AppError('unsupported', '所选的对象没有文字');
		const result = await this.engine.applyEdits({ expectVersion: await this.engine.version(), steps });
		if (!result.ok) throw new AppError('engine-unavailable', `编辑器没有改文字颜色：${result.failure.message ?? ''}`);
		this.view.announce();
	}

	/** Sets the background of the slide in view — of that page alone — or takes it off, so that the page shows what its layout and master give. */
	async setSlideBackground(colour: string | null): Promise<void> {
		this.refuse('设置本页背景');
		if (colour !== null && !/^[0-9A-Fa-f]{6}$/.test(colour)) throw new AppError('unsupported', '颜色要写成六位十六进制');
		const slideId = this.view.current;
		if (!slideId) throw new AppError('unsupported', '没有在看的幻灯片');
		const result = await this.engine.applyEdits({ expectVersion: await this.engine.version(), steps: [{ op: 'setSlideBackground' as const, target: { slideId }, background: colour === null ? null : { type: 'solid' as const, color: { rgb: colour.toUpperCase() } } }] });
		if (!result.ok) throw new AppError('engine-unavailable', `编辑器没有改背景：${result.failure.message ?? ''}`);
		this.view.announce();
	}

	/*
	 * Animations and transitions. The editor draws a slide as it stands before anything moves, keeps the time tree and the transition as
	 * the file holds them through its own edits, and offers no way to read, play or change them. They are changed here, in the file, and
	 * the changed file is opened in place of the old one, as every change made in the file is. What is played is drawn over the editor's
	 * canvas, from copies of the deck that the painter draws: nothing of the file is moved to play it.
	 */

	/** How a copy of the deck is drawn while its animations play; null when there is no painter, and nothing can be played. */
	setPainter(painter: DeckPainter | null): void {
		this.painter = painter;
	}

	get canPlay(): boolean {
		return this.painter !== null;
	}

	/** Draws a copy of the deck — the slide at a position — on the hidden editor, as the editor on screen would draw it. The drawings are made one after another, whoever asks. */
	async paint(bytes: Uint8Array, slide: number, size?: { width: number; height: number }): Promise<Pixels> {
		if (!this.painter) throw new AppError('unsupported', '这个环境里没有可以画出动画的画布');
		const painter = this.painter;
		const run = this.painting.then(() => painter(bytes, slide, size));
		this.painting = run.catch(() => undefined);
		return run;
	}

	/** How the deck is drawn in the editor: the scale the user set — a number, 1 for 100%, or `fit` — or null before the editor says. */
	async zoom(): Promise<number | 'fit' | null> {
		if (this.disposed || !this.api) return null;
		try {
			return this.engine.commands.getState('zoom', undefined).value ?? null;
		} catch {
			// Between a deck going and the next one showing there is nothing to read yet.
			return null;
		}
	}

	/** Draws the deck at a scale: a number, 1 for 100%, or `fit` for the slide to fill the window. */
	async setZoom(scale: number | 'fit'): Promise<void> {
		const result = await this.engine.commands.execute('zoom', { scale });
		if (!result.ok) throw new AppError('engine-unavailable', `编辑器没有改变缩放：${result.failure.message ?? ''}`);
		this.view.announce();
	}

	/** Asks, before objects that an effect moves are taken away, whether the effects may go with them. */
	setRemovalAsker(asker: RemovalAsker | null): void {
		this.removalAsker = asker;
	}

	/** The slide a reading of the animations is about: the one the user counts as `number`, or else the slide in view. */
	private async animated(number?: number): Promise<{ part: string; number: number }> {
		const slides = await this.read();
		const at = number === undefined ? this.view.number - 1 : number - 1;
		const slide = slides[at];
		return { part: slide?.part ?? '', number: at + 1 };
	}

	/** The effects of a slide as the file holds them — of the objects named by the numbers the file gives them, when any are named; the slide in view when none is. */
	async effects(targets?: number[], number?: number): Promise<EffectRecord[]> {
		const slide = await this.animated(number);
		if (!slide.part) return [];
		const all = effectsIn(await this.standing(), slide.part);
		return targets ? all.filter((one) => targets.includes(one.target)) : all;
	}

	/** How many animation nodes of a slide the deck does not know; they are kept as the file holds them. */
	async unknownEffects(number?: number): Promise<number> {
		const slide = await this.animated(number);
		return slide.part ? unknownIn(await this.standing(), slide.part) : 0;
	}

	/** How a slide changes to the next, as the file says; the slide in view when none is named. */
	async transition(number?: number): Promise<TransitionRecord> {
		const slide = await this.animated(number);
		return slide.part ? transitionIn(await this.standing(), slide.part) : { kind: 'none', direction: null, speed: 'med', advanceAfter: null, onClick: true };
	}

	/**
	 * What a slide is drawn from while its animations play: copies of the deck for the painter, and what each of them is to give. Each
	 * object stands where the editor shows it, a placeholder included. Nothing of the deck is changed.
	 */
	async cast(number?: number): Promise<Cast> {
		const slide = await this.animated(number);
		if (!slide.part) throw new AppError('unsupported', '这一页幻灯片在文件里还没有自己的部件');
		const [pkg, shapes, effects] = await Promise.all([this.standing(), this.shapesOf(number === undefined ? undefined : slide.number), this.effects(undefined, slide.number)]);
		const room = this.room;
		return castIn(
			pkg,
			slide.part,
			effects,
			shapes.map((one) => ({ id: one.sourceId, box: turnedOf(one), turn: one.rotationDeg, inherited: one.own === null })),
			{ x: 0, y: 0, width: room.width, height: room.height },
		);
	}

	/** What one slide plays with, read together as the deck stands: its animations, its transition, what it is drawn from and its objects. */
	async scene(number: number): Promise<{ cast: Cast; effects: EffectRecord[]; transition: TransitionRecord; shapes: DeckShape[] }> {
		const [cast, effects, transition, shapes] = await Promise.all([this.cast(number), this.effects(undefined, number), this.transition(number), this.shapesOf(number)]);
		return { cast, effects, transition, shapes };
	}

	/** Changes the time tree of the slide in view in the file, keeping what is chosen chosen, and says what was done. */
	private async inTiming<T>(label: string, change: (pkg: DocxPackage, part: string) => T): Promise<T> {
		this.refuse(label);
		const chosen = (await this.picked()).map((one) => one.sourceId);
		const result = await this.inFile(label, change);
		if (chosen.length > 0) await this.chooseByFile(chosen);
		return result;
	}

	/** Gives an object of the slide in view an effect — the object by the number the file gives it — at the end of the slide's animations. */
	async addEffect(draft: EffectDraft): Promise<EffectRecord> {
		const shapes = await this.shapes();
		const target = shapes.find((one) => one.sourceId === draft.target);
		if (!target) throw new AppError('unsupported', '这个对象已经不在了');
		const made = await this.inTiming('添加动画', (pkg, part) => addEffectIn(pkg, part, draft));
		this.report(`给「${target.name || '对象'}」添加了${effectName(made.name)}动画`);
		return made;
	}

	/** Changes an effect of the slide in view — by the number of its time node — how long it waits or runs; a new way of starting moves it among the clicks. */
	async updateEffect(id: number, change: EffectChange): Promise<void> {
		await this.inTiming('修改动画', (pkg, part) => updateEffectIn(pkg, part, id, change));
		this.report('修改了动画');
	}

	/** Moves an effect of the slide in view one place forward or back among the slide's animations. */
	async moveEffect(id: number, where: -1 | 1): Promise<void> {
		await this.inTiming('调整动画顺序', (pkg, part) => moveEffectIn(pkg, part, id, where));
		this.report(where < 0 ? '把动画向前移了一位' : '把动画向后移了一位');
	}

	/** Takes effects away from the slide in view, by the numbers of their time nodes. */
	async removeEffects(ids: number[]): Promise<void> {
		if (ids.length === 0) return;
		await this.inTiming('删除动画', (pkg, part) => removeEffectIn(pkg, part, ids));
		this.report(`删除了 ${ids.length} 个动画`);
	}

	/** Sets how the slide in view changes to the next: by a fade or a push and its way, or not at all; and whether it goes on by itself, after how long. */
	async setTransition(transition: TransitionRecord): Promise<void> {
		if (transition.advanceAfter !== null && (!Number.isFinite(transition.advanceAfter) || transition.advanceAfter < 0)) throw new AppError('unsupported', '自动翻页的时间不能是负数');
		const before = await this.transition();
		await this.inTiming('设置切换', (pkg, part) => setTransitionIn(pkg, part, transition));
		const changed = before.kind !== transition.kind || before.direction !== transition.direction || before.speed !== transition.speed || before.advanceAfter !== transition.advanceAfter || before.onClick !== transition.onClick;
		this.report(changed ? `切换设为${transitionName(transition)}` : '切换没有变化');
	}

	/**
	 * The deck as it will be on the disk: what the engine exports once it has taken in what was being typed. It is the same package a change
	 * would start from.
	 */
	async export(): Promise<Uint8Array> {
		if (this.working) throw new AppError('engine-unavailable', '一项操作还没有结束，现在不能保存');
		return this.exported();
	}

	private async exported(): Promise<Uint8Array> {
		const bytes = await this.engine.save();
		if (bytes.byteLength === 0) throw new AppError('export-failed', '引擎没有导出演示文稿');
		return new Uint8Array(bytes);
	}

	/** The package as a container after a change, once it stands its check; refuses what does not, and nothing is opened then. */
	private async checked(pkg: DocxPackage, base: Uint8Array): Promise<Uint8Array> {
		const problems = deckProblems(pkg);
		if (problems.length > 0) throw new AppError('verify-failed', problems.join('；'));
		const bytes = await pkg.bytes();
		let comparison: ReturnType<typeof compareOoxml>;
		try {
			comparison = compareOoxml(await inspectOoxml(base, 'pptx'), await inspectOoxml(bytes, 'pptx'));
		} catch (error) {
			throw new AppError('verify-failed', error instanceof Error ? error.message : '改过的演示文稿无法重新打开');
		}
		const reasons = [...comparison.problems, ...comparison.unknownChanged.map((name) => `改动了无法确认的部件：${name}`)];
		if (reasons.length > 0) throw new AppError('verify-failed', reasons.join('；'));
		return bytes;
	}

	private async load(bytes: Uint8Array): Promise<void> {
		if (!this.loader) throw new AppError('engine-unavailable', '编辑器不能重新打开演示文稿');
		// A copy: the editor takes the buffer it is given, and the history keeps its own.
		await this.loader(new Uint8Array(bytes));
	}

	dispose(): void {
		this.disposed = true;
		this.api = null;
		this.generations = [];
		this.view.watch = null;
	}
}
