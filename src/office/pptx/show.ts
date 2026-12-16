/**
 * Plays the animations of a slide over the editor's canvas, and how the slide comes on.
 *
 * The editor draws a slide as it stands before anything moves, and knows nothing of its time tree. What moves is drawn over its canvas here:
 * the slide as the editor draws it without what an effect moves, and — on a layer of its own, cut out of drawings the hidden editor makes
 * of copies of the deck — every object an effect moves, where the file has it among the others. A slide nothing moves needs no layer: what
 * the editor's canvas shows is taken as it is. The state at any moment is worked out from the clock alone and from when each click was
 * made, so that pausing, going back or ending the play undoes nothing: the next moment is worked out again. A slide that comes on by a
 * fade or a push is drawn the same way, from the slide before it and the moment it began.
 */
import { AppError } from '../../core/contracts';
import { element } from '../../core/dom';
import { turnedOf, type DeckDocument, type DeckShape } from './deck';
import { cutOut, offsetsOf, shownAt, type Cast, type Pixels, type Rect } from './playback';
import { SPEED_MS, type EffectRecord, type TransitionRecord, type Way } from './timing';

type Tone = 'info' | 'warning' | 'error';
/** Where the clicks of the slide are, from the first: when each was made, null while it was not. */
type Clicks = Array<number | null>;
/** A drawing the canvas is given: a bitmap the hidden editor's pixels were made into, or a canvas holding pixels read from the editor's own. */
export type Sheet = { source: CanvasImageSource; width: number; height: number };
/** How the slide is coming on: the slide before it, and from what moment. */
type Opening = { sheet: Sheet; way: 'fade' | Way | null; from: number; ms: number };
/** What a slide comes on from: the slide before it, and how the file says it changes. */
export type Entrance = { previous: Sheet; transition: TransitionRecord };
/** What a slide was made of, to be played: kept from one entering to the next. */
type Made = {
	cast: Cast;
	effects: EffectRecord[];
	transition: TransitionRecord;
	shapes: DeckShape[];
	/** Its drawings by the hidden editor, each as the canvas takes it; nothing where the slide needs no layer. */
	sheets: Map<number, Sheet>;
};
/** What is asked of a play besides drawing: what comes when nothing is left to play, and which way a swipe went. */
export type PlayOptions = {
	host: HTMLElement;
	deck: DeckDocument;
	say: (message: string, tone?: Tone) => void;
	/** Called when the slide is pressed and nothing is left to play — for a show to go on to the next slide. Said, when there is none. */
	spent?: () => void;
	/** Called when a press went elsewhere: 1 for a swipe to the left, -1 for one to the right. */
	swipe?: (direction: 1 | -1) => void;
	/** Called when what was playing has come to rest — for a show, where a slide may go on by itself after a time. */
	rested?: () => void;
	/** How big the hidden editor's canvas should be, in its pixels, for what is drawn at full size in a show. */
	size?: () => { width: number; height: number } | null;
};

/** Pixels as the canvas takes them: put on a canvas of their own at once. */
export const sheetOf = (pixels: Pixels): Sheet => {
	const canvas = document.createElement('canvas');
	canvas.width = pixels.width;
	canvas.height = pixels.height;
	canvas.getContext('2d')!.putImageData(new ImageData(new Uint8ClampedArray(pixels.data), pixels.width, pixels.height), 0, 0);
	return { source: canvas, width: pixels.width, height: pixels.height };
};
/** Pixels as a bitmap, as the canvas takes it. */
const bitmapOf = (pixels: Pixels): Promise<ImageBitmap> => createImageBitmap(new ImageData(new Uint8ClampedArray(pixels.data), pixels.width, pixels.height));
/** A bitmap as the canvas takes it. */
const sheetOfBitmap = (bitmap: ImageBitmap): Sheet => ({ source: bitmap, width: bitmap.width, height: bitmap.height });
/** Lets a drawing go, when it is one that is let go. */
const release = (sheet: Sheet): void => {
	if ('close' in sheet.source) (sheet.source as ImageBitmap).close();
};
/** How far a press goes, in screen pixels, before it is a swipe and not a click. */
const SWIPE = 8;
/** How far ahead of the clock a moment is taken to be when the slide is drawn at rest: past anything a slide takes to play. */
const FAR_AHEAD = 1_000_000;
/** Where each way of a push takes the slide before, as a share of the canvas across and down. */
const PUSH: Record<Way, [number, number]> = { u: [0, -1], d: [0, 1], l: [-1, 0], r: [1, 0] };
/** How long the editor may take to come to rest on a slide before what it holds is read as it is. */
const SETTLE_WITHIN = 5_000;
/** How many frames in a row what a canvas holds must be the same before it is read. */
const SETTLE_FRAMES = 4;
/** How many slides keep what they were made of, for a show that comes back to the one before. */
const KEPT = 4;

/**
 * What a canvas holds once the editor has come to rest on it. The editor says a slide is gone to before what it draws of it is on the
 * canvas — a frame or more later — so what the canvas holds is watched, frame by frame, and read once it has stopped changing.
 */
export async function settledCanvas(canvas: HTMLCanvasElement): Promise<Pixels> {
	const context = canvas.getContext('2d');
	if (!context) throw new AppError('engine-unavailable', '编辑器没有画出可以读取的画布');
	const began = performance.now();
	let last = '';
	let same = 0;
	for (;;) {
		await new Promise<void>((resolve) => window.requestAnimationFrame(() => resolve()));
		const { width, height } = canvas;
		if (width <= 0 || height <= 0) {
			if (performance.now() - began > SETTLE_WITHIN) throw new AppError('engine-unavailable', '编辑器没有画出幻灯片');
			continue;
		}
		// A few pixels spread over the canvas say whether what it holds has changed since the frame before.
		const data = context.getImageData(0, 0, width, height).data;
		let mark = '';
		let drawn = 0;
		for (let at = 0; at < data.length; at += 997 * 4) {
			if (data[at + 3] !== 0) drawn += 1;
			mark += `${data[at]!},${data[at + 1]!},${data[at + 2]!},${data[at + 3]!};`;
		}
		// A slide is never nothing: the editor fills its canvas with the slide's background first.
		if (drawn > 0 && mark === last) {
			same += 1;
			if (same >= SETTLE_FRAMES) return { width, height, data: new Uint8ClampedArray(data) };
		} else same = 0;
		last = mark;
		if (performance.now() - began > SETTLE_WITHIN) {
			if (drawn === 0) throw new AppError('engine-unavailable', '编辑器没有及时画出幻灯片');
			return { width, height, data: new Uint8ClampedArray(data) };
		}
	}
}

export class DeckPlayback {
	/** What slides were made of, by the number the user counts them by. */
	private readonly made = new Map<number, Made>();
	private current: Made | null = null;
	private boxes = new Map<number, Rect>();
	private over: HTMLCanvasElement | null = null;
	/** The slide as it stands at the moment, drawn here before it is put on the canvas — for while it is coming on. */
	private readonly page: HTMLCanvasElement;
	private opening: Opening | null = null;
	private unlistening: Array<() => void> = [];
	private observer: ResizeObserver | null = null;
	private clicks: Clicks = [];
	private frame: number | null = null;
	/** The moment the clock was stopped at, while the play is paused; null while it runs. */
	private stoppedAt: number | null = null;
	/** Counts the ends of the play: a making of slides begun before one is let go as it was. */
	private generation = 0;

	constructor(private readonly options: PlayOptions) {
		this.page = options.host.ownerDocument.createElement('canvas');
	}

	/** Whether the editor's canvas is covered by the play now. */
	get on(): boolean {
		return this.over !== null;
	}

	/** The clicks of the slide: how many there are, and how many were made. */
	get clicksMade(): { of: number; made: number } {
		return { of: this.clicks.length, made: this.clicks.filter((one) => one !== null).length };
	}

	/** Whether a click of the slide is still to be made, or the slide is still coming on. */
	get pending(): boolean {
		return this.opening !== null || this.clicks.includes(null);
	}

	/** Whether nothing is still to play: every click made, and everything that was clicked at rest. */
	get resting(): boolean {
		return this.current !== null && !this.pending && !this.moving(performance.now());
	}

	/** The number of the slide in play. */
	get number(): number {
		return this.options.deck.view.number;
	}

	/** How a slide in the made ones changes to the next — and after how many ms by itself, or null when it waits; null when it was not made. */
	describe(number: number): { effects: EffectRecord[]; transition: TransitionRecord } | null {
		const one = this.made.get(number);
		return one ? { effects: one.effects, transition: one.transition } : null;
	}

	/**
	 * Makes what a slide is drawn from: the copies of the deck, each drawn by the hidden editor — unless nothing on it moves, when what
	 * the editor shows is enough. Kept for when the slide is entered. Nothing shows until then, and nothing of the deck is changed.
	 */
	async prepare(number?: number): Promise<void> {
		const { deck } = this.options;
		if (deck.busy) throw new AppError('engine-unavailable', '一项操作还没有结束');
		const mine = this.generation;
		const at = number ?? deck.view.number;
		const { cast, effects, transition, shapes } = await deck.scene(at);
		const sheets = new Map<number, Sheet>();
		// Only what moves needs drawings of its own — the background without it, and each group of objects alone; the slide as it stands
		// is the editor's own otherwise.
		if (cast.layers.length > 0) {
			const wanted = this.options.size?.() ?? null;
			for (const [scene, copy] of cast.scenes.entries()) {
				const white = await deck.paint(copy.white, at, wanted ?? undefined);
				if (mine !== this.generation) return;
				if (copy.key === null) sheets.set(scene, sheetOfBitmap(await bitmapOf(white)));
				else {
					// Each copy is drawn over white and over the key colour; where the two differ is the object, and how it looks is read from the two.
					const key = await deck.paint(copy.key, at, wanted ?? undefined);
					if (mine !== this.generation) return;
					sheets.set(scene, sheetOfBitmap(await bitmapOf(cutOut(white, key))));
				}
			}
		}
		if (mine !== this.generation) return;
		this.made.set(at, { cast, effects, transition, shapes, sheets });
		// What is kept is kept for coming back; the rest is let go.
		for (const [kept, one] of [...this.made.keys()].slice(0, -KEPT).map((key) => [key, this.made.get(key)!] as const)) {
			for (const sheet of one.sheets.values()) release(sheet);
			this.made.delete(kept);
		}
	}

	/**
	 * Shows a slide as it is on entering it — what an effect brings in is not there yet — and waits for the first click; the slide in view
	 * when none is named. Given the slide before it and how the file says the slide changes, the slide comes on that way first.
	 */
	enter(number?: number, entrance?: Entrance): void {
		const made = this.made.get(number ?? this.options.deck.view.number);
		if (!made) throw new AppError('unsupported', '幻灯片的图层还没有准备好');
		this.cancel();
		this.mount();
		if (this.opening) release(this.opening.sheet);
		this.opening = null;
		this.current = made;
		this.clicks = Array.from({ length: Math.max(0, ...made.effects.map((one) => one.click)) }, () => null);
		this.boxes = new Map(made.shapes.map((one) => [one.sourceId, turnedOf(one)] as const));
		// A slide nothing moves is drawn from what the editor's canvas shows, read again each time it is entered.
		if (made.cast.layers.length === 0) made.sheets.set(0, this.readCanvas());
		this.stoppedAt = null;
		const now = performance.now();
		if (entrance && entrance.transition.kind !== 'none') {
			// A push without a way is not a push the file knows; the slide is shown as it is.
			const way = entrance.transition.kind === 'fade' ? 'fade' : entrance.transition.kind === 'push' && entrance.transition.direction ? entrance.transition.direction : null;
			if (way) this.opening = { sheet: entrance.previous, way, from: now, ms: SPEED_MS[entrance.transition.speed] };
		}
		this.draw(now);
		if (this.opening) this.run();
	}

	/**
	 * The user pressed on the slide. While the slide is still coming on, it comes on at once. Otherwise the next click of the slide is made;
	 * when every click was made and something is still moving, it is brought to rest; when nothing is left to play, false.
	 */
	press(): boolean {
		if (!this.on || this.stoppedAt !== null) return false;
		const now = performance.now();
		if (this.opening) {
			this.opening.from = now - this.opening.ms;
			this.draw(now);
			return true;
		}
		const at = this.clicks.indexOf(null);
		if (at >= 0) {
			this.clicks[at] = now;
			this.run();
			return true;
		}
		if (this.moving(now)) {
			// Brought to rest: every click is made as long ago as the longest of what it started takes.
			const offsets = offsetsOf(this.current?.effects ?? []);
			const takes = Math.max(0, ...(this.current?.effects ?? []).map((one) => (offsets.get(one.id) ?? 0) + one.duration));
			this.clicks = this.clicks.map((one) => (one === null ? null : Math.min(one, now - takes)));
			this.draw(now);
			this.options.rested?.();
			return true;
		}
		return false;
	}

	/** Stops the clock where it is; the slide stays as it is at that moment. */
	pause(): void {
		if (!this.on || this.stoppedAt !== null) return;
		this.stoppedAt = performance.now();
		this.cancel();
	}

	/** Starts the clock again where it was stopped: what was clicked is as long ago as it was then. */
	resume(): void {
		const at = this.stoppedAt;
		if (at === null || !this.on) return;
		this.stoppedAt = null;
		const by = performance.now() - at;
		this.clicks = this.clicks.map((one) => (one === null ? null : one + by));
		if (this.opening) this.opening.from += by;
		this.draw(performance.now());
		this.run();
	}

	/** From the start, as entering the slide again. */
	rewind(): void {
		if (this.on && this.current) this.enter(this.number);
	}

	/** Ends the play: the canvas of the editor shows the slide again. What slides were made of is kept, to be played again. */
	stop(): void {
		this.generation += 1;
		this.cancel();
		this.stoppedAt = null;
		this.observer?.disconnect();
		this.observer = null;
		for (const stop of this.unlistening) stop();
		this.unlistening = [];
		this.over?.remove();
		this.over = null;
		if (this.opening) release(this.opening.sheet);
		this.opening = null;
		this.current = null;
	}

	/** Forgets what slides were made of, and ends the play. */
	dispose(): void {
		this.stop();
		for (const one of this.made.values()) for (const sheet of one.sheets.values()) release(sheet);
		this.made.clear();
	}

	/** What the canvas over the editor's shows now, as a drawing to come on from. */
	snapshot(): Sheet | null {
		const canvas = this.over;
		const context = canvas?.getContext('2d') ?? null;
		if (!canvas || !context) return null;
		return sheetOf({ width: canvas.width, height: canvas.height, data: new Uint8ClampedArray(context.getImageData(0, 0, canvas.width, canvas.height).data) });
	}

	/** A click on the slide, as the user made it: what is still to play goes on; nothing left is gone on from, or said of. */
	click(): void {
		if (this.press()) return;
		if (this.options.spent) {
			this.options.spent();
			return;
		}
		const { of } = this.clicksMade;
		this.options.say(of === 0 ? '这一页没有动画' : '这一页的动画已经播完', of === 0 ? 'warning' : 'info');
	}

	/** The editor's canvas; null until the editor has drawn one. */
	private canvas(): HTMLCanvasElement | null {
		return this.options.host.querySelector('.anyview-office-shadow-host')?.shadowRoot?.querySelector<HTMLCanvasElement>('[data-testid="pptx-slide-canvas"]') ?? null;
	}

	/** What the editor's canvas shows, as a drawing — taken as it is. */
	private readCanvas(): Sheet {
		const canvas = this.canvas();
		const context = canvas?.getContext('2d') ?? null;
		if (!canvas || !context || canvas.width <= 0 || canvas.height <= 0) throw new AppError('engine-unavailable', '编辑器还没有画出幻灯片');
		return sheetOf({ width: canvas.width, height: canvas.height, data: new Uint8ClampedArray(context.getImageData(0, 0, canvas.width, canvas.height).data) });
	}

	/** Puts a canvas over the editor's, taking every press on the slide for the play. */
	private mount(): void {
		if (this.over?.isConnected) return;
		const main = this.canvas();
		if (!main?.parentElement) throw new AppError('engine-unavailable', '编辑器还没有画出幻灯片');
		const canvas = element(main.ownerDocument, 'canvas', { cls: 'anyview-pptx-play', attr: { 'data-testid': 'anyview-pptx-play', 'aria-hidden': 'true' }, parent: main.parentElement });
		this.over = canvas;
		// Taken on the window, which hears a press before the document does — and before the deck's own layer on the canvas, which would
		// take it as a drag of an object. The canvas is in the editor's shaded tree, where a press is retargeted to the host of the tree on
		// its way out: whether it was on the canvas is read from the path it took.
		let pressed: { x: number; y: number } | null = null;
		const onCanvas = (event: Event): boolean => event.composedPath().includes(canvas);
		const down = (event: PointerEvent): void => {
			if (!onCanvas(event)) return;
			event.stopPropagation();
			event.preventDefault();
			pressed = { x: event.clientX, y: event.clientY };
		};
		const up = (event: PointerEvent): void => {
			if (!onCanvas(event)) return;
			event.stopPropagation();
			const from = pressed;
			pressed = null;
			if (!from) return;
			const went = event.clientX - from.x;
			// A press let go near where it began is a click; one that went elsewhere is a swipe.
			if (Math.abs(went) < SWIPE && Math.abs(event.clientY - from.y) < SWIPE) this.click();
			else this.options.swipe?.(went < 0 ? 1 : -1);
		};
		const swallow = (event: Event): void => {
			if (!onCanvas(event)) return;
			event.stopPropagation();
			event.preventDefault();
		};
		window.addEventListener('pointerdown', down, true);
		window.addEventListener('pointerup', up, true);
		window.addEventListener('pointercancel', swallow, true);
		window.addEventListener('click', swallow, true);
		this.unlistening.push(() => {
			window.removeEventListener('pointerdown', down, true);
			window.removeEventListener('pointerup', up, true);
			window.removeEventListener('pointercancel', swallow, true);
			window.removeEventListener('click', swallow, true);
		});
		// The canvas is drawn again when the editor's is resized, while nothing moves and no frame is asked for.
		this.observer = new ResizeObserver(() => {
			if (this.frame === null) this.draw(performance.now());
		});
		this.observer.observe(main);
	}

	private cancel(): void {
		if (this.frame !== null) window.cancelAnimationFrame(this.frame);
		this.frame = null;
	}

	/** Asks for frames while the slide is still coming on, or anything clicked is still moving; the last of them draws everything at rest. */
	private run(): void {
		if (this.frame !== null || !this.on) return;
		const tick = (): void => {
			this.frame = null;
			if (!this.on) return;
			const now = performance.now();
			const more = this.moving(now);
			// Once nothing moves the slide is drawn as it is at rest — a transition all the way through, every effect ended — and no
			// more frames are asked for.
			this.draw(more ? now : now + FAR_AHEAD);
			if (more) this.frame = window.requestAnimationFrame(tick);
			else this.options.rested?.();
		};
		this.frame = window.requestAnimationFrame(tick);
	}

	/** Whether another frame is wanted after `now`. */
	private moving(now: number): boolean {
		if (this.opening && now - this.opening.from < this.opening.ms) return true;
		const offsets = offsetsOf(this.current?.effects ?? []);
		return (this.current?.effects ?? []).some((one) => {
			const made = this.clicks[one.click - 1] ?? null;
			return made !== null && now < made + (offsets.get(one.id) ?? 0) + one.duration;
		});
	}

	/** Draws the slide as it stands at a moment onto the canvas over the editor's. */
	private draw(now: number): void {
		const canvas = this.over;
		const main = this.canvas();
		const made = this.current;
		if (!canvas || !main || !made) return;
		// Setting a canvas's size empties it, so it is set when it changed and not otherwise.
		if (canvas.width !== main.width || canvas.height !== main.height) {
			canvas.width = main.width;
			canvas.height = main.height;
		}
		const box = main.getBoundingClientRect();
		const holder = main.parentElement!.getBoundingClientRect();
		canvas.style.left = `${box.left - holder.left}px`;
		canvas.style.top = `${box.top - holder.top}px`;
		canvas.style.width = `${box.width}px`;
		canvas.style.height = `${box.height}px`;
		const room = this.options.deck.room;
		if (room.width <= 0 || room.height <= 0) return;
		const { width, height } = canvas;
		this.page.width = width;
		this.page.height = height;
		this.paint(this.page.getContext('2d'), made, now, width, height, { width: room.width, height: room.height });
		const context = canvas.getContext('2d');
		if (!context) return;
		context.clearRect(0, 0, width, height);
		const opening = this.opening;
		if (!opening) context.drawImage(this.page, 0, 0);
		else {
			// How far the slide has come on: all of it once its transition is over, and from then on the slide is simply there.
			const share = Math.min(1, Math.max(0, (now - opening.from) / opening.ms));
			if (opening.way === 'fade') {
				context.drawImage(this.page, 0, 0);
				context.globalAlpha = 1 - share;
				context.drawImage(opening.sheet.source, 0, 0, width, height);
				context.globalAlpha = 1;
			} else {
				// The slide before goes out one way, and this one comes in after it.
				const [across, down] = opening.way ? PUSH[opening.way] : [0, 0];
				context.drawImage(opening.sheet.source, across * share * width, down * share * height, width, height);
				context.drawImage(this.page, across * (share - 1) * width, down * (share - 1) * height);
			}
			if (share >= 1) {
				release(opening.sheet);
				this.opening = null;
			}
		}
	}

	/** The slide as it stands at a moment: its background, and over it each object an effect moves, as it is then. */
	private paint(context: CanvasRenderingContext2D | null, made: Made, now: number, width: number, height: number, room: { width: number; height: number }): void {
		if (!context) return;
		context.clearRect(0, 0, width, height);
		const back = made.sheets.get(0);
		if (back) context.drawImage(back.source, 0, 0, width, height);
		const shown = shownAt(made.effects, this.clicks, now);
		for (const layer of made.cast.layers) {
			const state = shown.get(layer.id);
			const sheet = made.sheets.get(layer.scene);
			const place = this.boxes.get(layer.id);
			if (!state || !state.visible || !sheet || !place) continue;
			// From the drawing, in its pixels per EMU; to the canvas, in its own.
			const from = sheet.width / room.width;
			const to = width / room.width;
			const range = layer.range;
			// What moves is moved and grown about the centre of where the file has it.
			const cx = (place.x + place.width / 2) * to;
			const cy = (place.y + place.height / 2) * to;
			context.globalAlpha = Math.max(0, Math.min(1, state.alpha));
			context.save();
			context.translate(cx + state.dx * width, cy + state.dy * height);
			if (state.scale !== 1) context.scale(state.scale, state.scale);
			context.translate(-cx, -cy);
			context.drawImage(sheet.source, range.x * from, range.y * from, range.width * from, range.height * from, range.x * to, range.y * to, range.width * to, range.height * to);
			context.restore();
		}
		context.globalAlpha = 1;
	}
}
