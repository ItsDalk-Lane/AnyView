/**
 * A show of the deck, from the first slide or the one the user is on.
 *
 * What is shown is the editor's canvas with the slide drawn over it — a slide nothing moves as the canvas shows it, a slide something
 * moves from the layers the hidden editor made of it — so that a click, a key or a swipe plays what is still to play on the slide before
 * it turns, as a show does. Hidden slides are stepped over; a slide may go on by itself after the time the file gives it. On a device
 * that allows it the show takes the whole screen, and otherwise the tab. Nothing of the deck may change while the show is on, and when it
 * ends the slide the user was on, what was chosen on it and the zoom are as they were.
 */
import { AppError } from '../../core/contracts';
import { element, isElement, setText } from '../../core/dom';
import type { DeckDocument, DeckSlide } from './deck';
import { DeckPlayback, settledCanvas, type Sheet } from './show';

/** How long to wait for the editor to say which slide it shows before the show begins anyway. */
const SETTLE_WITHIN = 5_000;

export class DeckShow {
	private el: HTMLElement | null = null;
	private page: HTMLElement | null = null;
	private notes: HTMLElement | null = null;
	private readonly play: DeckPlayback;
	private slides: DeckSlide[] = [];
	/** The slide shown, by the number the user counts it. */
	private shown = 0;
	/** What was so when the show began: the slide the user was on, what was chosen on it, and the zoom. */
	private from = 1;
	private chosen: string[] = [];
	private zoom: number | 'fit' | null = null;
	/** What the deck's container was styled like before the show put it over the tab. */
	private kept = '';
	private notesOn = false;
	/** The slides being made ready to be shown, by their number; and those that could not be, with why. */
	private making = new Map<number, Promise<void>>();
	private faults = new Map<number, string>();
	private timer: number | null = null;
	private turning = false;
	private showing = false;
	private readonly onFullscreen = (): void => {
		// The browser ends a full screen of its own — by its Esc — and the show ends with it. Read on the document the deck belongs to: the
		// plugin's code runs in the main window, but the deck may be shown in a window apart, with a full screen of its own.
		if (this.showing && this.options.host.ownerDocument.fullscreenElement === null) void this.end();
	};

	constructor(private readonly options: { host: HTMLElement; deck: DeckDocument; after?: () => void }) {
		const { host, deck } = options;
		this.play = new DeckPlayback({
			host,
			deck,
			say: () => undefined,
			spent: () => void this.next(),
			swipe: (direction) => void (direction > 0 ? this.next() : this.back()),
			rested: () => this.arm(),
			size: () => {
				const canvas = this.canvas();
				return canvas ? { width: canvas.width, height: canvas.height } : null;
			},
		});
	}

	get on(): boolean {
		return this.showing;
	}

	/** The editor's canvas; null until the editor has drawn one. */
	private canvas(): HTMLCanvasElement | null {
		return this.options.host.querySelector('.anyview-office-shadow-host')?.shadowRoot?.querySelector<HTMLCanvasElement>('[data-testid="pptx-slide-canvas"]') ?? null;
	}

	/** Begins the show at the first slide shown, or — unless asked to begin at the first — at the slide the user is on. */
	async start(from: number, atFirst = false): Promise<void> {
		if (this.showing) return;
		const { host, deck } = this.options;
		// Waited for the editor to say which slide it shows: right after a change made in the file it is between two openings, and would
		// say the first slide whatever is shown.
		await this.editorSettled();
		// Read what the user was on and what was chosen before the slides are read: a reading of the slides ends what is being typed, and
		// may leave the editor saying nothing is selected for a moment.
		this.from = deck.view.number || from;
		this.chosen = deck.selection().shapes;
		this.slides = await deck.read();
		const visible = this.visible();
		if (visible.length === 0) throw new AppError('unsupported', '每一页都隐藏了，没有可以放映的幻灯片');
		this.zoom = await deck.zoom();
		const doc = host.ownerDocument;
		const el = element(doc, 'div', { cls: 'anyview-pptx-show', attr: { role: 'dialog', 'aria-label': '放映', tabindex: '-1', 'data-testid': 'anyview-pptx-show' }, parent: host });
		this.el = el;
		this.notes = element(doc, 'p', { cls: 'anyview-pptx-show-notes', attr: { 'aria-live': 'polite', 'data-testid': 'anyview-pptx-show-notes' }, parent: el });
		this.notes.hidden = true;
		const bar = element(doc, 'div', { cls: 'anyview-pptx-show-bar', parent: el });
		const press = (label: string, text: string, run: () => void, testid: string): HTMLButtonElement => {
			const button = element(doc, 'button', { cls: 'anyview-word-button', text, attr: { type: 'button', 'aria-label': label, title: label, 'data-testid': testid }, parent: bar });
			button.addEventListener('click', () => void run());
			return button;
		};
		press('上一页', '◀', () => void this.back(), 'anyview-pptx-show-prev');
		this.page = element(doc, 'span', { cls: 'anyview-pptx-show-page', attr: { 'aria-live': 'polite', 'data-testid': 'anyview-pptx-show-page' }, parent: bar });
		press('下一页', '▶', () => void this.next(), 'anyview-pptx-show-next');
		// To a slide by its number; Enter in the field goes there, and the field gives up the focus.
		const jump = element(doc, 'input', { cls: 'anyview-pptx-show-jump', attr: { type: 'number', min: '1', step: '1', 'aria-label': '跳到第几页', title: '跳到第几页：填页码后按回车', 'data-testid': 'anyview-pptx-show-jump' }, parent: bar });
		jump.addEventListener('keydown', (event) => {
			if (event.key !== 'Enter') return;
			event.preventDefault();
			event.stopPropagation();
			const number = Math.round(Number(jump.value));
			jump.value = '';
			jump.blur();
			void this.goTo(number);
		});
		const notes = press('备注：显示演讲者备注', '备注', () => {
			this.notesOn = !this.notesOn;
			notes.setAttribute('aria-pressed', String(this.notesOn));
			notes.title = this.notesOn ? '备注：隐藏演讲者备注' : '备注：显示演讲者备注';
			this.tell();
		}, 'anyview-pptx-show-notes-toggle');
		notes.setAttribute('aria-pressed', 'false');
		press('退出放映（Esc）', '退出放映', () => void this.end(), 'anyview-pptx-show-exit');
		// Where the slide could not be made ready to be played over the canvas, the show's own layer takes the presses on the slide.
		el.addEventListener('click', (event) => {
			if (!el.classList.contains('anyview-pptx-show-solid') || (event.target as HTMLElement).closest('button, input')) return;
			void this.next();
		});
		this.showing = true;
		deck.setLocked(true);
		host.classList.add('anyview-pptx-presenting');
		host.querySelector('.anyview-office-shadow-host')?.classList.add('anyview-pptx-presenting');
		// Listened for on the document the deck belongs to: the keys of a window apart never reach the main one.
		doc.addEventListener('fullscreenchange', this.onFullscreen);
		doc.addEventListener('keydown', this.onKey, true);
		// The deck's own container is put over the whole tab — which stands in for a full screen where the browser allows none, and where the
		// slide would be drawn only to the room the embed gives. Written inline, over whatever size the embed gave; in a full screen the
		// browser's own rules for the element come first, so it does no harm there. The slide is drawn whole: the zoom is fit while the show is on.
		this.kept = host.style.cssText;
		host.style.cssText = `${this.kept}${this.kept === '' || this.kept.endsWith(';') ? '' : ';'}position:fixed;inset:0;z-index:1000;width:100vw;height:100vh;height:100dvh;margin:0;background:var(--background-primary);`;
		if (host.requestFullscreen) await host.requestFullscreen().catch(() => undefined);
		await deck.setZoom('fit');
		// Where the show begins: the first slide shown when asked of it; else the slide the editor showed when it was asked for — read
		// again now that the editor has said — or the number given.
		const begins = atFirst ? 1 : this.from || from;
		const first = visible.find((one) => one.number >= begins) ?? visible[visible.length - 1]!;
		await this.display(first.number, null);
		el.focus();
	}

	/** The slides a show may see: every one that is not hidden. */
	private visible(): DeckSlide[] {
		return this.slides.filter((one) => !one.hidden);
	}

	/** Waits, a moment at most, for the editor to have said which slide it shows — as it has not just after it was reopened. */
	private async editorSettled(): Promise<void> {
		const { deck } = this.options;
		const began = performance.now();
		while (!deck.view.snapshot?.layout && performance.now() - began < SETTLE_WITHIN) await new Promise<void>((resolve) => window.setTimeout(resolve, 50));
	}

	/** Makes a slide ready to be shown — what it is drawn from — once. What could not be is kept note of, and said when it is shown. */
	private ensure(number: number): Promise<void> {
		let one = this.making.get(number);
		if (!one) {
			one = this.play
				.prepare(number)
				.catch((error: unknown) => {
					this.making.delete(number);
					this.faults.set(number, error instanceof Error ? error.message : String(error));
				})
				.then(() => undefined);
			this.making.set(number, one);
		}
		return one;
	}

	/** Shows a slide, coming on from the slide before it as the file says; the editor is told to show it too, so that its canvas is the slide. */
	private async display(number: number, previous: Sheet | null): Promise<void> {
		if (!this.showing || !this.el || !this.page) return;
		const { deck } = this.options;
		this.disarm();
		const told = this.page.textContent;
		setText(this.page, '正在准备…');
		// Told at once, so that the canvas is already on its way to the slide while what the slide is drawn from is made.
		const gone = deck.goTo(number);
		const ready = this.ensure(number);
		await Promise.all([ready, gone.catch(() => undefined)]);
		if (!this.showing || !this.el) return;
		const canvas = this.canvas();
		if (!canvas) throw new AppError('engine-unavailable', '编辑器还没有画出幻灯片');
		// Waited for once, for the slide to be on the canvas: a slide that is not played over it is shown as it is.
		await settledCanvas(canvas);
		if (!this.showing || !this.el) return;
		this.shown = number;
		const described = this.play.describe(number);
		const fault = this.faults.get(number) ?? null;
		this.el.classList.toggle('anyview-pptx-show-solid', fault !== null || !described);
		if (described && !fault) this.play.enter(number, previous ? { previous, transition: described.transition } : undefined);
		else this.play.stop();
		setText(this.page, told ?? '');
		this.tell();
		if (fault && this.notes) {
			this.faults.delete(number);
			this.notesOn = true;
			setText(this.notes, `这一页的动画无法播放，按静态页面放映：${fault}`);
			this.notes.hidden = false;
		}
		// The slides beside this one are made ready while it is shown.
		for (const beside of [this.turn(1), this.turn(-1)]) if (beside) void this.ensure(beside.number);
		this.arm();
		// The editor took the focus to itself in drawing the slide; the show — a dialog — has it back.
		this.el.focus({ preventScroll: true });
	}

	/** Says which slide is shown, and its notes when they are wanted. */
	private tell(): void {
		if (!this.page || !this.notes) return;
		const shown = this.visible();
		const at = shown.findIndex((one) => one.number === this.shown);
		setText(this.page, at >= 0 ? `${at + 1} / ${shown.length}` : `第 ${this.shown} 页（已隐藏）`);
		const notes = this.slides.find((one) => one.number === this.shown)?.notes ?? '';
		this.notes.hidden = !this.notesOn || notes === '';
		setText(this.notes, notes);
	}

	/** The next or the previous slide a show may see from the one shown; null past the last or before the first. */
	private turn(direction: 1 | -1): DeckSlide | null {
		const shown = this.visible();
		const at = shown.findIndex((one) => one.number === this.shown);
		return shown[at + direction] ?? null;
	}

	/** Goes on to the next slide; at the last, the show stays there. */
	private async advance(): Promise<void> {
		const target = this.turn(1);
		if (!target) return;
		await this.display(target.number, this.play.snapshot());
	}

	/** What a click, a key or a swipe to the left asks: what is still to play on the slide, and only then the next slide. */
	async next(): Promise<void> {
		if (!this.showing || this.turning) return;
		// What is still to play goes first — and is brought to rest by a press that comes while it plays.
		if (this.play.on && (this.play.pending || !this.play.resting)) {
			this.play.click();
			return;
		}
		this.turning = true;
		try {
			await this.advance();
		} finally {
			this.turning = false;
		}
	}

	/** Back to the slide before; at the first, the show stays there. */
	async back(): Promise<void> {
		if (!this.showing || this.turning) return;
		const target = this.turn(-1);
		if (!target) return;
		this.turning = true;
		try {
			await this.display(target.number, null);
		} finally {
			this.turning = false;
		}
	}

	/** To a slide by the number the user counts it by — a hidden one too, when it is asked for by its number. */
	async goTo(number: number): Promise<void> {
		if (!this.showing || this.turning) return;
		const target = this.slides.find((one) => one.number === number);
		if (!target) return;
		this.turning = true;
		try {
			await this.display(target.number, null);
		} finally {
			this.turning = false;
		}
	}

	/** Arms the slide's own time, when it goes on by itself and nothing is still to play on it. */
	private arm(): void {
		this.disarm();
		const after = this.play.describe(this.shown)?.transition.advanceAfter ?? null;
		if (after === null || !this.play.on || this.play.pending || !this.play.resting) return;
		this.timer = window.setTimeout(() => {
			this.timer = null;
			void this.advance();
		}, Math.max(0, after));
	}

	private disarm(): void {
		if (this.timer !== null) window.clearTimeout(this.timer);
		this.timer = null;
	}

	/** The keys of a show, taken on the document before the editor can have them: the editor takes the focus back to itself whenever a slide
	 * is drawn, so the keys would not come to the show's own layer after the first turn. */
	private readonly onKey = (event: KeyboardEvent): void => {
		if (!this.showing) return;
		const target = event.composedPath()[0];
		// The field a page number is typed in keeps its own keys, Enter above all; a button of the bar reached by Tab keeps Enter and the space.
		if (isElement(target, 'input') || (isElement(target, 'button') && ['Enter', 'NumpadEnter', ' '].includes(event.key))) return;
		const forward = ['ArrowRight', 'ArrowDown', 'PageDown', ' ', 'Enter', 'NumpadEnter'].includes(event.key);
		const back = ['ArrowLeft', 'ArrowUp', 'PageUp', 'Backspace'].includes(event.key);
		if (event.key !== 'Escape' && !forward && !back) return;
		event.preventDefault();
		event.stopPropagation();
		if (event.key === 'Escape') void this.end();
		else void (forward ? this.next() : this.back());
	};

	/** Gives the deck's container back its place and its style — to no style attribute at all when it had none. */
	private letGo(): void {
		const { host } = this.options;
		host.classList.remove('anyview-pptx-presenting');
		host.querySelector('.anyview-office-shadow-host')?.classList.remove('anyview-pptx-presenting');
		if (this.kept === '') host.removeAttribute('style');
		else host.style.cssText = this.kept;
	}

	/** Ends the show, and puts the deck as it was: the slide the user was on, what was chosen on it, and the zoom. */
	async end(): Promise<void> {
		const { host, deck } = this.options;
		if (!this.showing) return;
		this.showing = false;
		this.disarm();
		this.play.dispose();
		this.making.clear();
		this.faults.clear();
		const doc = host.ownerDocument;
		doc.removeEventListener('fullscreenchange', this.onFullscreen);
		doc.removeEventListener('keydown', this.onKey, true);
		this.letGo();
		if (doc.fullscreenElement === host) await doc.exitFullscreen().catch(() => undefined);
		this.el?.remove();
		this.el = null;
		deck.setLocked(false);
		if (this.zoom !== null) await deck.setZoom(this.zoom).catch(() => undefined);
		await deck.goTo(this.from).catch(() => undefined);
		// What was chosen is chosen again — on the slide it was chosen on, which is the one shown again.
		if (this.chosen.length > 0) await deck.choose(this.chosen).catch(() => undefined);
		this.options.after?.();
	}

	/** Ends the show without putting the deck back, for when the deck is going away. */
	dispose(): void {
		if (!this.showing) return;
		this.showing = false;
		this.disarm();
		this.play.dispose();
		const doc = this.options.host.ownerDocument;
		doc.removeEventListener('fullscreenchange', this.onFullscreen);
		doc.removeEventListener('keydown', this.onKey, true);
		this.letGo();
		this.el?.remove();
		this.el = null;
	}
}
