/**
 * What the deck draws over the editor's canvas, and what it takes from the pointer and the keyboard there.
 *
 * The editor chooses one object, resizes it by its handles and edits its text. Its own drag shows a frame where the object is going and nothing
 * of the object, has no line to line up by, no way to choose several objects, and it does not take a frame drawn over them. So, on a picture,
 * a shape or a group — and on any of several chosen together — the pointer is taken on the canvas here: a tap chooses, Shift or Ctrl adds to
 * the choice, a drag moves what is chosen, the objects shown where they are being taken and lines to the slide's middle and edges and to the
 * other objects, and a drag from an empty place draws a frame that chooses what it holds. The move is written once, when the pointer is let
 * go; Esc takes back what was being dragged. On an object that says something the pointer stays the editor's: a second tap on it starts the
 * editing of what it says, and the editor opens its keyboard for the text only when it took both taps itself — so its drag is the editor's
 * own there, frame and all. The pointer is let through too on a handle, which resizes; while text is edited; while another tool is on; on a
 * deck that is read only. The keyboard is taken the same way for the objects chosen — never while text is edited, so that what an input
 * method composes in Chinese is the editor's alone.
 */
import { isAppError } from '../../core/contracts';
import { documentOf, element } from '../../core/dom';
import { type DeckDocument, type DeckShape, roomOfAll, turnedOf } from './deck';

type Spot = { x: number; y: number };
type Box = { x: number; y: number; width: number; height: number };
type Line = { axis: 'x' | 'y'; at: number };
/** A pointer that went down on the canvas and is the deck's to see to until it is let go. */
type Press = {
	point: Spot;
	/** The object the pointer went down on; null for a frame drawn from an empty place. */
	hit: DeckShape | null;
	/** What a drag moves: the whole choice when the object is among it, the object alone otherwise. */
	moving: DeckShape[];
	/** Whether a tap adds to the choice or takes from it, instead of replacing it. */
	additive: boolean;
	moved: boolean;
	cancelled: boolean;
};

/** How far the pointer goes, in screen pixels, before a press is a drag. */
const DRAG_START = 4;
/** How close, in screen pixels, an edge or a middle must come to another for the drag to snap to it. */
const SNAP_WITHIN = 6;
/** How far outside the canvas, in screen pixels, a press still counts as on the slide. */
const EDGE_WITHIN = 1;
const FRAME_LOOK = 'border:1px solid #2f6fe4;background:rgba(47,111,228,0.12);';
const MOVING_LOOK = 'border:1.5px solid #2f6fe4;background:rgba(47,111,228,0.16);';
const CHOSEN_LOOK = 'border:1px solid #7fa6f0;';
const LINE_LOOK = '#e8483b';
/** What the arrow keys nudge by, by their names. */
const ARROWS: Record<string, 'left' | 'right' | 'up' | 'down'> = { ArrowLeft: 'left', ArrowRight: 'right', ArrowUp: 'up', ArrowDown: 'down' };

export class DeckCanvas {
	private layer: HTMLElement | null = null;
	private press: Press | null = null;
	/** A press that was left to the editor on an object that says something, to add it to the choice or take it from it when let go. */
	private passing: { point: Spot; id: string; additive: boolean; chosen: string[] } | null = null;
	/** Set while a press taken on the canvas is being given back to the editor, so that it is not taken again. */
	private replaying = false;
	private stopListening: (() => void) | null = null;
	private disposed = false;

	constructor(private readonly options: { host: HTMLElement; deck: DeckDocument; say: (message: string, tone?: 'info' | 'warning' | 'error') => void }) {
		// Listened for on the document the deck belongs to: the plugin's code runs in the main window, but the deck may be shown in a window
		// apart, whose presses and keys never reach the main document.
		const doc = documentOf(options.host);
		doc.addEventListener('pointerdown', this.onDown, true);
		doc.addEventListener('pointermove', this.onMove, true);
		doc.addEventListener('pointerup', this.onUp, true);
		doc.addEventListener('pointercancel', this.onUp, true);
		doc.addEventListener('keydown', this.onKey, true);
		// The deck says when the slide in view, the choice or the deck changed: the choice is drawn again, and the objects are read again so that
		// the next press finds them at hand.
		this.stopListening = this.options.deck.view.listen(() => {
			if (!this.press?.moved) this.showChoice();
			// Only when what was read is of a deck that has changed since: a read flushes what is being typed, and must not come with every tap.
			if (this.options.deck.engineReady && this.options.deck.peekShapes() === null) this.options.deck.shapes().catch(() => undefined);
		});
		// What the deck chooses, it shows through the editor by a press given back to it.
		this.options.deck.setSelecting((slideId, id, point) => this.replay(slideId, id, point));
	}

	/** The editor's shaded tree; null until the editor is shown. */
	private root(): ShadowRoot | null {
		return this.options.host.querySelector('.anyview-office-shadow-host')?.shadowRoot ?? null;
	}

	/** The canvas the slide is drawn on; null until the editor has drawn one. */
	private canvas(): HTMLElement | null {
		return this.root()?.querySelector<HTMLElement>('[data-testid="pptx-slide-canvas"]') ?? null;
	}

	/** Where the slide stands on the screen, and how much of an EMU a screen pixel is. */
	private frame(): { left: number; top: number; width: number; height: number; scale: number; room: { width: number; height: number } } | null {
		const canvas = this.canvas();
		if (!canvas) return null;
		const box = canvas.getBoundingClientRect();
		const room = this.options.deck.room;
		if (box.width <= 0 || room.width <= 0 || room.height <= 0) return null;
		return { left: box.left, top: box.top, width: box.width, height: box.height, scale: box.width / room.width, room };
	}

	/** A point on the screen as a point on the slide, in EMU from its top left corner; null for a point off the slide's canvas. */
	private onSlide(point: Spot): Spot | null {
		const frame = this.frame();
		// A point a hair outside still counts: the edge of the canvas is the edge of the slide.
		if (!frame || point.x < frame.left - EDGE_WITHIN || point.y < frame.top - EDGE_WITHIN || point.x > frame.left + frame.width + EDGE_WITHIN || point.y > frame.top + frame.height + EDGE_WITHIN) return null;
		return { x: (point.x - frame.left) / frame.scale, y: (point.y - frame.top) / frame.scale };
	}

	/** The object a point on the slide is over, the one over all the others first; a turned object is asked in its own frame, turned back. */
	private hit(shapes: DeckShape[], spot: Spot): DeckShape | null {
		for (let at = shapes.length - 1; at >= 0; at--) {
			const one = shapes[at];
			if (!one) continue;
			const turn = (one.rotationDeg * Math.PI) / 180;
			const dx = spot.x - (one.x + one.width / 2);
			const dy = spot.y - (one.y + one.height / 2);
			const within = Math.abs(dx * Math.cos(turn) + dy * Math.sin(turn)) <= one.width / 2 && Math.abs(dy * Math.cos(turn) - dx * Math.sin(turn)) <= one.height / 2;
			if (within) return one;
		}
		return null;
	}

	/** Keeps an event from the editor, and from what the page would do with it. */
	private take(event: Event): void {
		event.stopPropagation();
		event.preventDefault();
	}

	private run(action: () => Promise<unknown>): void {
		action().catch((error: unknown) => {
			if (isAppError(error) && error.code === 'engine-unavailable') return;
			this.options.say(error instanceof Error ? error.message : String(error), 'error');
		});
	}

	/** The layer over the canvas, made where the canvas is; it takes no pointer itself. */
	private over(): HTMLElement | null {
		const holder = this.canvas()?.parentElement;
		if (!holder) return null;
		if (!this.layer?.isConnected) {
			const one = element(holder.ownerDocument, 'div', { cls: 'anyview-pptx-layer', attr: { 'aria-hidden': 'true' }, parent: holder });
			this.layer = one;
		}
		return this.layer;
	}

	/** Puts a box on the layer: a place on the slide, in EMU, with how it looks. */
	private put(box: Box, look: string): void {
		const layer = this.layer;
		const room = this.options.deck.room;
		if (!layer || room.width <= 0 || room.height <= 0) return;
		const one = element(layer.ownerDocument, 'div', { parent: layer });
		one.style.cssText = `position:absolute;box-sizing:border-box;left:${(box.x / room.width) * 100}%;top:${(box.y / room.height) * 100}%;width:${(box.width / room.width) * 100}%;height:${(box.height / room.height) * 100}%;${look}`;
	}

	/** Puts a line on the layer: across the slide at a place down it, or down it at a place across. */
	private putLine(line: Line): void {
		this.put(line.axis === 'x' ? { x: line.at, y: 0, width: 0, height: this.options.deck.room.height } : { x: 0, y: line.at, width: this.options.deck.room.width, height: 0 }, line.axis === 'x' ? `border-left:1px solid ${LINE_LOOK};` : `border-top:1px solid ${LINE_LOOK};`);
	}

	private clear(): void {
		if (this.layer) while (this.layer.firstChild) this.layer.removeChild(this.layer.firstChild);
	}

	/** Draws what is chosen besides the object the editor shows as chosen, which it draws itself. */
	private showChoice(): void {
		this.clear();
		const chosen = this.options.deck.selection().shapes;
		if (chosen.length < 2) return;
		const shapes = this.options.deck.peekShapes();
		if (!shapes || !this.over()) return;
		for (const one of shapes) {
			if (chosen.includes(one.id) && one.id !== chosen[chosen.length - 1]) this.put(turnedOf(one), CHOSEN_LOOK);
		}
	}

	/** Where a drag is taking its objects once it snaps to what is near, with the lines that show what it snapped to. */
	private snap(moving: DeckShape[], others: DeckShape[], raw: Spot): Spot & { lines: Line[] } {
		const room = this.options.deck.room;
		const within = SNAP_WITHIN / (this.frame()?.scale ?? 1);
		const taken = moving.map(turnedOf);
		const all = roomOfAll(taken);
		// What may be lined up with: the slide's edges and middle, and the edges and middles of what stays.
		const still: Box[] = [{ x: 0, y: 0, width: room.width, height: room.height }, ...others.map(turnedOf)];
		const places = (box: Box, axis: 'x' | 'y'): number[] => [box[axis], box[axis] + box[axis === 'x' ? 'width' : 'height'] / 2, box[axis] + box[axis === 'x' ? 'width' : 'height']];
		const out = { ...raw, lines: [] as Line[] };
		for (const axis of ['x', 'y'] as const) {
			const mine = [...taken, all].flatMap((box) => places(box, axis));
			// How much further, or back, the drag would take its objects to line up with the nearest place, and where that place is.
			let best = { distance: within, to: raw[axis], at: 0, found: false };
			for (const target of still.flatMap((box) => places(box, axis))) {
				for (const place of mine) {
					const distance = Math.abs(place + raw[axis] - target);
					if (distance < best.distance) best = { distance, to: target - place, at: target, found: true };
				}
			}
			if (best.found) {
				out[axis] = best.to;
				out.lines.push({ axis, at: best.at });
			}
		}
		return out;
	}

	private readonly onDown = (event: PointerEvent): void => {
		const deck = this.options.deck;
		if (this.disposed || this.replaying || event.button !== 0 || this.press) return;
		// Only a press inside the editor's own tree: a dialog of the tools may lie over the slide on the screen, and it is not the slide.
		const host = this.options.host.querySelector('.anyview-office-shadow-host');
		if (!host || !event.composedPath().includes(host)) return;
		const first = event.composedPath()[0] ?? null;
		// A handle of the editor's resizes and turns is the editor's own.
		if (first && 'closest' in first && typeof (first as Element).closest === 'function' && (first as Element).closest('[data-testid^="pptx-resize"],[data-testid^="pptx-rotate"]')) return;
		// The press is on the slide when the pointer is over the canvas, whatever the editor draws over it there: its frame for an object
		// already chosen is no canvas, and a press on it moves the object as much as one on the object itself.
		if (!this.onSlide({ x: event.clientX, y: event.clientY })) return;
		if (deck.readOnly || deck.busy) return;
		// While text is edited the pointer places the caret and chooses words: it is the editor's.
		if (deck.view.selection?.target.kind === 'text') return;
		// Only the choosing tool takes the pointer; with the text box or a shape on, a drag draws one.
		const tool = deck.engineReady ? deck.engine.commands.getState('tool', { value: 'select' }) : null;
		if (!tool || !tool.active) return;
		const shapes = deck.peekShapes();
		if (!shapes) {
			// Not at hand for this press: it is read for the next, and this one is the editor's own.
			deck.shapes().catch(() => undefined);
			return;
		}
		const point = { x: event.clientX, y: event.clientY };
		const spot = this.onSlide(point);
		const hit = spot ? this.hit(shapes, spot) : null;
		const chosen = deck.selection().shapes;
		const additive = event.shiftKey || event.ctrlKey || event.metaKey || deck.additive;
		// A press on what says something, unless several are chosen and it is among them, is the editor's own: a second tap on it in quick time
		// starts the editing of what it says, and the editor opens its keyboard for the text only when it took both taps itself. Its drag is its
		// own too. What is chosen is still added to or taken from here when Shift or Ctrl is held.
		if (hit && hit.stories.length > 0 && !(chosen.length >= 2 && chosen.includes(hit.id))) {
			this.passing = { point, id: hit.id, additive, chosen: [...chosen] };
			return;
		}
		// The press is kept from the editor, but not from the page: the focus still goes to the slide with it, as it would have.
		event.stopPropagation();
		this.press = { point, hit, moving: hit && chosen.includes(hit.id) ? shapes.filter((one) => chosen.includes(one.id)) : hit ? [hit] : [], additive, moved: false, cancelled: false };
	};

	private readonly onMove = (event: PointerEvent): void => {
		const press = this.press;
		if (!press) return;
		this.take(event);
		const point = { x: event.clientX, y: event.clientY };
		if (!press.moved && Math.hypot(point.x - press.point.x, point.y - press.point.y) < DRAG_START) return;
		press.moved = true;
		if (press.cancelled) return;
		this.draw(press, point);
	};

	private readonly onUp = (event: PointerEvent): void => {
		if (this.replaying) return;
		// A press that was the editor's own, let go without a drag: with Shift or Ctrl held it added to the choice or took from it.
		const passing = this.passing;
		this.passing = null;
		const point = { x: event.clientX, y: event.clientY };
		if (!this.press) {
			// Without Shift or Ctrl the editor's own choice is the choice; the deck only follows it.
			if (passing?.additive && event.type !== 'pointercancel' && Math.hypot(point.x - passing.point.x, point.y - passing.point.y) < DRAG_START) {
				const next = passing.chosen.includes(passing.id) ? passing.chosen.filter((id) => id !== passing.id) : [...passing.chosen, passing.id];
				this.run(() => this.options.deck.choose(next));
			}
			return;
		}
		const press = this.press;
		this.press = null;
		this.take(event);
		this.clear();
		if (press.cancelled || event.type === 'pointercancel') {
			this.showChoice();
			return;
		}
		if (!press.moved) {
			this.tap(press);
			return;
		}
		if (press.hit && press.moving.length > 0) this.drop(press, point);
		else this.framed(point, press.point);
	};

	/** What is drawn while the pointer is down and moving: the frame, or the objects where they are being taken and the lines they snapped to. */
	private draw(press: Press, point: Spot): void {
		this.clear();
		if (!this.over()) return;
		const spot = this.onSlide(point);
		if (!spot) return;
		if (!press.hit) {
			const from = this.onSlide(press.point);
			if (from) this.put({ x: Math.min(from.x, spot.x), y: Math.min(from.y, spot.y), width: Math.abs(spot.x - from.x), height: Math.abs(spot.y - from.y) }, FRAME_LOOK);
			return;
		}
		const taken = this.snapped(press, spot);
		for (const one of press.moving) this.put({ ...turnedOf(one), x: turnedOf(one).x + taken.x, y: turnedOf(one).y + taken.y }, MOVING_LOOK);
		for (const line of taken.lines) this.putLine(line);
	}

	/** How far a drag has taken its objects, snapped to what is near. */
	private snapped(press: Press, spot: Spot): Spot & { lines: Line[] } {
		const from = this.onSlide(press.point);
		const shapes = this.options.deck.peekShapes() ?? press.moving;
		const raw = { x: spot.x - (from?.x ?? spot.x), y: spot.y - (from?.y ?? spot.y) };
		return this.snap(press.moving, shapes.filter((one) => !press.moving.some((it) => it.id === one.id)), raw);
	}

	/** A tap: it chooses the object it is on — added to or taken from the choice — or, on an empty place, chooses nothing. */
	private tap(press: Press): void {
		const deck = this.options.deck;
		// The keyboard goes with the choice: when the press was on the editor's frame for an object, the focus may have gone nowhere.
		if (!this.root()?.activeElement) this.canvas()?.closest<HTMLElement>('[tabindex]')?.focus({ preventScroll: true });
		const chosen = deck.selection().shapes;
		const hit = press.hit;
		let next: string[];
		if (!hit) next = [];
		else if (press.additive && chosen.includes(hit.id)) next = chosen.filter((id) => id !== hit.id);
		else if (press.additive) next = [...chosen, hit.id];
		else next = [hit.id];
		this.run(() => deck.choose(next, press.point));
	}

	/**
	 * Has the editor show an object as the one chosen by giving it back the press that was taken on the object, where it was made; from there it
	 * is the editor's own choice, with its handles, and a double click on any text is still its own to start. Where no press was — an object
	 * chosen for it after a change in the file — the press is made in the middle of the object.
	 */
	private async replay(slideId: string, id: string, point: Spot | null): Promise<void> {
		const deck = this.options.deck;
		const frame = this.frame();
		const canvas = this.canvas();
		const one = deck.peekShapes()?.find((shape) => shape.id === id) ?? null;
		if (!frame || !canvas || !one) {
			await deck.chooseThroughNavigation(slideId, id);
			return;
		}
		const at = point ?? { x: frame.left + (one.x + one.width / 2) * frame.scale, y: frame.top + (one.y + one.height / 2) * frame.scale };
		const common = { bubbles: true, cancelable: true, composed: true, view: window, clientX: at.x, clientY: at.y, screenX: at.x, screenY: at.y, button: 0, buttons: 0, detail: 1, pointerId: 1, pointerType: 'mouse', isPrimary: true };
		// What is given back is not taken again.
		this.replaying = true;
		try {
			canvas.dispatchEvent(new PointerEvent('pointerdown', { ...common, buttons: 1 }));
			canvas.dispatchEvent(new MouseEvent('mousedown', { ...common, buttons: 1 }));
			canvas.dispatchEvent(new PointerEvent('pointerup', common));
			canvas.dispatchEvent(new MouseEvent('mouseup', common));
			canvas.dispatchEvent(new MouseEvent('click', common));
		} finally {
			this.replaying = false;
		}
	}

	/** A drag let go: what it moved is written to where it was taken, in one step of the history; nothing moved, nothing is written. */
	private drop(press: Press, point: Spot): void {
		const deck = this.options.deck;
		const spot = this.onSlide(point);
		if (!spot) return;
		const taken = this.snapped(press, spot);
		this.showChoice();
		if (taken.x === 0 && taken.y === 0) return;
		const moved = { x: Math.round(taken.x), y: Math.round(taken.y) };
		const movedIds = press.moving.map((one) => one.id);
		this.run(async () => {
			await deck.moveBy(moved.x, moved.y, movedIds);
			if (taken.lines.length > 0) this.options.say('已对齐到参考线');
		});
	}

	/** A frame let go: the objects it holds are chosen; an empty frame chooses nothing. */
	private framed(point: Spot, from: Spot): void {
		const deck = this.options.deck;
		const shapes = deck.peekShapes();
		if (!shapes) return;
		const a = this.onSlide(from);
		const b = this.onSlide(point);
		if (!a || !b) return;
		const held: Box = { x: Math.min(a.x, b.x), y: Math.min(a.y, b.y), width: Math.abs(b.x - a.x), height: Math.abs(b.y - a.y) };
		const inside = shapes.filter((one) => {
			const taken = turnedOf(one);
			return taken.x < held.x + held.width && taken.x + taken.width > held.x && taken.y < held.y + held.height && taken.y + taken.height > held.y;
		});
		this.run(() => deck.choose(inside.map((one) => one.id), point));
	}

	private readonly onKey = (event: KeyboardEvent): void => {
		const deck = this.options.deck;
		if (this.disposed || deck.readOnly || deck.busy) return;
		if (event.key === 'Escape' && this.press?.moved) {
			// What was being dragged goes back to where it came from; nothing is written when the pointer is let go.
			this.press.cancelled = true;
			this.take(event);
			this.clear();
			this.showChoice();
			return;
		}
		// Only what is keyed to the slide — its canvas holds the focus — with objects chosen and no text being edited.
		if (!this.root()?.activeElement || deck.view.selection?.target.kind === 'text') return;
		const chosen = deck.selection().shapes;
		if (event.key === 'Escape' && chosen.length > 0) {
			// What is chosen is let go; the editor's own way of clearing its selection leaves the deck's choice alone.
			this.take(event);
			this.run(() => deck.choose([]));
			return;
		}
		const key = event.key.length === 1 ? event.key.toLowerCase() : event.key;
		const mod = event.metaKey || event.ctrlKey;
		const arrow = ARROWS[key];
		if (arrow && chosen.length > 0) {
			this.take(event);
			this.run(() => deck.nudge(arrow, event.shiftKey));
		} else if ((key === 'Backspace' || key === 'Delete') && chosen.length > 0) {
			this.take(event);
			this.run(() => deck.remove().then(() => undefined));
		} else if (mod && key === 'z' && !event.altKey) {
			this.take(event);
			this.run(() => (event.shiftKey ? deck.redo() : deck.undo()).then(() => undefined));
		} else if (mod && key === 'y' && chosen.length > 0) {
			this.take(event);
			this.run(() => deck.redo().then(() => undefined));
		} else if (mod && key === 'a' && chosen.length > 0) {
			this.take(event);
			this.run(async () => {
				const all = await deck.shapes();
				await deck.choose(all.map((one) => one.id));
			});
		} else if (mod && !event.shiftKey && key === 'c' && chosen.length > 0) {
			this.take(event);
			this.run(() => deck.copy());
		} else if (mod && key === 'x' && chosen.length > 0) {
			this.take(event);
			this.run(async () => {
				await deck.copy();
				await deck.remove();
			});
		} else if (mod && !event.shiftKey && key === 'v') {
			this.take(event);
			this.run(() => deck.paste());
		} else if (mod && key === 'd' && chosen.length > 0) {
			this.take(event);
			this.run(() => deck.duplicateShapes().then(() => undefined));
		} else if (mod && event.shiftKey && key === 'g' && chosen.length > 0) {
			this.take(event);
			this.run(() => deck.ungroup());
		} else if (mod && !event.shiftKey && key === 'g' && chosen.length >= 2) {
			this.take(event);
			this.run(() => deck.group());
		}
	};

	dispose(): void {
		this.disposed = true;
		this.press = null;
		this.passing = null;
		this.options.deck.setSelecting(null);
		const doc = documentOf(this.options.host);
		doc.removeEventListener('pointerdown', this.onDown, true);
		doc.removeEventListener('pointermove', this.onMove, true);
		doc.removeEventListener('pointerup', this.onUp, true);
		doc.removeEventListener('pointercancel', this.onUp, true);
		doc.removeEventListener('keydown', this.onKey, true);
		this.stopListening?.();
		this.stopListening = null;
		this.layer?.remove();
		this.layer = null;
	}
}
