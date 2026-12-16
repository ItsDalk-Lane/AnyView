/**
 * What a slide shows while its animations play, worked out from the time tree — never from the file's being changed. The editor draws a
 * slide as it stands before anything moves and knows nothing of the tree; what moves is drawn over its canvas, each object on a layer of
 * its own, cut out of two drawings the editor makes of a copy: one over white, one over a colour nothing else is. The state at any moment
 * is worked out from the clock alone, so that stopping, going back or leaving the slide needs nothing undone — the next moment is worked
 * out again from what has been clicked and when.
 */
import { AppError } from '../../core/contracts';
import { DocxPackage, type XmlElement, type XmlDocument, childIn, parseXml, rootOf } from '../docx/package';
import { removeShapesIn, writeBox } from './shapes';
import { LAYOUT_RELATIONSHIP, PPT, leadingTo } from './slides';
import type { EffectRecord } from './timing';

const P = PPT.p;
const A = PPT.a;
const RELATIONSHIP = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
/** How much room is left around an object on every side for what it draws outside its box: an outline, a shadow. */
const MARGIN = 0.03;

/** A box on a slide, in EMU from its top left corner. */
export type Rect = { x: number; y: number; width: number; height: number };
/** An object of a slide as the deck shows it, for what is drawn over the slide's background. */
export type Standing = {
	/** The number the file gives the object on its slide. */
	id: number;
	/** The room the object takes, its turn counted. */
	box: Rect;
	/** Clockwise, in degrees. */
	turn: number;
	/** Whether it takes its place from its layout or master, as a placeholder does that was not moved on its page. */
	inherited: boolean;
};
/** What a slide is drawn from while its animations play. */
export type Cast = {
	/** Copies of the deck for the painter, the slide in each as it is to be drawn: the first the slide as the editor draws it, without what stands over its background — or whole when nothing does — and the rest with one group of those alone, over white and over the key colour. */
	scenes: Array<{ white: Uint8Array; key: Uint8Array | null; objects: number[] }>;
	/** What stands over the background, bottom first: from which scene's drawing it is cut, and from where in it. */
	layers: Array<{ id: number; scene: number; range: Rect }>;
};

const overlaps = (one: Rect, other: Rect): boolean => one.x < other.x + other.width && other.x < one.x + one.width && one.y < other.y + other.height && other.y < one.y + one.height;
/** The box grown about its centre. */
const grown = (box: Rect, by: number): Rect => ({ x: box.x + (box.width - box.width * by) / 2, y: box.y + (box.height - box.height * by) / 2, width: box.width * by, height: box.height * by });

/** The room an object may cover while its effects play: its box, with where they take it, and a margin for what it draws outside itself. */
function rangeOf(box: Rect, names: Array<EffectRecord['name']>, room: Rect): Rect {
	let out = { ...box };
	// It comes in from the left, half the slide away; it grows about its centre.
	if (names.includes('fly')) out = { x: out.x - FLY_FROM * room.width, y: out.y, width: out.width + FLY_FROM * room.width, height: out.height };
	if (names.includes('grow')) out = grown(out, GROW_TO);
	const margin = Math.round(Math.max(room.width, room.height) * MARGIN);
	return { x: out.x - margin, y: out.y - margin, width: out.width + 2 * margin, height: out.height + 2 * margin };
}

/** Every child element of a node, in their order. */
function elementsUnder(node: XmlDocument | XmlElement | null): XmlElement[] {
	const out: XmlElement[] = [];
	if (!node) return out;
	for (let index = 0; index < node.childNodes.length; index++) {
		const child = node.childNodes.item(index) as XmlElement | null;
		if (child && child.nodeType === 1) out.push(child);
	}
	return out;
}
const isObject = (one: XmlElement): boolean => one.namespaceURI === P && one.localName !== null && ['sp', 'pic', 'graphicFrame', 'grpSp'].includes(one.localName);
/** The properties that name an object: its id and its name. */
function namingOf(one: XmlElement): XmlElement | null {
	for (const local of ['nvSpPr', 'nvPicPr', 'nvGraphicFramePr', 'nvGrpSpPr']) {
		const found = childIn(one, P, local);
		if (found) return childIn(found, P, 'cNvPr');
	}
	return null;
}
/** Whether an object is a placeholder of its layout: the empty ones of a layout or a master say only what the pages take from them. */
const isPlaceholder = (one: XmlElement): boolean => {
	for (const local of ['nvSpPr', 'nvPicPr', 'nvGraphicFramePr', 'nvGrpSpPr']) {
		const holder = childIn(one, P, local);
		if (holder && childIn(childIn(holder, P, 'nvPr'), P, 'ph')) return true;
	}
	return false;
};

/** Takes off a master or a layout what it shows on a page — its background and its objects — keeping its empty placeholders, which only say what a page takes from them. */
function stripped(pkg: DocxPackage, part: string | null, kind: '布局' | '母版'): void {
	const doc = part ? pkg.xml(part) : null;
	const cSld = doc ? childIn(doc.documentElement, P, 'cSld') : null;
	if (!doc || !cSld) throw new AppError('unsupported', `找不到这一页幻灯片所用的${kind}部件`);
	const background = childIn(cSld, P, 'bg');
	if (background) cSld.removeChild(background);
	const tree = childIn(cSld, P, 'spTree');
	if (tree) for (const one of elementsUnder(tree)) if (isObject(one) && !isPlaceholder(one)) tree.removeChild(one);
	pkg.setXml(part!, doc);
}

/** The deck as bytes with the slide filled with one colour and nothing else behind its objects. */
async function filled(pkg: DocxPackage, part: string, colour: string): Promise<Uint8Array> {
	const doc = pkg.xml(part)!;
	const cSld = childIn(rootOf(doc), P, 'cSld')!;
	const old = childIn(cSld, P, 'bg');
	if (old) cSld.removeChild(old);
	const made = rootOf(parseXml(`<p:bg xmlns:p="${P}" xmlns:a="${A}"><p:bgPr><a:solidFill><a:srgbClr val="${colour}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>`, 'background'));
	cSld.insertBefore(doc.importNode(made, true), cSld.firstChild);
	pkg.setXml(part, doc);
	return pkg.bytes();
}

/**
 * What a slide is drawn from while its animations play, as copies of the deck: one with nothing of what an effect moves — the background as
 * the editor draws it — and, for each group of those that never cover one another, one holding that group alone over white and over the key
 * colour, so that the painter gives each object on its own. An object that stands above a moved one, where that one may come to be while
 * it plays, is drawn on its own too, so that it keeps covering it as the file has it.
 */
export async function castIn(pkg: DocxPackage, part: string, effects: EffectRecord[], standing: Standing[], room: Rect): Promise<Cast> {
	const base = await pkg.bytes();
	const moved = new Map<number, Array<EffectRecord['name']>>();
	for (const one of effects) if (one.name !== 'other') moved.set(one.target, [...(moved.get(one.target) ?? []), one.name]);
	const targets = new Set(moved.keys());
	const first = standing.findIndex((one) => targets.has(one.id));
	const ranges = new Map(standing.map((one) => [one.id, rangeOf(one.box, moved.get(one.id) ?? [], room)] as const));
	const empty: Cast = { scenes: [{ white: base, key: null, objects: [] }], layers: [] };
	// Nothing moves: the slide as the editor draws it is all the play needs — for how the slide comes on, if for nothing else.
	if (first < 0) return empty;
	const over = standing.slice(first).filter((one, at) => targets.has(one.id) || standing.slice(first, first + at).some((below) => targets.has(below.id) && overlaps(ranges.get(below.id)!, one.box)));
	const cast: Cast = { scenes: [], layers: [] };
	// The background: the slide as the editor draws it, without what stands over it.
	const back = await DocxPackage.open(base);
	removeShapesIn(back, part, over.map((one) => one.id));
	cast.scenes.push({ white: await back.bytes(), key: null, objects: [] });
	// Those that never cover one another — each where the other may come to be — are drawn together.
	const groups: Standing[][] = [];
	for (const one of over) {
		const range = ranges.get(one.id)!;
		const into = groups.find((group) => group.every((other) => !overlaps(range, other.box) && !overlaps(ranges.get(other.id)!, one.box)));
		if (into) into.push(one);
		else groups.push([one]);
	}
	// Read without opening anything as a tree: the deck itself is left exactly as it stands.
	const layoutPart = leadingTo(pkg, part, LAYOUT_RELATIONSHIP)[0] ?? null;
	const masterPart = layoutPart ? (leadingTo(pkg, layoutPart, `${RELATIONSHIP}/slideMaster`)[0] ?? null) : null;
	for (const [at, group] of groups.entries()) {
		const alone = await DocxPackage.open(base);
		const keep = new Set(group.map((one) => one.id));
		// Everything else on the slide goes, with what only it led to.
		removeShapesIn(alone, part, standing.map((one) => one.id).filter((id) => !keep.has(id)));
		// A placeholder is written where it was shown: nothing is left above it to say.
		const doc = alone.xml(part)!;
		const tree = childIn(childIn(rootOf(doc), P, 'cSld'), P, 'spTree')!;
		for (const one of elementsUnder(tree)) {
			const shown = group.find((it) => it.id === Number(namingOf(one)?.getAttribute('id')));
			if (shown?.inherited) writeBox(doc, one, { ...shown.box, rotationDeg: shown.turn, flipH: false, flipV: false });
		}
		stripped(alone, layoutPart, '布局');
		stripped(alone, masterPart, '母版');
		cast.scenes.push({ white: await filled(alone, part, 'FFFFFF'), key: await filled(alone, part, 'FF00FF'), objects: group.map((one) => one.id) });
		for (const one of group) cast.layers.push({ id: one.id, scene: at + 1, range: ranges.get(one.id)! });
	}
	// Bottom first, as the file has them.
	cast.layers.sort((one, other) => standing.findIndex((it) => it.id === one.id) - standing.findIndex((it) => it.id === other.id));
	return cast;
}

/** How an object is shown at a moment: whether at all, how much of it, and how it is moved and sized from where the file puts it. */
export type Shown = { visible: boolean; alpha: number; /** Across and down, as a share of the slide's width and height. */ dx: number; dy: number; scale: number };
/** How far it flies in, as a share of the slide's width, as the tree's own values have it. */
export const FLY_FROM = 0.5;
/** How much an emphasis grows an object, as the tree's own values have it. */
export const GROW_TO = 1.5;

/** How far into its click each effect starts, in ms: with the click, or when the one before it in the click ends and its own delay has passed. */
export function offsetsOf(effects: EffectRecord[]): Map<number, number> {
	const out = new Map<number, number>();
	let click = 0;
	let end = 0;
	for (const one of effects) {
		if (one.click !== click) {
			click = one.click;
			end = 0;
		}
		const start = one.trigger === 'after' ? end + one.delay : one.delay;
		out.set(one.id, start);
		end = Math.max(end, start + one.duration);
	}
	return out;
}

/** The same number without its sign when it is nothing: minus zero reads as a move. */
const whole = (value: number): number => (value === 0 ? 0 : value);

/**
 * What every object an effect moves shows at `now`: `clicks` says, for each click of the slide from the first, when it was made — null
 * while it was not. An object brought in by an effect is not there until its effect starts; one the slide simply has is there throughout.
 */
export function shownAt(effects: EffectRecord[], clicks: ReadonlyArray<number | null>, now: number): Map<number, Shown> {
	const offsets = offsetsOf(effects);
	const targets = [...new Set(effects.map((one) => one.target))];
	const shown = new Map<number, Shown>();
	for (const target of targets) {
		const enters = effects.some((one) => one.target === target && one.kind === 'entr');
		shown.set(target, { visible: !enters, alpha: 1, dx: 0, dy: 0, scale: 1 });
	}
	for (const one of effects) {
		const made = clicks[one.click - 1] ?? null;
		if (made === null) continue;
		const into = now - made - (offsets.get(one.id) ?? 0);
		if (into < 0) continue;
		const progress = one.duration <= 0 ? 1 : Math.min(1, into / one.duration);
		const state = shown.get(one.target) ?? { visible: true, alpha: 1, dx: 0, dy: 0, scale: 1 };
		switch (one.name) {
			case 'appear':
				shown.set(one.target, { ...state, visible: true, alpha: 1 });
				break;
			case 'fade':
				shown.set(one.target, { ...state, visible: true, alpha: progress });
				break;
			case 'fly':
				shown.set(one.target, { ...state, visible: true, alpha: 1, dx: whole(-FLY_FROM * (1 - progress)) });
				break;
			case 'grow':
				shown.set(one.target, { ...state, visible: true, scale: whole(1 + (GROW_TO - 1) * progress) });
				break;
			case 'fadeOut':
				shown.set(one.target, { ...state, visible: progress < 1, alpha: whole(1 - progress) });
				break;
			case 'disappear':
				shown.set(one.target, { ...state, visible: false });
				break;
			default:
				// An effect the deck does not know is not played; its object is there once it has started, as a slide would have it.
				shown.set(one.target, { ...state, visible: true, alpha: 1 });
		}
	}
	return shown;
}

/** A drawing the editor made: its pixels, row by row, in red, green, blue and how much of each is there. */
export type Pixels = { width: number; height: number; data: Uint8ClampedArray };
/** The colour a copy is drawn over to tell an object from what is behind it: a magenta no slide is drawn in. */
export const KEY: readonly [number, number, number] = [255, 0, 255];

/**
 * Cuts an object out of two drawings the editor made of the same copy of a slide — one over white, one over the key colour — giving the
 * object alone, see-through where it is not and at its edges as much of it as there is. A pixel of the first is the object over white, of
 * the second the same object over the key colour; how much of the object is in the pixel is read from the difference, and its colour
 * from the first with the white taken out.
 */
export function cutOut(overWhite: Pixels, overKey: Pixels): Pixels {
	if (overWhite.width !== overKey.width || overWhite.height !== overKey.height) throw new Error('两张图不一样大');
	const out = new Uint8ClampedArray(overWhite.data.length);
	for (let at = 0; at < out.length; at += 4) {
		// Over the key colour a pixel has no green but what the object brings; over white it has all the green there is.
		const there = 1 - (overWhite.data[at + 1]! - overKey.data[at + 1]!) / 255;
		if (there < 0.02) continue;
		out[at + 3] = Math.round(255 * Math.min(1, there));
		for (const channel of [0, 1, 2]) {
			// What the pixel shows over white is the object and, where the object is not, white.
			out[at + channel] = Math.max(0, Math.min(255, Math.round((overWhite.data[at + channel]! - (1 - there) * 255) / there)));
		}
	}
	return { width: overWhite.width, height: overWhite.height, data: out };
}

/** Whether any two of the boxes overlap: where they do not, one drawing serves them all. */
export function apart(boxes: Array<{ x: number; y: number; width: number; height: number }>): boolean {
	for (const [index, one] of boxes.entries()) {
		for (const other of boxes.slice(index + 1)) {
			if (one.x < other.x + other.width && other.x < one.x + one.width && one.y < other.y + other.height && other.y < one.y + one.height) return false;
		}
	}
	return true;
}
