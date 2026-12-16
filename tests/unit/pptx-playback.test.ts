import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { DocxPackage, childIn, elementsIn, joinPart, type XmlElement } from '../../src/office/docx/package';
import { addEffectIn, effectsIn, type EffectRecord } from '../../src/office/pptx/timing';
import { shapesIn } from '../../src/office/pptx/shapes';
import { deckProblems } from '../../src/office/pptx/slides';
import { apart, castIn, cutOut, offsetsOf, shownAt, type Standing } from '../../src/office/pptx/playback';

const P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const fixture = (name: string): Uint8Array => new Uint8Array(readFileSync(join(import.meta.dirname, `../fixtures/source/${name}`)));
const SLIDE = 'ppt/slides/slide1.xml';
/** A wide slide, 13.33 by 7.5 inches, as the samples are. */
const ROOM = { x: 0, y: 0, width: 12_192_000, height: 6_858_000 };
/** The ids of the objects a slide holds at the top, bottom first. */
const objectsOn = (pkg: DocxPackage, part: string): number[] => shapesIn(pkg, part).map((one) => one.id);
/** What a part's tree of objects holds at the top, and whether its page has a background of its own. */
const layoutOf = (pkg: DocxPackage, part: string): { objects: number[]; placeholders: number; background: string | null } => {
	const root = pkg.xml(part)!.documentElement!;
	const cSld = childIn(root, P, 'cSld')!;
	const tree = childIn(cSld, P, 'spTree')!;
	const objects = [...tree.childNodes].filter((one): one is XmlElement => one.nodeType === 1 && one.localName !== 'nvGrpSpPr' && one.localName !== 'grpSpPr');
	const bg = childIn(cSld, P, 'bg');
	return { objects: objects.map((one) => Number(elementsIn(one, P, 'cNvPr')[0]?.getAttribute('id'))), placeholders: objects.filter((one) => elementsIn(one, P, 'ph').length > 0).length, background: bg ? elementsIn(bg, A, 'srgbClr')[0]?.getAttribute('val') ?? '' : null };
};
/** The deck as it stands, as the deck's editor shows it: every object where the file puts it. */
const standingIn = (pkg: DocxPackage, part: string): Standing[] => shapesIn(pkg, part).map((one) => ({ id: one.id, box: { x: one.x, y: one.y, width: one.width, height: one.height }, turn: one.rotationDeg, inherited: false }));

/** An effect as it is read from a slide, with what matters to how it plays. */
const effect = (id: number, target: number, name: EffectRecord['name'], kind: EffectRecord['kind'], trigger: EffectRecord['trigger'], delay: number, duration: number, click = 1): EffectRecord =>
	({ id, target, kind, preset: 0, subtype: 0, name, trigger, delay, duration, click, order: id });
/** A drawing of `width` by `height` filled one way inside a box and another way outside it. */
function drawing(width: number, height: number, inside: [number, number, number], box: { x: number; y: number; w: number; h: number }): { width: number; height: number; data: Uint8ClampedArray } {
	const data = new Uint8ClampedArray(width * height * 4);
	for (let y = 0; y < height; y++) {
		for (let x = 0; x < width; x++) {
			const within = x >= box.x && x < box.x + box.w && y >= box.y && y < box.y + box.h;
			for (const channel of [0, 1, 2]) data[(y * width + x) * 4 + channel] = within ? inside[channel]! : 255;
			data[(y * width + x) * 4 + 3] = 255;
		}
	}
	return { width, height, data };
}

describe('what a slide shows while its animations play (P04)', () => {
	const effects = [
		effect(1, 2, 'fade', 'entr', 'click', 0, 500),
		effect(2, 4, 'fly', 'entr', 'after', 200, 500),
		effect(3, 3, 'grow', 'emph', 'click', 0, 1000, 2),
		effect(4, 4, 'fadeOut', 'exit', 'with', 300, 400, 2),
	];

	it('P04 each effect starts where the tree has it: with its click, or when the one before it ends and its own delay has passed; what starts with it shares the click', () => {
		expect([...offsetsOf(effects).entries()]).toEqual([
			[1, 0],
			[2, 700],
			[3, 0],
			[4, 300],
		]);
	});

	it('P04 entering the slide, what is brought in is not there yet and the rest is; a click brings each in over its time, the one after it when the first has ended and its delay passed', () => {
		const entered = shownAt(effects, [], 0);
		expect(entered.get(2)).toEqual({ visible: false, alpha: 1, dx: 0, dy: 0, scale: 1 });
		expect(entered.get(4)).toMatchObject({ visible: false });
		expect(entered.get(3)).toEqual({ visible: true, alpha: 1, dx: 0, dy: 0, scale: 1 });
		// Clicked at 1000: a quarter of the way into the fade at 1125, all of it at 1500; the picture starts only at 1700.
		const clicked: Array<number | null> = [1000];
		expect(shownAt(effects, clicked, 1125).get(2)).toEqual({ visible: true, alpha: 0.25, dx: 0, dy: 0, scale: 1 });
		expect(shownAt(effects, clicked, 1650).get(2)).toMatchObject({ visible: true, alpha: 1 });
		expect(shownAt(effects, clicked, 1650).get(4)).toMatchObject({ visible: false });
		// Flown in from half the slide's width away: a fifth of the way at 1800, there at 2200.
		expect(shownAt(effects, clicked, 1800).get(4)).toMatchObject({ visible: true, alpha: 1, dx: -0.4 });
		expect(shownAt(effects, clicked, 2200).get(4)).toMatchObject({ visible: true, dx: 0 });
		// The state is worked out from the clock alone: the same moment asked twice is the same, and before the click is as entering.
		expect(shownAt(effects, clicked, 1800).get(4)).toEqual(shownAt(effects, clicked, 1800).get(4));
		expect(shownAt(effects, clicked, 500).get(2)).toMatchObject({ visible: false });
	});

	it('P04 a second click grows what was there and fades the picture out a little later; what the deck does not know is shown, not played', () => {
		const clicked: Array<number | null> = [1000, 4000];
		// Half way into the grow at 4500: half again as big.
		expect(shownAt(effects, clicked, 4500).get(3)).toMatchObject({ visible: true, scale: 1.25 });
		expect(shownAt(effects, clicked, 5000).get(3)).toMatchObject({ scale: 1.5 });
		// The fade-out starts 300 after the click and runs 400: half out at 4500, gone at 4700.
		expect(shownAt(effects, clicked, 4500).get(4)).toMatchObject({ visible: true, alpha: 0.5 });
		expect(shownAt(effects, clicked, 4701).get(4)).toEqual({ visible: false, alpha: 0, dx: 0, dy: 0, scale: 1 });
		const strange = [...effects, effect(9, 3, 'other', 'emph', 'click', 0, 300, 3)];
		expect(shownAt(strange, [0, 0, 0], 100).get(3)).toMatchObject({ visible: true, alpha: 1 });
		// Appearing and disappearing are done at once.
		const quick = [effect(5, 2, 'appear', 'entr', 'click', 100, 1), effect(6, 3, 'disappear', 'exit', 'click', 0, 1)];
		expect(shownAt(quick, [0], 99).get(2)).toMatchObject({ visible: false });
		expect(shownAt(quick, [0], 100).get(2)).toMatchObject({ visible: true, alpha: 1 });
		expect(shownAt(quick, [0], 1).get(3)).toMatchObject({ visible: false });
	});

	it('P04 an object is cut out of two drawings of it, over white and over the key colour: see-through where it is not, itself where it is, and part of it at its edges', () => {
		const box = { x: 2, y: 1, w: 3, h: 2 };
		const white = drawing(6, 4, [200, 40, 20], box);
		const key = drawing(6, 4, [200, 40, 20], box);
		// Over the key colour the outside is magenta; over white it is white.
		for (let at = 0; at < key.data.length; at += 4) {
			const x = (at / 4) % 6;
			const y = Math.floor(at / 4 / 6);
			if (x < box.x || x >= box.x + box.w || y < box.y || y >= box.y + box.h) key.data[at + 1] = 0;
		}
		const cut = cutOut(white, key);
		expect([cut.width, cut.height]).toEqual([6, 4]);
		const pixel = (x: number, y: number): number[] => Array.from(cut.data.slice((y * 6 + x) * 4, (y * 6 + x) * 4 + 4));
		expect(pixel(3, 1)).toEqual([200, 40, 20, 255]);
		expect(pixel(0, 0)).toEqual([0, 0, 0, 0]);
		expect(pixel(5, 3)).toEqual([0, 0, 0, 0]);
		// An edge: half the object over the white, half over the key colour; read back as half of the object, its colour right to the pixel.
		const edgeWhite = { width: 1, height: 1, data: new Uint8ClampedArray([228, 148, 138, 255]) };
		const edgeKey = { width: 1, height: 1, data: new Uint8ClampedArray([228, 20, 138, 255]) };
		const edge = cutOut(edgeWhite, edgeKey);
		expect(Array.from(edge.data)).toEqual([201, 40, 20, 127]);
		// Nothing of the object is nothing.
		expect(Array.from(cutOut({ width: 1, height: 1, data: new Uint8ClampedArray([255, 255, 255, 255]) }, { width: 1, height: 1, data: new Uint8ClampedArray([255, 0, 255, 255]) }).data)).toEqual([0, 0, 0, 0]);
		expect(() => cutOut({ width: 2, height: 1, data: new Uint8ClampedArray(8) }, { width: 1, height: 1, data: new Uint8ClampedArray(4) })).toThrow('两张图不一样大');
	});

	it('P04 boxes that do not overlap let one drawing serve them all; boxes that do need one each', () => {
		expect(apart([{ x: 0, y: 0, width: 1, height: 1 }, { x: 1, y: 0, width: 1, height: 1 }])).toBe(true);
		expect(apart([{ x: 0, y: 0, width: 2, height: 1 }, { x: 1, y: 0, width: 1, height: 1 }])).toBe(false);
		expect(apart([{ x: 0, y: 0, width: 1, height: 1 }])).toBe(true);
	});
});

describe('what a slide is drawn from while its animations play (P04)', () => {
	it('P04 the slide is cut into a background without what an effect moves, and one drawing of those alone, over white and over the key colour; the deck itself is not touched', async () => {
		const pkg = await DocxPackage.open(fixture('动画.pptx'));
		// The text fades in and the picture, beside it and lower, flies in from the left: nothing it passes is where the text is.
		const effects = effectsIn(pkg, SLIDE);
		const standing = standingIn(pkg, SLIDE);
		// Taken once the slide was read as a tree — which writes it back as the package holds it — so that what is compared is what the cutting did.
		// Parts are compared, not containers: a container is stamped with the moment it was written.
		const before = await DocxPackage.open(await pkg.bytes());
		const cast = await castIn(pkg, SLIDE, effects, standing, ROOM);
		expect(cast.scenes.map((one) => one.objects)).toEqual([[], [2, 4]]);
		expect(cast.layers).toEqual([
			{ id: 2, scene: 1, range: { x: 457200 - 365760, y: 365760 - 365760, width: 3657600 + 731520, height: 731520 + 731520 } },
			// The picture's reach runs from half the slide away to its own far side.
			{ id: 4, scene: 1, range: { x: 3657600 - 6096000 - 365760, y: 1645920 - 365760, width: 1097280 + 6096000 + 731520, height: 1097280 + 731520 } },
		]);
		// The background keeps what no effect moves — the rectangle — and nothing of the picture, which only the object led to.
		const back = await DocxPackage.open(cast.scenes[0]!.white);
		expect(objectsOn(back, SLIDE)).toEqual([3]);
		expect(cast.scenes[0]!.key).toBeNull();
		// The drawing of the two alone: nothing else on the slide, the layout and the master keeping only what a page takes from them, and no background but the one colour.
		for (const [at, colour] of [[1, 'FFFFFF'], [2, 'FF00FF']] as const) {
			const alone = await DocxPackage.open(cast.scenes[1]![at === 1 ? 'white' : 'key']!);
			expect(objectsOn(alone, SLIDE)).toEqual([2, 4]);
			expect(layoutOf(alone, SLIDE).background).toBe(colour);
			const layout = alone.relationshipsOfType(SLIDE, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout')[0]!;
			const layoutPart = joinPart(SLIDE, layout.target);
			const master = alone.relationshipsOfType(layoutPart, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster')[0]!;
			const masterPart = joinPart(layoutPart, master.target);
			expect(layoutOf(alone, layoutPart)).toMatchObject({ background: null });
			expect(layoutOf(alone, masterPart)).toMatchObject({ background: null });
			// This sample's layout and master hold nothing to begin with; the master's text styles, which a page takes, are still there.
			expect(layoutOf(alone, layoutPart).objects).toEqual([]);
			expect(layoutOf(alone, masterPart).objects).toEqual([]);
			expect(elementsIn(alone.xml(masterPart), P, 'txStyles')).toHaveLength(1);
			expect(deckProblems(alone)).toEqual([]);
		}
		// What stands was not touched.
		const after = await DocxPackage.open(await pkg.bytes());
		for (const part of [SLIDE, 'ppt/slides/_rels/slide1.xml.rels', 'ppt/media/image1.png', '[Content_Types].xml']) expect(after.bytesOf(part)).toEqual(before.bytesOf(part));
		expect(objectsOn(pkg, SLIDE)).toEqual([2, 3, 4]);
	});

	it('P04 an object above a moved one, where that one comes to be, is drawn on its own so that it keeps covering it; what is never covered stays in the background', async () => {
		const pkg = await DocxPackage.open(fixture('演示.pptx'));
		// The text grows to half again its size: the rectangle beside it is under that, and the picture is not.
		addEffectIn(pkg, SLIDE, { target: 2, name: 'grow', trigger: 'click', duration: 1000 });
		const standing: Standing[] = [
			{ id: 2, box: { x: 1_000_000, y: 1_000_000, width: 2_000_000, height: 1_000_000 }, turn: 0, inherited: false },
			{ id: 3, box: { x: 2_600_000, y: 1_100_000, width: 600_000, height: 600_000 }, turn: 0, inherited: false },
			{ id: 4, box: { x: 9_000_000, y: 5_000_000, width: 1_000_000, height: 1_000_000 }, turn: 0, inherited: false },
		];
		const cast = await castIn(pkg, SLIDE, effectsIn(pkg, SLIDE), standing, ROOM);
		// Each is where the other may be, so each is drawn alone: three drawings in all.
		expect(cast.scenes.map((one) => one.objects)).toEqual([[], [2], [3]]);
		expect(cast.layers.map((one) => [one.id, one.scene])).toEqual([[2, 1], [3, 2]]);
		expect(objectsOn(await DocxPackage.open(cast.scenes[0]!.white), SLIDE)).toEqual([4]);
		// What nothing moves needs no layer: the slide as the editor draws it is all, and nothing is cut.
		const quiet = await castIn(pkg, SLIDE, [], standing, ROOM);
		expect(quiet.layers).toEqual([]);
		expect(quiet.scenes).toHaveLength(1);
		expect(quiet.scenes[0]).toMatchObject({ key: null, objects: [] });
		expect(objectsOn(await DocxPackage.open(quiet.scenes[0]!.white), SLIDE)).toEqual([2, 3, 4]);
		// Nor an object that is not on the slide.
		const gone = await castIn(pkg, SLIDE, [{ ...effectsIn(pkg, SLIDE)[0]!, target: 99 }], standing, ROOM);
		expect(gone.layers).toEqual([]);
		expect(gone.scenes).toHaveLength(1);
	});

	it('P04 a placeholder that takes its place from its layout is written where it was shown, for with nothing above it drawn it would have no place', async () => {
		const pkg = await DocxPackage.open(fixture('母版.pptx'));
		// The title placeholder of the page.
		const title = shapesIn(pkg, SLIDE).find((one) => elementsIn(pkg.xml(SLIDE), P, 'sp').some((sp) => elementsIn(sp, P, 'cNvPr')[0]?.getAttribute('id') === String(one.id) && elementsIn(sp, P, 'ph').length > 0));
		expect(title).toBeDefined();
		const shown = { x: 838_200, y: 365_125, width: 10_515_600, height: 1_325_563 };
		addEffectIn(pkg, SLIDE, { target: title!.id, name: 'fade', trigger: 'click', duration: 500 });
		const standing: Standing[] = shapesIn(pkg, SLIDE).map((one) => ({ id: one.id, box: one.id === title!.id ? shown : { x: one.x, y: one.y, width: one.width, height: one.height }, turn: 0, inherited: one.id === title!.id }));
		const cast = await castIn(pkg, SLIDE, effectsIn(pkg, SLIDE), standing, ROOM);
		const alone = await DocxPackage.open(cast.scenes[1]!.white);
		const written = shapesIn(alone, SLIDE).find((one) => one.id === title!.id)!;
		expect({ x: written.x, y: written.y, width: written.width, height: written.height }).toEqual(shown);
		// It is still the placeholder it was, so that it keeps what it takes from above.
		const sp = elementsIn(alone.xml(SLIDE), P, 'sp').find((one) => elementsIn(one, P, 'cNvPr')[0]?.getAttribute('id') === String(title!.id))!;
		expect(elementsIn(sp, P, 'ph')).toHaveLength(1);
		// Above it, the layout and the master keep their placeholders — which say only what a page takes — and lose the rest.
		const layout = alone.relationshipsOfType(SLIDE, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout')[0]!;
		const layoutPart = joinPart(SLIDE, layout.target);
		const master = alone.relationshipsOfType(layoutPart, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster')[0]!;
		for (const part of [layoutPart, joinPart(layoutPart, master.target)]) {
			const source = layoutOf(pkg, part);
			const kept = layoutOf(alone, part);
			expect(source.placeholders).toBeGreaterThan(0);
			expect(kept.placeholders).toBe(source.placeholders);
			expect(kept.objects).toHaveLength(kept.placeholders);
			expect(kept.background).toBeNull();
		}
	});
});
