import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { DocxPackage, NS, childIn, elementsIn, parseXml, type XmlElement } from '../../src/office/docx/package';
import { addEffectIn, effectTargetsIn, effectsIn, moveEffectIn, removeEffectIn, removeEffectsOfIn, setTransitionIn, transitionIn, updateEffectIn } from '../../src/office/pptx/timing';
import { removeShapesIn } from '../../src/office/pptx/shapes';
import { deckProblems } from '../../src/office/pptx/slides';

const P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const fixture = (name: string): Uint8Array => new Uint8Array(readFileSync(join(import.meta.dirname, `../fixtures/source/${name}`)));
const SLIDES = ['ppt/slides/slide1.xml', 'ppt/slides/slide2.xml', 'ppt/slides/slide3.xml'] as const;
const open = async (name = '动画.pptx'): Promise<DocxPackage> => DocxPackage.open(fixture(name));
const flat = (pkg: DocxPackage, part: string): string => pkg.text(part).replace(/>\s+</g, '><');
/** The time nodes of a slide that hold an effect, with what says how they start. */
const nodes = (pkg: DocxPackage, part: string): Array<[string, string, string, string]> =>
	elementsIn(pkg.xml(part), P, 'cTn').filter((one) => one.hasAttribute('presetID')).map((one) => [one.getAttribute('id') ?? '', one.getAttribute('presetID') ?? '', one.getAttribute('nodeType') ?? '', childIn(childIn(one, P, 'stCondLst'), P, 'cond')?.getAttribute('delay') ?? '']);
const ids = (pkg: DocxPackage, part: string): string[] => elementsIn(pkg.xml(part), P, 'cTn').map((one) => one.getAttribute('id') ?? '');

describe('animations and transitions: the time tree of a slide and how it changes to the next (P04)', () => {
	it('P04 the effects of a slide are read as PowerPoint wrote them: what each is on, how it starts, how long it waits and runs, and in what order', async () => {
		const pkg = await open();
		expect(effectsIn(pkg, SLIDES[0])).toEqual([
			{ id: 5, target: 2, kind: 'entr', preset: 10, subtype: 0, name: 'fade', trigger: 'click', delay: 0, duration: 500, click: 1, order: 0 },
			{ id: 8, target: 4, kind: 'entr', preset: 2, subtype: 0, name: 'fly', trigger: 'after', delay: 200, duration: 500, click: 1, order: 1 },
		]);
		// A slide with no time tree has none; so has one whose tree holds nothing the deck knows.
		expect(effectsIn(pkg, SLIDES[1])).toEqual([]);
		expect(effectTargetsIn(pkg, SLIDES[0])).toEqual([2, 4]);
	});

	it('P04 the transition of a slide is read: none, a fade, or a push and its way; whether it goes on by itself, and after how long', async () => {
		const pkg = await open();
		expect(transitionIn(pkg, SLIDES[0])).toEqual({ kind: 'none', direction: null, speed: 'med', advanceAfter: null, onClick: true });
		expect(transitionIn(pkg, SLIDES[1])).toEqual({ kind: 'fade', direction: null, speed: 'med', advanceAfter: null, onClick: true });
		expect(transitionIn(pkg, SLIDES[2])).toEqual({ kind: 'push', direction: 'u', speed: 'slow', advanceAfter: 3000, onClick: true });
	});

	it('P04 a first effect makes the tree of the slide where the file keeps it, after the colours and before anything else; a second one follows the first', async () => {
		const pkg = await open('演示.pptx');
		const first = addEffectIn(pkg, SLIDES[1], { target: 2, name: 'fade', trigger: 'click', delay: 0, duration: 500 });
		expect(first).toMatchObject({ target: 2, kind: 'entr', preset: 10, name: 'fade', trigger: 'click', delay: 0, duration: 500, click: 1, order: 0 });
		// The tree stands after the slide's colours, as the file keeps it.
		const root = pkg.xml(SLIDES[1])!.documentElement!;
		expect(elementsIn(root, P, 'cSld').concat(elementsIn(root, P, 'clrMapOvr'), elementsIn(root, P, 'timing')).every((one) => one.parentNode === root)).toBe(true);
		expect([...root.childNodes].filter((one) => one.nodeType === 1).map((one) => (one as XmlElement).localName)).toEqual(['cSld', 'clrMapOvr', 'timing']);
		const second = addEffectIn(pkg, SLIDES[1], { target: 3, name: 'fly', trigger: 'after', delay: 200, duration: 500 });
		expect(second).toMatchObject({ target: 3, kind: 'entr', preset: 2, name: 'fly', trigger: 'after', delay: 200, duration: 500, click: 1, order: 1 });
		expect(nodes(pkg, SLIDES[1])).toEqual([[String(first.id), '10', 'clickEffect', '0'], [String(second.id), '2', 'afterEffect', '700']]);
		// Every node of the tree has a number of its own, and the build list names both objects.
		expect(new Set(ids(pkg, SLIDES[1])).size).toBe(ids(pkg, SLIDES[1]).length);
		expect(elementsIn(pkg.xml(SLIDES[1]), P,'bldP').map((one) => one.getAttribute('spid'))).toEqual(['2', '3']);
		// What was read is what was written.
		expect(effectsIn(pkg, SLIDES[1]).map((one) => [one.target, one.name, one.trigger, one.delay, one.duration, one.click, one.order])).toEqual([[2, 'fade', 'click', 0, 500, 1, 0], [3, 'fly', 'after', 200, 500, 1, 1]]);
		expect(flat(pkg, SLIDES[1])).toContain('<p:animEffect transition="in" filter="fade">');
		expect(flat(pkg, SLIDES[1])).toContain('<p:attrName>ppt_x</p:attrName>');
		expect(deckProblems(pkg)).toEqual([]);
		// A third one, on a click of its own, opens a second click.
		const third = addEffectIn(pkg, SLIDES[1], { target: 2, name: 'grow', trigger: 'click', delay: 0, duration: 1000 });
		expect(third).toMatchObject({ kind: 'emph', click: 2, order: 2 });
		const fourth = addEffectIn(pkg, SLIDES[1], { target: 3, name: 'fadeOut', trigger: 'with', delay: 300, duration: 400 });
		expect(fourth).toMatchObject({ kind: 'exit', preset: 10, click: 2, order: 3, delay: 300 });
		expect(nodes(pkg, SLIDES[1]).map((one) => [one[2], one[3]])).toEqual([['clickEffect', '0'], ['afterEffect', '700'], ['clickEffect', '0'], ['withEffect', '300']]);
		// Appearing and disappearing are the shortest there are.
		expect(addEffectIn(pkg, SLIDES[1], { target: 2, name: 'appear', trigger: 'after', delay: 0, duration: 1 })).toMatchObject({ kind: 'entr', preset: 1, click: 2 });
		expect(addEffectIn(pkg, SLIDES[1], { target: 3, name: 'disappear', trigger: 'with', delay: 0, duration: 1 })).toMatchObject({ kind: 'exit', preset: 1 });
		expect(flat(pkg, SLIDES[1])).toContain('<p:strVal val="hidden"/>');
		expect(() => addEffectIn(pkg, SLIDES[1], { target: 99, name: 'fade', trigger: 'click', delay: 0, duration: 500 })).toThrow('编号为 99 的对象');
	});

	it('P04 an effect is changed where it stands — how long it waits, how long it runs — and one that starts another way, or stands in another place, is told so by the tree', async () => {
		const pkg = await open();
		updateEffectIn(pkg, SLIDES[0], 8, { delay: 400, duration: 800 });
		expect(effectsIn(pkg, SLIDES[0])[1]).toMatchObject({ id: 8, delay: 400, duration: 800, trigger: 'after' });
		// It waits for the first to end, and then its own delay: 500 and 400.
		expect(nodes(pkg, SLIDES[0])[1]).toEqual(['8', '2', 'afterEffect', '900']);
		// Made to start with the first instead of after it.
		updateEffectIn(pkg, SLIDES[0], 8, { trigger: 'with' });
		expect(effectsIn(pkg, SLIDES[0])[1]).toMatchObject({ trigger: 'with', delay: 400, duration: 800, click: 1 });
		expect(nodes(pkg, SLIDES[0])[1]).toEqual(['8', '2', 'withEffect', '400']);
		// Moved ahead of the first: it is the click now, keeping the delay it was given, and the first follows it.
		moveEffectIn(pkg, SLIDES[0], 8, -1);
		expect(effectsIn(pkg, SLIDES[0]).map((one) => [one.id, one.target, one.trigger, one.delay, one.order])).toEqual([[8, 4, 'click', 400, 0], [5, 2, 'with', 0, 1]]);
		expect(nodes(pkg, SLIDES[0])).toEqual([['8', '2', 'clickEffect', '400'], ['5', '10', 'withEffect', '0']]);
		// The first made to start on a click of its own: a second click.
		updateEffectIn(pkg, SLIDES[0], 5, { trigger: 'click' });
		expect(effectsIn(pkg, SLIDES[0]).map((one) => [one.id, one.trigger, one.click, one.order])).toEqual([[8, 'click', 1, 0], [5, 'click', 2, 1]]);
		expect(() => moveEffectIn(pkg, SLIDES[0], 5, 1)).toThrow('已经在最后');
		expect(() => updateEffectIn(pkg, SLIDES[0], 99, { delay: 1 })).toThrow('编号为 99 的动画');
		expect(deckProblems(pkg)).toEqual([]);
	});

	it('P04 an effect taken away takes its click with it when it was the only one there, and its object out of the build list when nothing else moves it', async () => {
		const pkg = await open();
		removeEffectIn(pkg, SLIDES[0], [8]);
		expect(effectsIn(pkg, SLIDES[0]).map((one) => one.id)).toEqual([5]);
		expect(elementsIn(pkg.xml(SLIDES[0]), P,'bldP').map((one) => one.getAttribute('spid'))).toEqual(['2']);
		removeEffectIn(pkg, SLIDES[0], [5]);
		expect(effectsIn(pkg, SLIDES[0])).toEqual([]);
		// With nothing left, the tree is gone altogether.
		expect(childIn(pkg.xml(SLIDES[0])!.documentElement, P, 'timing')).toBeNull();
		// What is left of a tree after the first goes: the second is the click now, and keeps the delay it had.
		const again = await open();
		removeEffectIn(again, SLIDES[0], [5]);
		expect(nodes(again, SLIDES[0])).toEqual([['8', '2', 'clickEffect', '200']]);
		expect(elementsIn(again.xml(SLIDES[0]), P, 'bldP').map((one) => one.getAttribute('spid'))).toEqual(['4']);
	});

	it('P04 an object taken away takes its animations with it; what would go is told before anything is done', async () => {
		const pkg = await open();
		expect(effectTargetsIn(pkg, SLIDES[0])).toEqual([2, 4]);
		removeShapesIn(pkg, SLIDES[0], [4]);
		expect(effectsIn(pkg, SLIDES[0]).map((one) => one.target)).toEqual([2]);
		expect(elementsIn(pkg.xml(SLIDES[0]), P,'bldP').map((one) => one.getAttribute('spid'))).toEqual(['2']);
		expect(removeEffectsOfIn(pkg, SLIDES[0], [2])).toEqual([5]);
		expect(childIn(pkg.xml(SLIDES[0])!.documentElement, P, 'timing')).toBeNull();
		// A copy of an object carries no animation: the copy is a target of its own or none.
		const copy = await open();
		removeShapesIn(copy, SLIDES[0], [2, 4]);
		expect(effectsIn(copy, SLIDES[0])).toEqual([]);
		expect(deckProblems(copy)).toEqual([]);
	});

	it('P04 the transition of a slide is set as asked — none, a fade, a push and its way — and whether the slide goes on by itself', async () => {
		const pkg = await open('演示.pptx');
		setTransitionIn(pkg, SLIDES[0], { kind: 'fade', direction: null, speed: 'fast', advanceAfter: null, onClick: true });
		expect(flat(pkg, SLIDES[0])).toContain('</p:clrMapOvr><p:transition spd="fast"><p:fade/></p:transition></p:sld>');
		expect(transitionIn(pkg, SLIDES[0])).toEqual({ kind: 'fade', direction: null, speed: 'fast', advanceAfter: null, onClick: true });
		setTransitionIn(pkg, SLIDES[0], { kind: 'push', direction: 'l', speed: 'slow', advanceAfter: 5000, onClick: false });
		expect(flat(pkg, SLIDES[0])).toContain('<p:transition spd="slow" advTm="5000" advClick="0"><p:push dir="l"/></p:transition>');
		expect(transitionIn(pkg, SLIDES[0])).toEqual({ kind: 'push', direction: 'l', speed: 'slow', advanceAfter: 5000, onClick: false });
		// None takes the transition away; a slide that has none is left as it is.
		setTransitionIn(pkg, SLIDES[0], { kind: 'none', direction: null, speed: 'med', advanceAfter: null, onClick: true });
		// None takes the transition away; a slide that has none is left as it is.
		setTransitionIn(pkg, SLIDES[0], { kind: 'none', direction: null, speed: 'med', advanceAfter: null, onClick: true });
		expect(childIn(pkg.xml(SLIDES[0])!.documentElement, P, 'transition')).toBeNull();
		setTransitionIn(pkg, SLIDES[1], { kind: 'none', direction: null, speed: 'med', advanceAfter: null, onClick: true });
		expect(pkg.text(SLIDES[1])).toBe((await DocxPackage.open(fixture('演示.pptx'))).text(SLIDES[1]));
		expect(() => setTransitionIn(pkg, SLIDES[0], { kind: 'push', direction: null, speed: 'med', advanceAfter: null, onClick: true })).toThrow('推进要说清方向');
		// A transition the deck does not know is said so, and left as it is.
		const other = parseXml(`<p:sld xmlns:p="${P}" xmlns:a="${NS.a}"><p:cSld/><p:clrMapOvr/><p:transition><p:wipe dir="r"/></p:transition></p:sld>`, 'other');
		pkg.setXml('ppt/slides/slide9.xml', other);
		expect(transitionIn(pkg, 'ppt/slides/slide9.xml')).toMatchObject({ kind: 'other' });
	});

	it('P04 what the deck does not know in a tree is kept as it is: read as other, and refused where changing it would touch it', async () => {
		const pkg = await open();
		// A media node and an effect of a preset the deck does not know, under the first click.
		const timing = childIn(pkg.xml(SLIDES[0])!.documentElement, P, 'timing')!;
		const inner = childIn(childIn(childIn(childIn(childIn(childIn(timing, P, 'tnLst'), P, 'par'), P, 'cTn'), P, 'childTnLst'), P, 'seq'), P, 'cTn');
		const groups = childIn(inner, P, 'childTnLst')!;
		const strange = parseXml(`<p:par xmlns:p="${P}" xmlns:a="${NS.a}"><p:cTn id="40" presetID="99" presetClass="emph" presetSubtype="0" fill="hold" grpId="0" nodeType="withEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:animEffect transition="none" filter="blur"><p:cBhvr><p:cTn id="41" dur="1000"/><p:tgtEl><p:spTgt spid="3"/></p:tgtEl></p:cBhvr></p:animEffect></p:childTnLst></p:cTn></p:par>`, 'strange');
		// Under the first click, beside its effects: the list under the time node that starts with the click.
		const outer = childIn(groups, P, 'par')!;
		const held = childIn(childIn(childIn(childIn(childIn(outer, P, 'cTn'), P, 'childTnLst'), P, 'par'), P, 'cTn'), P, 'childTnLst')!;
		held.appendChild(strange.documentElement!);
		pkg.setXml(SLIDES[0], pkg.xml(SLIDES[0])!);
		const read = effectsIn(pkg, SLIDES[0]);
		expect(read.map((one) => [one.id, one.name, one.trigger])).toEqual([[5, 'fade', 'click'], [8, 'fly', 'after'], [40, 'other', 'with']]);
		// Taking the known ones away leaves the strange one where it was.
		removeEffectIn(pkg, SLIDES[0], [5]);
		expect(effectsIn(pkg, SLIDES[0]).map((one) => one.id)).toEqual([8, 40]);
		expect(flat(pkg, SLIDES[0])).toContain('filter="blur"');
	});
});
