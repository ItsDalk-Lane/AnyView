/**
 * The time tree of a slide — what moves on it, when and for how long — and how the slide changes to the next. The editor draws a slide as
 * it stands before anything moves, keeps both as the file holds them through its own edits, and offers no way to read or change them; that
 * is done here, on the package, as a tree. Only what the deck knows is touched: a node it does not know is read as "other" and left where
 * the file put it, and an order or a way of starting is not changed where that would move such a node.
 */
import { AppError } from '../../core/contracts';
import { type DocxPackage, type XmlElement, type XmlDocument, childIn, elementsIn, parseXml, rootOf } from '../docx/package';
import { PPT, reading } from './slides';

const P = PPT.p;
const A = PPT.a;
export type EffectKind = 'entr' | 'emph' | 'exit';
export type EffectName = 'appear' | 'fade' | 'fly' | 'grow' | 'fadeOut' | 'disappear';
export type Trigger = 'click' | 'with' | 'after';
export type EffectRecord = {
	/** The number of the time node that holds the effect; it is what names the effect in its slide. */
	id: number;
	/** The number the file gives the object on its slide. */
	target: number;
	kind: EffectKind;
	/** What the effect is as PowerPoint numbers it, with its variant. */
	preset: number;
	subtype: number;
	/** What the effect is called here; `other` for one the deck does not know. */
	name: EffectName | 'other';
	trigger: Trigger;
	/** How long after its start — the click, or the one before it — the effect waits, in ms. */
	delay: number;
	duration: number;
	/** The click the effect belongs to, from 1. */
	click: number;
	/** Where it stands among the effects of its slide, from 0. */
	order: number;
};
export type TransitionKind = 'none' | 'fade' | 'push' | 'other';
export type Way = 'u' | 'd' | 'l' | 'r';
export type TransitionRecord = {
	kind: TransitionKind;
	direction: Way | null;
	speed: 'slow' | 'med' | 'fast';
	/** After how many ms the slide goes on by itself; null when it waits for the user. */
	advanceAfter: number | null;
	onClick: boolean;
};
export type EffectDraft = { target: number; name: EffectName; trigger: Trigger; delay?: number; duration?: number };
/** What may be changed of an effect where it stands. A change of the way it starts moves it in the tree. */
export type EffectChange = { trigger?: Trigger; delay?: number; duration?: number };

function fail(condition: unknown, message: string): asserts condition {
	if (!condition) throw new AppError('unsupported', message);
}
/** What each effect is as PowerPoint numbers it. */
const PRESETS: Record<EffectName, { preset: number; kind: EffectKind; subtype: number }> = {
	appear: { preset: 1, kind: 'entr', subtype: 0 },
	fade: { preset: 10, kind: 'entr', subtype: 0 },
	fly: { preset: 2, kind: 'entr', subtype: 4 },
	grow: { preset: 6, kind: 'emph', subtype: 0 },
	fadeOut: { preset: 10, kind: 'exit', subtype: 0 },
	disappear: { preset: 1, kind: 'exit', subtype: 0 },
};
const NAMES: Record<string, EffectName> = { '1:entr': 'appear', '10:entr': 'fade', '2:entr': 'fly', '6:emph': 'grow', '10:exit': 'fadeOut', '1:exit': 'disappear' };
const NODE_TYPE: Record<Trigger, string> = { click: 'clickEffect', with: 'withEffect', after: 'afterEffect' };
/** What an effect is called, as a user would. */
const EFFECT_LABELS: Record<EffectRecord['name'], string> = { appear: '出现', fade: '淡入', fly: '飞入', grow: '放大', fadeOut: '淡出', disappear: '消失', other: '其他效果' };
export const effectName = (name: EffectRecord['name']): string => EFFECT_LABELS[name];
/** What a way of starting is called. */
export const TRIGGER_LABELS: Record<Trigger, string> = { click: '单击时', with: '与上一项同时', after: '上一项之后' };
const WAY_LABELS: Record<Way, string> = { u: '向上', d: '向下', l: '向左', r: '向右' };
/** What a transition is called, as a user would. */
export const transitionName = (one: TransitionRecord): string => (one.kind === 'none' ? '无' : one.kind === 'fade' ? '淡化' : one.kind === 'push' ? `推进${one.direction ? `（${WAY_LABELS[one.direction]}）` : ''}` : '其他效果');
export const SPEED_LABELS: Record<TransitionRecord['speed'], string> = { slow: '慢速', med: '中速', fast: '快速' };
/** How long a transition takes, in ms, as PowerPoint has its three speeds. */
export const SPEED_MS: Record<TransitionRecord['speed'], number> = { slow: 1000, med: 750, fast: 500 };
/** A step of an effect as the tree keeps it: the node that holds it, and what the user asked of it. */
type Step = { node: XmlElement; trigger: Trigger; delay: number };

/** Every child element of a node, in their order. */
const elementsUnder = (node: XmlElement | null): XmlElement[] => {
	const out: XmlElement[] = [];
	if (!node) return out;
	for (let index = 0; index < node.childNodes.length; index++) {
		const child = node.childNodes.item(index) as XmlElement | null;
		if (child && child.nodeType === 1) out.push(child);
	}
	return out;
};
const isKind = (one: XmlElement, local: string): boolean => one.namespaceURI === P && one.localName === local;

/** The slide as a tree; refused when the part is no slide. */
function slideToRead(pkg: DocxPackage, part: string): XmlDocument {
	const doc = pkg.xml(part);
	const root: XmlElement | null = doc?.documentElement ?? null;
	if (!doc || !root || !isKind(root, 'sld')) throw new AppError('unsupported', `${part} 不是幻灯片部件`);
	return doc;
}
const timingOf = (doc: XmlDocument): XmlElement | null => childIn(doc.documentElement, P, 'timing');
/** The list of clicks of a slide — each click a group of what starts with it — or null when the slide has no time tree. */
function clicksOf(doc: XmlDocument): XmlElement | null {
	const timing = timingOf(doc);
	if (!timing) return null;
	const tree = childIn(childIn(timing, P, 'tnLst'), P, 'par');
	const root = childIn(tree, P, 'cTn');
	const sequence = childIn(childIn(root, P, 'childTnLst'), P, 'seq');
	const main = childIn(sequence, P, 'cTn');
	return main?.getAttribute('nodeType') === 'mainSeq' ? childIn(main, P, 'childTnLst') : null;
}
/** The groups of clicks. */
const groupsOf = (clicks: XmlElement): XmlElement[] => elementsUnder(clicks).filter((one) => isKind(one, 'par'));
/** Where the effects of a group go: the list under the time node that starts with the click. */
const holderOf = (group: XmlElement): XmlElement => childIn(childIn(childIn(childIn(childIn(group, P, 'cTn'), P, 'childTnLst'), P, 'par'), P, 'cTn'), P, 'childTnLst')!;
/** The effects of a group: each a `p:par` holding the time node that says what it is. */
const effectsOfGroup = (group: XmlElement): XmlElement[] => elementsUnder(holderOf(group)).filter((one) => isKind(one, 'par'));
const nodeOf = (effect: XmlElement | null): XmlElement | null => childIn(effect, P, 'cTn');
const isEffect = (effect: XmlElement): boolean => nodeOf(effect)?.hasAttribute('presetID') === true;
const numberOn = (node: XmlElement | null, name: string): number => Number(node?.getAttribute(name)) || 0;
const triggerOf = (node: XmlElement): Trigger => {
	const type = node.getAttribute('nodeType');
	return type === 'clickEffect' ? 'click' : type === 'afterEffect' ? 'after' : 'with';
};
/** How far into its click an effect is set to start, in ms. */
const offsetOf = (node: XmlElement): number => numberOn(childIn(childIn(node, P, 'stCondLst'), P, 'cond'), 'delay');
/** How long an effect runs: the longest of what it does. */
const durationOf = (node: XmlElement): number => Math.max(0, ...elementsIn(node, P, 'cTn').map((one) => numberOn(one, 'dur')));
/** The numbers every time node of a slide has. */
const numbersOf = (doc: XmlDocument): number[] => elementsIn(doc, P, 'cTn').map((one) => numberOn(one, 'id'));
/** The next number a time node of the slide may take. */
const nextNumber = (doc: XmlDocument): number => Math.max(2, ...numbersOf(doc)) + 1;
/** The numbers the file gives the objects of a slide. */
const objectsOf = (doc: XmlDocument): number[] =>
	elementsUnder(childIn(childIn(doc.documentElement, P, 'cSld'), P, 'spTree'))
		.filter((one) => one.namespaceURI === P && ['sp', 'pic', 'graphicFrame', 'grpSp'].includes(one.localName ?? ''))
		.map((one) => numberOn(elementsUnder(one).map((holder) => childIn(holder, P, 'cNvPr')).find((found) => found !== null) ?? null, 'id'));

/** What the effects of a slide are, from its tree. */
function effectsOf(doc: XmlDocument): EffectRecord[] {
	const clicks = clicksOf(doc);
	if (!clicks) return [];
	const out: EffectRecord[] = [];
	groupsOf(clicks).forEach((group, index) => {
		let before: { offset: number; duration: number } | null = null;
		for (const effect of effectsOfGroup(group)) {
			const node = nodeOf(effect);
			if (!node || !isEffect(effect)) continue;
			const trigger = triggerOf(node);
			const offset = offsetOf(node);
			const duration = durationOf(node);
			// What waits for the one before it is set to start when that one ends: what the user asked is the difference.
			const preset = numberOn(node, 'presetID');
			const kind = (node.getAttribute('presetClass') ?? '') as EffectKind;
			out.push({
				id: numberOn(node, 'id'),
				target: numberOn(elementsIn(node, P, 'spTgt')[0] ?? null, 'spid'),
				kind,
				preset,
				subtype: numberOn(node, 'presetSubtype'),
				name: NAMES[`${preset}:${kind}`] ?? 'other',
				trigger,
				delay: trigger === 'after' && before ? offset - before.offset - before.duration : offset,
				duration,
				click: index + 1,
				order: out.length,
			});
			before = { offset, duration };
		}
	});
	return out;
}

export function effectsIn(pkg: DocxPackage, part: string): EffectRecord[] {
	const doc = pkg.xml(part);
	const root = doc?.documentElement ?? null;
	return root && isKind(root, 'sld') ? effectsOf(doc!) : [];
}

/** The objects of a slide that an effect moves. */
export const effectTargetsIn = (pkg: DocxPackage, part: string): number[] => [...new Set(effectsIn(pkg, part).map((one) => one.target))].sort((one, other) => one - other);

/** How many of the slide's animation nodes the deck does not know: they stay as the file holds them, and nothing among them is moved. */
export function unknownIn(pkg: DocxPackage, part: string): number {
	const doc = pkg.xml(part);
	const root = doc?.documentElement ?? null;
	const clicks = root && isKind(root, 'sld') ? clicksOf(doc!) : null;
	return clicks ? groupsOf(clicks).flatMap(effectsOfGroup).filter((one) => !isEffect(one)).length : 0;
}

export function transitionIn(pkg: DocxPackage, part: string): TransitionRecord {
	const doc = pkg.xml(part);
	const root = doc?.documentElement ?? null;
	const transition = root && isKind(root, 'sld') ? childIn(root, P, 'transition') : null;
	if (!transition) return { kind: 'none', direction: null, speed: 'med', advanceAfter: null, onClick: true };
	const effect = elementsUnder(transition).find((one) => one.namespaceURI === P) ?? null;
	const speed = transition.getAttribute('spd');
	return {
		kind: !effect || effect.localName === 'cut' ? 'none' : effect.localName === 'fade' ? 'fade' : effect.localName === 'push' ? 'push' : 'other',
		direction: (effect?.getAttribute('dir') ?? null) as Way | null,
		speed: speed === 'slow' || speed === 'fast' ? speed : 'med',
		advanceAfter: numberOn(transition, 'advTm') || null,
		onClick: transition.getAttribute('advClick') !== '0',
	};
}

const DECLARED = `xmlns:p="${P}" xmlns:a="${A}"`;
/** A node built from its text, put into a slide without the declarations of the vocabularies it was written with: the slide declares them. */
function pieceInto(doc: XmlDocument, text: string): XmlElement {
	const made = rootOf(parseXml(text, 'animation'));
	for (const name of ['xmlns:p', 'xmlns:a']) made.removeAttribute(name);
	return doc.importNode(made, true);
}
const visibility = (id: number, target: number, at: number, value: 'visible' | 'hidden'): string =>
	`<p:set><p:cBhvr><p:cTn id="${id}" dur="1" fill="hold"><p:stCondLst><p:cond delay="${at}"/></p:stCondLst></p:cTn><p:tgtEl><p:spTgt spid="${target}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="${value}"/></p:to></p:set>`;
const behaviour = (id: number, target: number, duration: number): string => `<p:cBhvr><p:cTn id="${id}" dur="${duration}" fill="hold"/><p:tgtEl><p:spTgt spid="${target}"/></p:tgtEl></p:cBhvr>`;
const across = (id: number, target: number, duration: number, attribute: string, from: string, to: string): string =>
	`<p:anim calcmode="lin" valueType="num"><p:cBhvr additive="base"><p:cTn id="${id}" dur="${duration}" fill="hold"/><p:tgtEl><p:spTgt spid="${target}"/></p:tgtEl><p:attrNameLst><p:attrName>${attribute}</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst><p:tav tm="0"><p:val><p:strVal val="${from}"/></p:val></p:tav><p:tav tm="100000"><p:val><p:strVal val="${to}"/></p:val></p:tav></p:tavLst></p:anim>`;

/** What an effect does, as PowerPoint writes it; `take` gives the number each inner node is written with. */
function bodyOf(name: EffectName, target: number, duration: number, take: () => number): string {
	switch (name) {
		case 'appear':
			return visibility(take(), target, 0, 'visible');
		case 'disappear':
			return visibility(take(), target, 0, 'hidden');
		case 'fade':
			return `${visibility(take(), target, 0, 'visible')}<p:animEffect transition="in" filter="fade">${behaviour(take(), target, duration)}</p:animEffect>`;
		case 'fadeOut':
			return `<p:animEffect transition="out" filter="fade">${behaviour(take(), target, duration)}</p:animEffect>${visibility(take(), target, duration, 'hidden')}`;
		case 'grow':
			return `<p:animScale>${behaviour(take(), target, duration)}<p:from x="100000" y="100000"/><p:to x="150000" y="150000"/></p:animScale>`;
		case 'fly':
			// In from the left: half the slide's width away, across staying level.
			return `${visibility(take(), target, 0, 'visible')}${across(take(), target, duration, 'ppt_x', '#ppt_x-0.5', '#ppt_x')}${across(take(), target, duration, 'ppt_y', '#ppt_y', '#ppt_y')}`;
	}
}

/** The time tree a slide gets where it has none, put where the file keeps it: after the slide's colours, before whatever else follows. */
function treeToWrite(doc: XmlDocument): XmlElement {
	const present = clicksOf(doc);
	if (present) return present;
	const timing = pieceInto(
		doc,
		`<p:timing ${DECLARED}><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst/></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst><p:bldLst/></p:timing>`,
	);
	const root = rootOf(doc);
	const after = childIn(root, P, 'clrMapOvr') ?? childIn(root, P, 'cSld');
	root.insertBefore(timing, after!.nextSibling);
	return clicksOf(doc)!;
}
/** A group for one click: it waits for the click, and holds what starts with it. */
const groupOf = (outer: number, inner: number): string => `<p:par ${DECLARED}><p:cTn id="${outer}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="${inner}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst/></p:cTn></p:par></p:childTnLst></p:cTn></p:par>`;
/** A new group for one more click, put under the clicks of the slide. */
function newGroup(doc: XmlDocument, clicks: XmlElement): XmlElement {
	const outer = nextNumber(doc);
	const group = pieceInto(doc, groupOf(outer, outer + 1));
	clicks.appendChild(group);
	return group;
}
/** Puts an object in the build list of its slide when it is not there: the file's way of saying the object is built as a whole. */
function buildOf(doc: XmlDocument, target: number): void {
	const list = childIn(timingOf(doc), P, 'bldLst')!;
	if (!elementsIn(list, P, 'bldP').some((one) => numberOn(one, 'spid') === target)) list.appendChild(pieceInto(doc, `<p:bldP ${DECLARED} spid="${target}" grpId="0" build="whole"/>`));
}
const effectOf = (doc: XmlDocument, id: number): XmlElement => {
	for (const group of groupsOf(clicksOf(doc)!)) for (const effect of effectsOfGroup(group)) if (numberOn(nodeOf(effect), 'id') === id) return effect;
	throw new AppError('unsupported', `找不到编号为 ${id} 的动画节点`);
};
/** The steps of a slide in the order and with the ways of starting they have now. */
const stepsOf = (doc: XmlDocument): Step[] => effectsOf(doc).map((one) => ({ node: effectOf(doc, one.id), trigger: one.trigger, delay: one.delay }));

/** Sets the time it starts for an effect: with its click, or when the one before it ends and its own delay has passed. */
function startOf(node: XmlElement, type: string, before: { offset: number; duration: number } | null, delay: number): void {
	node.setAttribute('nodeType', type);
	childIn(childIn(node, P, 'stCondLst'), P, 'cond')!.setAttribute('delay', String(type === 'afterEffect' && before ? before.offset + before.duration + delay : delay));
}
/** Puts the effects of a slide into clicks by the order and the ways of starting given, each keeping its node; the clicks are made anew. */
function arrange(pkg: DocxPackage, part: string, doc: XmlDocument, steps: Step[]): void {
	const clicks = clicksOf(doc)!;
	const unknown = groupsOf(clicks).flatMap(effectsOfGroup).filter((one) => !isEffect(one));
	fail(unknown.length === 0, `这一页有 ${unknown.length} 个本插件不认识的动画节点，不能改变顺序或开始方式；可以先删除它们`);
	for (const group of groupsOf(clicks)) clicks.removeChild(group);
	let holder: XmlElement | null = null;
	let before: { offset: number; duration: number } | null = null;
	for (const step of steps) {
		if (!holder || step.trigger === 'click') {
			holder = holderOf(newGroup(doc, clicks));
			before = null;
		}
		// The first of a click starts with it, whatever was asked of it.
		startOf(nodeOf(step.node)!, before ? NODE_TYPE[step.trigger] : 'clickEffect', before, step.delay);
		holder.appendChild(step.node);
		before = { offset: offsetOf(nodeOf(step.node)!), duration: durationOf(nodeOf(step.node)!) };
	}
	pkg.setXml(part, doc);
}

/** Gives an object an effect: in the last click of the slide when it starts with or after what is there, or in a click of its own. */
export function addEffectIn(pkg: DocxPackage, part: string, draft: EffectDraft): EffectRecord {
	const doc = slideToRead(pkg, part);
	const known = PRESETS[draft.name];
	fail(known, `不认识的动画效果：${String(draft.name)}`);
	fail(objectsOf(doc).includes(draft.target), `幻灯片 ${part} 上没有编号为 ${draft.target} 的对象`);
	const delay = Math.max(0, Math.round(draft.delay ?? 0));
	const duration = Math.max(1, Math.round(draft.duration ?? 500));
	const clicks = treeToWrite(doc);
	const groups = groupsOf(clicks);
	let group = groups[groups.length - 1] ?? null;
	if (draft.trigger === 'click' || !group) group = newGroup(doc, clicks);
	const held = effectsOfGroup(group).filter(isEffect);
	const last = held.length > 0 ? nodeOf(held[held.length - 1]!) : null;
	const id = nextNumber(doc);
	let inner = id;
	const effect = pieceInto(
		doc,
		`<p:par ${DECLARED}><p:cTn id="${id}" presetID="${known.preset}" presetClass="${known.kind}" presetSubtype="${known.subtype}" fill="hold" grpId="0"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>${bodyOf(draft.name, draft.target, duration, () => ++inner)}</p:childTnLst></p:cTn></p:par>`,
	);
	// The first of a click starts with it, whatever was asked; what waits for the one before it starts when that one ends.
	startOf(nodeOf(effect)!, last ? NODE_TYPE[draft.trigger] : 'clickEffect', last ? { offset: offsetOf(last), duration: durationOf(last) } : null, delay);
	holderOf(group).appendChild(effect);
	buildOf(doc, draft.target);
	pkg.setXml(part, doc);
	return effectsOf(doc).find((one) => one.id === id)!;
}

/** Changes an effect where it stands: how long it waits or runs; a new way of starting moves it among the clicks. */
export function updateEffectIn(pkg: DocxPackage, part: string, id: number, change: EffectChange): void {
	const doc = slideToRead(pkg, part);
	const asked = new Map(effectsOf(doc).map((one) => [one.id, one.delay] as const));
	const one = effectsOf(doc).find((each) => each.id === id);
	fail(one, `这一页没有编号为 ${id} 的动画`);
	const delay = Math.max(0, Math.round(change.delay ?? one.delay));
	const duration = Math.max(1, Math.round(change.duration ?? one.duration));
	const node = nodeOf(effectOf(doc, id))!;
	// How long it runs is written on what it does, and on the moment what fades out is hidden.
	for (const inner of elementsIn(node, P, 'cTn')) {
		if (inner === node || numberOn(inner, 'dur') <= 1) continue;
		inner.setAttribute('dur', String(duration));
	}
	if (change.trigger !== undefined && change.trigger !== one.trigger) {
		arrange(pkg, part, doc, stepsOf(doc).map((step, at) => (at === one.order ? { ...step, trigger: change.trigger!, delay } : step)));
		return;
	}
	const before = effectsOf(doc).filter((each) => each.click === one.click && each.order < one.order).pop() ?? null;
	startOf(node, NODE_TYPE[one.trigger], before ? { offset: offsetOf(nodeOf(effectOf(doc, before.id))!), duration: before.duration } : null, delay);
	// What waits for this one starts when it ends now.
	asked.set(id, delay);
	settle(pkg, part, doc, asked);
}

/** Sets each effect that waits for the one before it to start when that one ends, from the delay the user asked of it. */
function settle(pkg: DocxPackage, part: string, doc: XmlDocument, asked: ReadonlyMap<number, number>): void {
	for (const group of groupsOf(clicksOf(doc)!)) {
		let before: { offset: number; duration: number } | null = null;
		for (const effect of effectsOfGroup(group)) {
			const node = nodeOf(effect);
			if (!node || !isEffect(effect)) continue;
			if (triggerOf(node) === 'after' && before) startOf(node, 'afterEffect', before, asked.get(numberOn(node, 'id')) ?? 0);
			before = { offset: offsetOf(node), duration: durationOf(node) };
		}
	}
	pkg.setXml(part, doc);
}

/** Moves an effect one place forward or back among the effects of its slide. What comes to stand first of a click starts it; a click that is no longer first starts with the one before it. */
export function moveEffectIn(pkg: DocxPackage, part: string, id: number, where: -1 | 1): void {
	const doc = slideToRead(pkg, part);
	const steps = stepsOf(doc);
	const at = effectsOf(doc).findIndex((one) => one.id === id);
	fail(at >= 0, `这一页没有编号为 ${id} 的动画`);
	const to = at + where;
	fail(to >= 0 && to < steps.length, where < 0 ? '已经在最前' : '已经在最后');
	[steps[at], steps[to]] = [steps[to]!, steps[at]!];
	if (to === 0) {
		steps[0]!.trigger = 'click';
		if (steps[1]!.trigger === 'click') steps[1]!.trigger = 'with';
	}
	arrange(pkg, part, doc, steps);
}

/** Takes effects away. A click left empty goes with them, an object nothing else moves leaves the build list, and a tree left empty is taken out of the slide. */
export function removeEffectIn(pkg: DocxPackage, part: string, ids: number[]): void {
	const doc = pkg.xml(part);
	const root = doc?.documentElement ?? null;
	if (!doc || !root || !isKind(root, 'sld')) return;
	const clicks = clicksOf(doc);
	if (!clicks) return;
	// What the user asked of each effect is taken before anything goes: what waits for another is set again from it.
	const asked = new Map(effectsOf(doc).map((one) => [one.id, one.delay] as const));
	for (const group of groupsOf(clicks)) {
		for (const effect of effectsOfGroup(group)) if (ids.includes(numberOn(nodeOf(effect), 'id'))) effect.parentNode?.removeChild(effect);
		if (effectsOfGroup(group).length === 0) clicks.removeChild(group);
	}
	const left = effectsOf(doc);
	// The first of each click starts it now, keeping the delay it was asked for.
	for (const group of groupsOf(clicks)) {
		const first = nodeOf(effectsOfGroup(group)[0] ?? null);
		if (first) startOf(first, 'clickEffect', null, asked.get(numberOn(first, 'id')) ?? 0);
	}
	const timing = timingOf(doc)!;
	const list = childIn(timing, P, 'bldLst');
	if (list) for (const build of elementsIn(list, P, 'bldP')) if (!left.some((one) => one.target === numberOn(build, 'spid'))) list.removeChild(build);
	if (groupsOf(clicks).length === 0) {
		root.removeChild(timing);
		pkg.setXml(part, doc);
	} else settle(pkg, part, doc, asked);
}

/** Takes away every effect that moves one of the objects named; gives the numbers of the effects that went. */
export function removeEffectsOfIn(pkg: DocxPackage, part: string, targets: number[]): number[] {
	const gone = effectsIn(pkg, part).filter((one) => targets.includes(one.target)).map((one) => one.id);
	if (gone.length > 0) removeEffectIn(pkg, part, gone);
	return gone;
}

/** Sets how the slide changes to the next: by a fade or a push and its way, or not at all; and whether it goes on by itself, after how long. */
export function setTransitionIn(pkg: DocxPackage, part: string, transition: TransitionRecord): void {
	fail(transition.kind !== 'other', '不认识这种切换效果');
	fail(transition.kind !== 'push' || transition.direction !== null, '推进要说清方向');
	// Looked at without opening the slide as a tree: a slide that changes by a cut, waits for the user and has no transition written is
	// as it should be, and is left exactly as the file holds it.
	const peeked = reading(pkg, part)?.documentElement ?? null;
	if (!peeked || !isKind(peeked, 'sld')) throw new AppError('unsupported', `${part} 不是幻灯片部件`);
	if (transition.kind === 'none' && transition.advanceAfter === null && transition.onClick && !childIn(peeked, P, 'transition')) return;
	const doc = pkg.xml(part)!;
	const root = rootOf(doc);
	const old = childIn(root, P, 'transition');
	if (transition.kind === 'none' && transition.advanceAfter === null && transition.onClick) {
		root.removeChild(old!);
	} else {
		const made = pieceInto(
			doc,
			`<p:transition ${DECLARED} spd="${transition.speed}"${transition.advanceAfter !== null ? ` advTm="${Math.max(0, Math.round(transition.advanceAfter))}"` : ''}${transition.onClick ? '' : ' advClick="0"'}>${transition.kind === 'fade' ? '<p:fade/>' : transition.kind === 'push' ? `<p:push dir="${transition.direction}"/>` : '<p:cut/>'}</p:transition>`,
		);
		// The transition stands after the slide's colours and before its time tree.
		const after = childIn(root, P, 'clrMapOvr') ?? childIn(root, P, 'cSld');
		root.insertBefore(made, after!.nextSibling);
		if (old) root.removeChild(old);
	}
	pkg.setXml(part, doc);
}
