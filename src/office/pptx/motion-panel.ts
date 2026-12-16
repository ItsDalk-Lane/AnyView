/**
 * The workspace for what moves on the slide in view, and for how the slide changes to the next: the animations the file holds — on which
 * object, what each does, how it starts, how long it waits and runs — read, changed, reordered, taken away and played over the canvas;
 * and the transition of the slide, set and played from the slide before it. The time tree and the transition are changed in the file and
 * the changed file is opened in place of the old one; what is played is drawn over the canvas from copies, and nothing of the file is
 * moved to play it. While a preview plays, the card steps aside to a corner and lets every press on the slide through.
 */
import { AppError, isAppError } from '../../core/contracts';
import { endOnEscape, endWithHost } from '../../core/dialog';
import { element, setText } from '../../core/dom';
import type { DeckDocument, DeckShape } from './deck';
import { TRIGGER_LABELS, effectName, type EffectDraft, type EffectName, type EffectRecord, type TransitionRecord, type Trigger, type Way } from './timing';
import { DeckPlayback, sheetOf, type Entrance } from './show';
import type { Pixels } from './playback';

type Tone = 'info' | 'warning' | 'error';
type View = 'motion' | 'transition';
type Standing = { effects: EffectRecord[]; unknown: number; shapes: DeckShape[]; transition: TransitionRecord };

/** The effects a user may choose, with what each is as PowerPoint numbers it. */
const CHOICES: Array<[EffectName, string]> = [
	['fade', '淡入'],
	['fly', '飞入'],
	['appear', '出现'],
	['grow', '放大（强调）'],
	['fadeOut', '淡出'],
	['disappear', '消失'],
];
const WAY_LABELS: Array<[Way, string]> = [
	['u', '向上'],
	['d', '向下'],
	['l', '向左'],
	['r', '向右'],
];
const SPEEDS: Array<[TransitionRecord['speed'], string]> = [
	['slow', '慢速'],
	['med', '中速'],
	['fast', '快速'],
];
/** The slide before the first one, as a show has it: black. */
function blackLike(pixels: Pixels): Pixels {
	const data = new Uint8ClampedArray(pixels.width * pixels.height * 4);
	for (let at = 3; at < data.length; at += 4) data[at] = 255;
	return { width: pixels.width, height: pixels.height, data };
}
const whole = (text: string, what: string, least: number, most: number): number => {
	const value = Number(text);
	if (!Number.isFinite(value) || value < least || value > most) throw new AppError('unsupported', `${what}要填 ${least} 到 ${most} 之间的数`);
	return Math.round(value);
};

export function showMotionPanel(host: HTMLElement, options: { deck: DeckDocument; view?: View; signal?: AbortSignal }): Promise<void> {
	const { deck } = options;
	const doc = host.ownerDocument;
	const layer = element(doc, 'div', { cls: 'anyview-dialog-layer', parent: doc.body });
	layer.addEventListener('pointerdown', (event) => event.stopPropagation());
	const card = element(doc, 'div', { cls: 'anyview-dialog anyview-motion-panel', attr: { role: 'dialog', 'aria-modal': 'true', 'aria-label': '动画与切换', tabindex: '-1' }, parent: layer });
	setText(element(doc, 'h3', { cls: 'anyview-dialog-title', parent: card }), '动画与切换');
	let view: View = options.view ?? 'motion';
	const tabs = element(doc, 'div', { cls: 'anyview-motion-tabs', attr: { role: 'tablist', 'aria-label': '动画或切换' }, parent: card });
	const body = element(doc, 'div', { cls: 'anyview-dialog-body', parent: card });
	const status = element(doc, 'p', { cls: 'anyview-dialog-message', attr: { role: 'status', 'aria-live': 'polite' }, parent: card });
	const actions = element(doc, 'div', { cls: 'anyview-dialog-actions', parent: card });
	let busy = false;
	/** Whether a preview is playing over the canvas. */
	let playing = false;
	let ticker: number | null = null;
	const say = (message: string, tone: Tone = 'info'): void => {
		setText(status, message);
		status.dataset.tone = tone;
	};
	const play = new DeckPlayback({ host, deck, say });
	/** What is said of the preview while it plays: where it is among the clicks of the slide. */
	const told = (): void => {
		if (!playing || !play.on) return;
		const { of, made } = play.clicksMade;
		say(of === 0 ? '预览中：这一页没有动画；Esc 停止' : `预览中：单击幻灯片继续（第 ${made} / ${of} 次单击）；Esc 停止`);
	};
	/** Ends the preview, and brings the card back. */
	const endPreview = (): void => {
		if (ticker !== null) window.clearInterval(ticker);
		ticker = null;
		play.stop();
		if (!playing) return;
		playing = false;
		layer.classList.remove('anyview-motion-pass');
		card.classList.remove('anyview-motion-playing');
		drawTabs();
	};
	/** What a control does; an error is said, and the slide is read again. */
	const act = async (run: () => Promise<unknown>): Promise<unknown> => {
		if (busy) return undefined;
		busy = true;
		card.setAttribute('aria-busy', 'true');
		try {
			const result = await run();
			say('已应用');
			return result;
		} catch (error) {
			if (isAppError(error) && error.code === 'cancelled') say('已取消', 'warning');
			else say(error instanceof Error ? error.message : String(error), 'error');
			return undefined;
		} finally {
			busy = false;
			card.removeAttribute('aria-busy');
			await refresh();
		}
	};
	const button = (parent: HTMLElement, label: string, run: () => Promise<unknown>, title?: string, testid?: string): HTMLButtonElement => {
		const made = element(doc, 'button', { text: label, cls: 'anyview-button', attr: { type: 'button', ...(title ? { title } : {}), ...(testid ? { 'data-testid': testid } : {}) }, parent });
		made.addEventListener('click', () => void act(run));
		return made;
	};
	/** A control that plays: it says of itself how it went, for it goes on after the click. */
	const player = (parent: HTMLElement, label: string, run: () => Promise<void>, title: string, testid: string): HTMLButtonElement => {
		const made = element(doc, 'button', { text: label, cls: 'anyview-button', attr: { type: 'button', title, 'data-testid': testid }, parent });
		made.addEventListener('click', () => void run().catch((error: unknown) => say(error instanceof Error ? error.message : String(error), 'error')));
		return made;
	};
	const select = <T extends string>(parent: HTMLElement, label: string, entries: Array<[T, string]>, value: T): HTMLSelectElement => {
		const made = element(doc, 'select', { cls: 'anyview-dialog-input', attr: { 'aria-label': label }, parent });
		for (const [at, text] of entries) element(doc, 'option', { text, attr: { value: at }, parent: made });
		made.value = value;
		return made;
	};
	const number = (parent: HTMLElement, label: string, value: number | string): HTMLInputElement => {
		const made = element(doc, 'input', { cls: 'anyview-dialog-input', attr: { type: 'number', min: '0', step: '50', 'aria-label': label }, parent });
		made.value = String(value);
		return made;
	};
	/** Asks for the ways of starting, the delay and the duration of an effect. */
	const asking = (parent: HTMLElement, trigger: Trigger, delay: number, duration: number): { trigger: HTMLSelectElement; delay: HTMLInputElement; duration: HTMLInputElement } => {
		element(doc, 'span', { cls: 'anyview-masters-word', text: '开始', parent });
		const way = select(parent, '开始方式', Object.entries(TRIGGER_LABELS) as Array<[Trigger, string]>, trigger);
		element(doc, 'span', { cls: 'anyview-masters-word', text: '延迟', parent });
		const waited = number(parent, '延迟（毫秒）', delay);
		element(doc, 'span', { cls: 'anyview-masters-word', text: '毫秒，时长', parent });
		const ran = number(parent, '时长（毫秒）', duration);
		element(doc, 'span', { cls: 'anyview-masters-word', text: '毫秒', parent });
		return { trigger: way, delay: waited, duration: ran };
	};
	const changeOf = (asked: { trigger: HTMLSelectElement; delay: HTMLInputElement; duration: HTMLInputElement }): { trigger: Trigger; delay: number; duration: number } => ({
		trigger: asked.trigger.value as Trigger,
		delay: whole(asked.delay.value, '延迟', 0, 60_000),
		duration: whole(asked.duration.value, '时长', 1, 60_000),
	});

	/**
	 * Plays the slide over the canvas: from entering it as it is, or — given what it comes on from, the slide before it and how the file
	 * says it changes — by that transition first, and then from its clicks. The card steps aside while it plays.
	 */
	const preview = async (entrance?: () => Promise<Entrance | null>): Promise<void> => {
		if (busy) return;
		if (!deck.canPlay) {
			say('这个环境里没有可以播放动画的画布', 'warning');
			return;
		}
		endPreview();
		busy = true;
		card.setAttribute('aria-busy', 'true');
		// The card steps aside at once: what is prepared takes a moment, and the slide is to be seen.
		playing = true;
		layer.classList.add('anyview-motion-pass');
		card.classList.add('anyview-motion-playing');
		drawTabs();
		say('正在准备预览…');
		try {
			const coming = entrance ? await entrance() : null;
			await play.prepare();
			play.enter(undefined, coming ?? undefined);
			card.focus();
			told();
			ticker = window.setInterval(told, 250);
		} catch (error) {
			endPreview();
			say(error instanceof Error ? error.message : String(error), 'error');
		} finally {
			busy = false;
			card.removeAttribute('aria-busy');
			await refresh();
		}
	};

	const drawTabs = (): void => {
		tabs.replaceChildren();
		for (const [at, label] of [['motion', '动画'], ['transition', '切换']] as const) {
			const tab = element(doc, 'button', { text: label, cls: 'anyview-button', attr: { type: 'button', role: 'tab', 'aria-selected': String(view === at), ...(playing ? { disabled: '' } : {}) }, parent: tabs });
			tab.addEventListener('click', () => {
				view = at;
				drawTabs();
				void refresh();
			});
		}
	};

	/** The slide as the deck holds it; said and nothing when it cannot be read. */
	const standing = async (): Promise<Standing | null> => {
		try {
			const [effects, unknown, shapes, transition] = await Promise.all([deck.effects(), deck.unknownEffects(), deck.shapes(), deck.transition()]);
			return { effects, unknown, shapes, transition };
		} catch (error) {
			say(error instanceof Error ? error.message : String(error), 'error');
			return null;
		}
	};

	const refresh = async (): Promise<void> => {
		if (playing) return;
		const now = await standing();
		body.replaceChildren();
		actions.replaceChildren();
		if (!now) return;
		const { effects, shapes, transition } = now;
		element(doc, 'button', { text: '关闭', cls: 'anyview-button', attr: { type: 'button' }, parent: actions }).addEventListener('click', finish);
		if (view === 'motion') {
			// What plays comes first: the preview of the slide as it is.
			const showing = element(doc, 'div', { cls: 'anyview-masters-row', attr: { 'aria-label': '预览' }, parent: body });
			player(showing, '预览动画', () => preview(), '在画布上从进入这一页开始播放：单击幻灯片继续每一次单击；播放不改变文件', 'anyview-motion-preview');
			if (!deck.canPlay) setText(element(doc, 'span', { cls: 'anyview-masters-preview', text: '这个环境里没有可以播放动画的画布', parent: showing }), '这个环境里没有可以播放动画的画布');
			if (now.unknown > 0) setText(element(doc, 'p', { cls: 'anyview-dialog-message', attr: { 'data-tone': 'warning' }, parent: body }), `这一页有 ${now.unknown} 个本插件不认识的动画节点，已原样保留；它们不能被调整顺序或开始方式，可以先删除它们。`);
			// Each effect, in its order, with what may be changed of it.
			if (effects.length === 0) setText(element(doc, 'p', { cls: 'anyview-dialog-message', parent: body }), '这一页没有动画。');
			for (const [at, one] of effects.entries()) {
				const row = element(doc, 'div', { cls: 'anyview-motion-effect', attr: { 'data-testid': 'anyview-motion-effect' }, parent: body });
				const head = element(doc, 'div', { cls: 'anyview-motion-head', parent: row });
				const target = shapes.find((each) => each.sourceId === one.target);
				const named = `「${target?.name || `对象 ${one.target}`}」`;
				setText(element(doc, 'strong', { parent: head }), `${at + 1}. ${named}`);
				setText(element(doc, 'span', { parent: head }), `${effectName(one.name)} · 第 ${one.click} 次单击`);
				const steps = element(doc, 'span', { parent: head });
				const up = element(doc, 'button', { text: '▲', cls: 'anyview-button', attr: { type: 'button', title: '把这一条动画向前移一位', 'aria-label': `向前移动第 ${at + 1} 条动画`, ...(at === 0 || now.unknown > 0 ? { disabled: '' } : {}) }, parent: steps });
				up.addEventListener('click', () => void act(() => deck.moveEffect(one.id, -1)));
				const down = element(doc, 'button', { text: '▼', cls: 'anyview-button', attr: { type: 'button', title: '把这一条动画向后移一位', 'aria-label': `向后移动第 ${at + 1} 条动画`, ...(at === effects.length - 1 || now.unknown > 0 ? { disabled: '' } : {}) }, parent: steps });
				down.addEventListener('click', () => void act(() => deck.moveEffect(one.id, 1)));
				const gone = element(doc, 'button', { text: '删除', cls: 'anyview-button', attr: { type: 'button', title: '删除这一条动画；对象留在页面上', 'aria-label': `删除第 ${at + 1} 条动画` }, parent: head });
				gone.addEventListener('click', () => void act(() => deck.removeEffects([one.id])));
				const asked = asking(row, one.trigger, one.delay, one.duration);
				if (now.unknown > 0) asked.trigger.disabled = true;
				button(row, '应用', () => deck.updateEffect(one.id, changeOf(asked)), '改这一条动画的开始方式、延迟和时长');
			}
			// A new effect: on an object of the slide, at the end of what is there.
			const adding = element(doc, 'div', { cls: 'anyview-motion-effect', attr: { 'aria-label': '添加动画' }, parent: body });
			setText(element(doc, 'div', { cls: 'anyview-motion-head', text: '添加动画', parent: adding }), '添加动画');
			const line = element(doc, 'div', { cls: 'anyview-masters-row', parent: adding });
			element(doc, 'span', { cls: 'anyview-masters-word', text: '对象', parent: line });
			const chosen = deck.selection().shapes.at(-1);
			const picked = shapes.find((each) => each.id === chosen)?.sourceId ?? shapes[0]?.sourceId;
			const objects = element(doc, 'select', { cls: 'anyview-dialog-input', attr: { 'aria-label': '给哪个对象添加动画' }, parent: line });
			for (const each of shapes) element(doc, 'option', { text: each.name || `对象 ${each.sourceId}`, attr: { value: String(each.sourceId) }, parent: objects });
			if (picked !== undefined) objects.value = String(picked);
			element(doc, 'span', { cls: 'anyview-masters-word', text: '效果', parent: line });
			const what = select(line, '动画效果', CHOICES, 'fade');
			const asked = asking(adding, 'click', 0, 500);
			if (shapes.length === 0) setText(element(doc, 'p', { cls: 'anyview-dialog-message', parent: adding }), '这一页没有可以加动画的对象。');
			else {
				const add = element(doc, 'button', { text: '添加动画', cls: 'anyview-button', attr: { type: 'button', 'data-testid': 'anyview-motion-add' }, parent: adding });
				add.addEventListener('click', () =>
					void act(() => {
						const change = changeOf(asked);
						const draft: EffectDraft = { target: Number(objects.value), name: what.value as EffectName, trigger: change.trigger, delay: change.delay, duration: change.duration };
						return deck.addEffect(draft);
					}),
				);
			}
		} else {
			// How the slide changes to the next.
			const effect = element(doc, 'div', { cls: 'anyview-masters-row', parent: body });
			element(doc, 'span', { cls: 'anyview-masters-ask', text: '切换效果', parent: effect });
			const kind = select(effect, '切换效果', [['none', '无'], ['fade', '淡化'], ['push', '推进']] as Array<[TransitionRecord['kind'], string]>, transition.kind === 'other' ? 'fade' : transition.kind);
			const way = select(effect, '推进的方向', WAY_LABELS, transition.direction ?? 'u');
			way.hidden = kind.value !== 'push';
			kind.addEventListener('change', () => {
				way.hidden = kind.value !== 'push';
			});
			const speed = element(doc, 'div', { cls: 'anyview-masters-row', parent: body });
			element(doc, 'span', { cls: 'anyview-masters-ask', text: '速度', parent: speed });
			select(speed, '切换速度', SPEEDS, transition.speed);
			// Both may be set: a slide goes on by itself after its time, or at a click before that.
			const click = element(doc, 'label', { cls: 'anyview-masters-choice', parent: body });
			const onClick = element(doc, 'input', { attr: { type: 'checkbox', 'aria-label': '单击鼠标时换片' }, parent: click });
			onClick.checked = transition.onClick;
			element(doc, 'span', { text: '单击鼠标时换片', parent: click });
			const time = element(doc, 'label', { cls: 'anyview-masters-choice', parent: body });
			const timed = element(doc, 'input', { attr: { type: 'checkbox', 'aria-label': '自动换片' }, parent: time });
			timed.checked = transition.advanceAfter !== null;
			const seconds = number(time, '多少秒后自动换片', Math.round((transition.advanceAfter ?? 5) / 100) / 10);
			seconds.step = '0.1';
			seconds.disabled = !timed.checked;
			element(doc, 'span', { text: '秒后自动换片', parent: time });
			timed.addEventListener('change', () => {
				seconds.disabled = !timed.checked;
			});
			const doing = element(doc, 'div', { cls: 'anyview-masters-row', parent: body });
			button(doing, '应用', async () => {
				const after = timed.checked ? whole(String(Math.round(Number(seconds.value) * 1000)), '自动换片的时间', 0, 3_600_000) : null;
				await deck.setTransition({ kind: kind.value as TransitionRecord['kind'], direction: way.hidden ? null : (way.value as Way), speed: speed.querySelector<HTMLSelectElement>('select')!.value as TransitionRecord['speed'], advanceAfter: after, onClick: onClick.checked });
			}, '设置这一页换到下一页时的方式');
			player(doing, '预览切换', () => preview(async () => {
				// The slide before this one, as the hidden editor draws it; before the first slide a show has black.
				const number = deck.current()?.number ?? 1;
				const standing = await deck.export();
				const before = number > 1 ? await deck.paint(standing, number - 1) : blackLike(await deck.paint(standing, number));
				return { previous: sheetOf(before), transition: { kind: kind.value as TransitionRecord['kind'], direction: way.hidden ? null : (way.value as Way), speed: speed.querySelector<HTMLSelectElement>('select')!.value as TransitionRecord['speed'], advanceAfter: null, onClick: true } };
			}), '从上一页换到这一页，按上面选的效果和速度', 'anyview-motion-transition-preview');
			if (transition.kind === 'other') setText(element(doc, 'p', { cls: 'anyview-dialog-message', attr: { 'data-tone': 'warning' }, parent: body }), '这一页的切换效果是本插件不认识的一种，已原样保留；选择别的效果会替换它。');
		}
	};

	let done = false;
	let settle: () => void = () => undefined;
	let withHost = (): void => {};
	let withEscape = (): void => {};
	/** Closes the card: a preview playing ends, and the one waiting for the card is let go. */
	const finish = (): void => {
		if (done) return;
		done = true;
		options.signal?.removeEventListener('abort', finish);
		withEscape();
		withHost();
		endPreview();
		play.dispose();
		layer.remove();
		settle();
	};

	return new Promise((resolve) => {
		settle = resolve;
		drawTabs();
		layer.addEventListener('keydown', (event) => {
			// While a preview plays the card holds the focus, and the keys of a show step through it from there.
			if (!playing) return;
			if ([' ', 'Enter', 'ArrowRight', 'ArrowDown', 'PageDown', 'NumpadEnter'].includes(event.key)) {
				event.preventDefault();
				play.click();
				told();
			} else if (['ArrowLeft', 'ArrowUp', 'PageUp', 'Backspace'].includes(event.key)) {
				event.preventDefault();
				play.rewind();
				told();
			}
		});
		options.signal?.addEventListener('abort', finish, { once: true });
		withHost = endWithHost(doc, host, finish);
		// Heard from the document, and not only from inside the card: the focus comes once the panel is drawn, and a press on the
		// slide, which the card lets through while it plays, takes it out again.
		withEscape = endOnEscape(doc, layer, () => {
			// While a preview plays, Esc ends the preview and the card stays.
			if (playing) {
				endPreview();
				say('已停止预览');
				void refresh();
			} else finish();
		});
		void refresh().then(() => layer.querySelector<HTMLElement>('button, input, select')?.focus());
	});
}
