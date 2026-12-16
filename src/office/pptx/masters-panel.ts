/**
 * The workspace for the masters of a presentation, the layouts each one has and its theme: the chain the slide in view hangs on, what
 * the page inherits and what it sets itself, and what is changed where. A change on a master reaches every page that sets nothing of its
 * own, a change on a layout the pages that use it, a change on the page that page alone — so the scope is chosen first, and what the
 * scope reaches is said before anything is done, as a phone has no room to show all of it at once.
 */
import { AppError, isAppError } from '../../core/contracts';
import { confirmDialog, endOnEscape, endWithHost } from '../../core/dialog';
import { element, setText } from '../../core/dom';
import type { DeckDocument } from './deck';
import type { DeckPickFile } from './toolbar';
import type { Inheritance, LayoutRecord, MasterRecord, Placeholder, Place, Theme } from './masters';

/** The EMU in a centimetre: places are shown and typed in centimetres. */
const EMU_PER_CM = 360_000;
/** An inch, and the room a shared icon takes in the corner of a page. */
const INCH = 914_400;
const inCm = (emu: number): string => (emu / EMU_PER_CM).toFixed(2);
const fromCm = (text: string, what: string): number => {
	const value = Number(text);
	if (!Number.isFinite(value) || value <= 0) throw new AppError('unsupported', `${what}要填一个大于零的数（厘米）`);
	return Math.round(value * EMU_PER_CM);
};
const FROM: Record<string, string> = { page: '本页', layout: '布局', master: '母版', theme: '主题', none: '无' };
const isTitle = (type: string): boolean => type === 'title' || type === 'ctrTitle';
/** What a placeholder is called, as a user would. */
function named(placeholder: Placeholder): string {
	if (isTitle(placeholder.type)) return '标题';
	if (placeholder.type === 'body' || placeholder.type === 'obj') return placeholder.index ? `正文 ${placeholder.index + 1}` : '正文';
	const names: Record<string, string> = { subTitle: '副标题', dt: '日期', ftr: '页脚', sldNum: '页码' };
	return names[placeholder.type] ?? placeholder.type;
}
const samePlaceholder = (one: Placeholder, other: Placeholder): boolean => (one.type === other.type || (isTitle(one.type) && isTitle(other.type))) && (one.index ?? 0) === (other.index ?? 0);
const COLOUR_TYPES: Record<string, string> = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', webp: 'image/webp', svg: 'image/svg+xml' };
const hex = (input: HTMLInputElement): string => input.value.slice(1).toUpperCase();
type Scope = 'master' | 'layout' | 'page';
type Tone = 'info' | 'warning' | 'error';
type Standing = { chain: { master: MasterRecord; layout: LayoutRecord }; inheritance: Inheritance[]; theme: Theme | null };

export function showMastersPanel(host: HTMLElement, options: { deck: DeckDocument; pickFile?: DeckPickFile; signal?: AbortSignal }): Promise<void> {
	const { deck } = options;
	const doc = host.ownerDocument;
	const layer = element(doc, 'div', { cls: 'anyview-dialog-layer', parent: doc.body });
	layer.addEventListener('pointerdown', (event) => event.stopPropagation());
	const card = element(doc, 'div', { cls: 'anyview-dialog anyview-masters-panel', attr: { role: 'dialog', 'aria-modal': 'true', 'aria-label': '母版与布局' }, parent: layer });
	setText(element(doc, 'h3', { cls: 'anyview-dialog-title', parent: card }), '母版与布局');
	const chainLine = element(doc, 'p', { cls: 'anyview-dialog-message anyview-masters-chain', parent: card });
	const body = element(doc, 'div', { cls: 'anyview-dialog-body', parent: card });
	const status = element(doc, 'p', { cls: 'anyview-dialog-message', attr: { role: 'status', 'aria-live': 'polite' }, parent: card });
	const actions = element(doc, 'div', { cls: 'anyview-dialog-actions', parent: card });
	/** What is chosen: where a change is made. */
	let scope: Scope = 'master';
	let busy = false;
	const say = (message: string, tone: Tone = 'info'): void => {
		setText(status, message);
		status.dataset.tone = tone;
	};
	/** A line of what is asked: its controls, each with a word before it saying what it is. */
	const line = (ask: string, parent: HTMLElement): HTMLElement => {
		const made = element(doc, 'div', { cls: 'anyview-masters-row', parent });
		element(doc, 'span', { cls: 'anyview-masters-ask', text: ask, parent: made });
		return made;
	};
	const word = (parent: HTMLElement, text: string): void => {
		element(doc, 'span', { cls: 'anyview-masters-word', text, parent });
	};
	const number = (parent: HTMLElement, value: string, label: string): HTMLInputElement => {
		const input = element(doc, 'input', { cls: 'anyview-dialog-input', attr: { type: 'number', step: '0.1', min: '0', 'aria-label': label }, parent });
		input.value = value;
		return input;
	};
	const text = (parent: HTMLElement, value: string, label: string): HTMLInputElement => {
		const input = element(doc, 'input', { cls: 'anyview-dialog-input', attr: { type: 'text', 'aria-label': label }, parent });
		input.value = value;
		return input;
	};
	const colour = (parent: HTMLElement, value: string | null, label: string): HTMLInputElement => {
		const input = element(doc, 'input', { cls: 'anyview-dialog-color', attr: { type: 'color', 'aria-label': label }, parent });
		input.value = value ? `#${value}` : '#ffffff';
		return input;
	};
	const button = (parent: HTMLElement, label: string, run: () => Promise<unknown>, title?: string): HTMLButtonElement => {
		const made = element(doc, 'button', { text: label, cls: 'anyview-button', attr: { type: 'button', ...(title ? { title } : {}) }, parent });
		made.addEventListener('click', () => void act(run));
		return made;
	};
	/** Does something of the deck, says how it went, and shows the deck as it stands then. */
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
	/** The chain of the slide in view and what its placeholders inherit, as the deck stands; said and nothing when it cannot be read. */
	const standing = async (): Promise<Standing | null> => {
		try {
			const [chain, inheritance] = await Promise.all([deck.chain(), deck.inheritance()]);
			return { chain, inheritance, theme: chain.master.theme ? await deck.theme(chain.master.part) : null };
		} catch (error) {
			setText(chainLine, error instanceof Error ? error.message : String(error));
			return null;
		}
	};
	/** Four boxes for a place in centimetres — left, top, width, height — filled with what the place is now. */
	const placeControls = (parent: HTMLElement, box: Place | null, what: string): HTMLInputElement[] => {
		const made: HTMLInputElement[] = [];
		for (const [side, value] of [['左', box?.x], ['上', box?.y], ['宽', box?.width], ['高', box?.height]] as const) {
			word(parent, side);
			made.push(number(parent, value === undefined ? '' : inCm(value), `${what}的${side}（厘米）`));
		}
		return made;
	};
	const placeOf = (inputs: HTMLInputElement[], what: string): Place => {
		const [left, top, width, height] = inputs.map((one) => fromCm(one.value, what));
		return { x: left!, y: top!, width: width!, height: height! };
	};
	/** The placeholders of the part the scope changes: the master's, or the layout's. */
	const holdersFor = (scope: Scope, chain: Standing['chain']): MasterRecord['holders'] => (scope === 'layout' ? chain.layout : chain.master).holders;

	const refresh = async (): Promise<void> => {
		const now = await standing();
		body.replaceChildren();
		if (!now) return;
		const { chain, inheritance, theme } = now;
		const { master, layout } = chain;
		const title = inheritance.find((one) => isTitle(one.placeholder.type));
		const bodyText = inheritance.find((one) => !isTitle(one.placeholder.type));
		setText(chainLine, `第 ${deck.view.number} 页 → 布局「${layout.name ?? '未命名布局'}」（${layout.slides.length} 页在用）→ 母版「${master.name ?? '母版'}」（主题「${theme?.name ?? '无'}」，共 ${master.slides.length} 页）\n这个母版的布局：${master.layouts.map((one) => `「${one.name ?? '未命名布局'}」${one.slides.length} 页`).join('、')}`);

		// The scope comes first: what a change reaches is said with it.
		const scopes = element(doc, 'fieldset', { cls: 'anyview-masters-scope', parent: body });
		setText(element(doc, 'legend', { text: '作用范围', parent: scopes }), '作用范围');
		const choices: Array<[Scope, string]> = [['master', `母版：影响 ${master.slides.length} 页`], ['layout', `布局：影响 ${layout.slides.length} 页`], ['page', '仅当前页']];
		for (const [value, label] of choices) {
			const choice = element(doc, 'label', { cls: 'anyview-masters-choice', parent: scopes });
			const radio = element(doc, 'input', { attr: { type: 'radio', name: 'anyview-masters-scope', value }, parent: choice });
			radio.checked = scope === value;
			radio.addEventListener('change', () => {
				scope = value;
				void refresh();
			});
			element(doc, 'span', { text: label, parent: choice });
		}

		if (scope === 'master') {
			const background = line('背景颜色', body);
			const fill = colour(background, master.background, '母版背景颜色');
			button(background, '应用', () => deck.setMasterBackground(hex(fill)), '改母版的背景；没有设置自己背景的页面都会显示它');
			const titles = line('标题样式', body);
			word(titles, '颜色');
			const titleColour = colour(titles, title?.inherited.colour ?? null, '母版标题颜色');
			word(titles, '字号（磅）');
			const titleSize = number(titles, String((title?.inherited.size ?? 0) / 100), '母版标题字号（磅）');
			button(titles, '应用', () => deck.setMasterText('title', { colour: hex(titleColour), size: Math.round(Number(titleSize.value) * 100) }), '改母版的标题样式；没有自己设置颜色和字号的标题都会跟着变');
			const bodies = line('正文样式', body);
			word(bodies, '颜色');
			const bodyColour = colour(bodies, bodyText?.inherited.colour ?? null, '母版正文颜色');
			word(bodies, '字号（磅）');
			const bodySize = number(bodies, String((bodyText?.inherited.size ?? 0) / 100), '母版正文字号（磅）');
			button(bodies, '应用', () => deck.setMasterText('body', { colour: hex(bodyColour), size: Math.round(Number(bodySize.value) * 100) }), '改母版的正文样式；没有自己设置颜色和字号的正文都会跟着变');
			const fonts = line('主题字体', body);
			word(fonts, '标题');
			const titleFont = text(fonts, theme?.majorEastAsian || theme?.majorLatin || '', '标题字体');
			word(fonts, '正文');
			const bodyFont = text(fonts, theme?.minorEastAsian || theme?.minorLatin || '', '正文字体');
			button(fonts, '应用', async () => {
				const change: { majorLatin?: string; majorEastAsian?: string; minorLatin?: string; minorEastAsian?: string } = {};
				if (titleFont.value.trim()) change.majorLatin = change.majorEastAsian = titleFont.value.trim();
				if (bodyFont.value.trim()) change.minorLatin = change.minorEastAsian = bodyFont.value.trim();
				if (Object.keys(change).length === 0) throw new AppError('unsupported', '先填一个字体名');
				await deck.setThemeFonts(change);
			}, '改主题给标题和正文的字体；写了字体的文字不变，其余的都跟着变');
			const icon = line('共享图标', body);
			button(icon, '选择图片，放到每页右下角…', async () => {
				const pick = options.pickFile;
				if (!pick) throw new AppError('unsupported', '这里不能选择库里的文件');
				const file = await pick({ extensions: Object.keys(COLOUR_TYPES), title: '选择放到每一页上的图标' });
				if (!file) throw new AppError('cancelled', '已取消');
				const contentType = COLOUR_TYPES[file.path.split('.').pop()?.toLowerCase() ?? ''];
				if (!contentType) throw new AppError('unsupported', `不认识这种图片：${file.path}`);
				const room = deck.room;
				await deck.addMasterPicture({ bytes: file.bytes, contentType }, { x: room.width - 2 * INCH, y: room.height - 2 * INCH, width: INCH, height: INCH }, file.path.split('/').pop() ?? '共享图标');
			}, '把一张图片放到母版上：每一页都会显示它');
		}
		if (scope === 'master' || scope === 'layout') {
			// Where the placeholders stand, on the master or on the layout.
			const part = scope === 'layout' ? layout.part : master.part;
			for (const one of inheritance) {
				const holder = holdersFor(scope, chain).find((each) => samePlaceholder(each.placeholder, one.placeholder));
				if (!holder) continue;
				const asked = line(`${named(one.placeholder)}位置`, body);
				const inputs = placeControls(asked, holder.box ?? one.box, named(one.placeholder));
				const placeholder = one.placeholder;
				button(asked, '应用', () => deck.setHolderBox(part, placeholder, placeOf(inputs, `${named(placeholder)}位置`)), `改${scope === 'layout' ? '布局' : '母版'}上${named(placeholder)}占位符的位置；没有自己移动过的页面都会跟着变`);
			}
		} else {
			// The page alone: what it sets itself, and what it takes off again.
			if (inheritance.length === 0) setText(element(doc, 'p', { cls: 'anyview-dialog-message', parent: body }), '这一页没有占位符：它的对象都是本页自己的。');
			else {
				const wrap = element(doc, 'div', { cls: 'anyview-masters-table-wrap', parent: body });
				const table = element(doc, 'table', { cls: 'anyview-masters-table', attr: { 'aria-label': '本页占位符' }, parent: wrap });
				const head = element(doc, 'thead', { parent: table });
				const headings = element(doc, 'tr', { parent: head });
				for (const title of ['占位符', '位置（厘米）', '字号（磅）', '颜色', '']) setText(element(doc, 'th', { text: title, parent: headings }), title);
				const rows = element(doc, 'tbody', { parent: table });
				for (const one of inheritance) {
					const cells = element(doc, 'tr', { parent: rows });
					setText(element(doc, 'td', { text: named(one.placeholder), parent: cells }), named(one.placeholder));
					setText(element(doc, 'td', { parent: cells }), `${one.box ? `${inCm(one.box.x)}、${inCm(one.box.y)}、${inCm(one.box.width)}×${inCm(one.box.height)}` : '—'}（${one.boxFrom === 'page' ? '本页' : `继承自${FROM[one.boxFrom] ?? one.boxFrom}`}）`);
					setText(element(doc, 'td', { parent: cells }), `${(one.own?.size ?? one.inherited.size ?? 0) / 100}（${one.own?.size ? '本页' : `继承自${FROM[one.inherited.sizeFrom] ?? one.inherited.sizeFrom}`}）`);
					const paint = element(doc, 'td', { parent: cells });
					const swatch = element(doc, 'span', { cls: 'anyview-masters-swatch', attr: { 'aria-hidden': 'true' }, parent: paint });
					swatch.style.backgroundColor = `#${one.own?.colour ?? one.inherited.colour ?? 'ffffff'}`;
					element(doc, 'span', { text: `${one.own?.colour ?? one.inherited.colour ?? '—'}（${one.own?.colour ? '本页' : `继承自${FROM[one.inherited.colourFrom] ?? one.inherited.colourFrom}`}）`, parent: paint });
					const last = element(doc, 'td', { parent: cells });
					const reset = element(doc, 'button', { text: '重置', cls: 'anyview-button', attr: { type: 'button', title: `把${named(one.placeholder)}的位置、字号、颜色和字体恢复为继承的值；文字不变` }, parent: last });
					reset.disabled = one.own === null && one.boxFrom !== 'page';
					reset.addEventListener('click', () => void act(() => deck.resetSlide([one.id])));
				}
				const all = line('本页覆盖', body);
				button(all, '全部重置', () => deck.resetSlide(), '把这一页每个占位符的位置、字号、颜色和字体恢复为继承的值；文字不变');
				const painting = line('文字颜色', body);
				const fill = colour(painting, null, '本页文字颜色');
				word(painting, '应用到');
				const which = element(doc, 'select', { cls: 'anyview-dialog-input', attr: { 'aria-label': '文字颜色应用到哪个占位符' }, parent: painting });
				for (const one of inheritance) element(doc, 'option', { text: named(one.placeholder), attr: { value: String(one.id) }, parent: which });
				button(painting, '应用', () => deck.setSlideColour(hex(fill), [Number(which.value)]), '把这一页所选占位符的文字设为本页自己的颜色；母版和其它页面不变');
			}
			const background = line('本页背景', body);
			const fill = colour(background, null, '本页背景颜色');
			button(background, '应用', () => deck.setSlideBackground(hex(fill)), '只给这一页一个背景；其它页面不变');
			button(background, '清除本页背景', () => deck.setSlideBackground(null), '去掉这一页自己的背景，让它显示布局和母版的背景');
		}

		// The layout of the page, and — for this page alone — a master of its own.
		const changing = line('切换布局', body);
		const target = element(doc, 'select', { cls: 'anyview-dialog-input', attr: { 'aria-label': '切换到哪个布局' }, parent: changing });
		for (const one of master.layouts) element(doc, 'option', { text: `${one.name ?? '未命名布局'}（${one.slides.length} 页在用）${one.part === layout.part ? '（当前）' : ''}`, attr: { value: one.part }, parent: target });
		target.value = layout.part;
		const preview = element(doc, 'span', { cls: 'anyview-masters-preview', attr: { 'aria-live': 'polite' }, parent: changing });
		const tell = async (): Promise<void> => {
			if (target.value === layout.part) {
				setText(preview, '这就是当前布局');
				return;
			}
			try {
				const change = await deck.layoutChange(target.value);
				const found = change.matched.map((one) => named(one.from)).join('、');
				setText(preview, change.kept.length > 0 ? `切换后：${found}找到对应的占位符；${change.kept.map((one) => `「${one.name || '对象'}」`).join('、')}在新布局里没有对应的占位符，将保留为本页的独立对象` : `切换后：${found}都找到对应的占位符`);
			} catch (error) {
				setText(preview, error instanceof Error ? error.message : String(error));
			}
		};
		target.addEventListener('change', () => void tell());
		void tell();
		button(changing, '切换', async () => {
			if (target.value === layout.part) throw new AppError('unsupported', '这一页已经在用这个布局');
			await deck.setLayout(target.value);
		}, '把这一页换到另一个布局：有对应占位符的保持为占位符，其余的保留为本页的独立对象，位置不变');
		const copying = line('独立样式', body);
		button(copying, '为这一页复制一份母版…', async () => {
			const yes = await confirmDialog(host, { title: '为这一页复制一份母版', message: `之后对母版「${master.name ?? '母版'}」的修改不再影响这一页；这一页改用复制出的母版，样式从现在开始各自设置。其它 ${Math.max(0, master.slides.length - 1)} 页不受影响。这一步可以撤销。`, okLabel: '复制' });
			if (yes) await deck.copyMaster();
		}, '这一页要用别的页面都不用的共用样式时：复制一份母版，只给这一页用');
	};

	return new Promise((resolve) => {
		let done = false;
		let withHost = (): void => {};
		let withEscape = (): void => {};
		const finish = (): void => {
			if (done) return;
			done = true;
			options.signal?.removeEventListener('abort', finish);
			withEscape();
			withHost();
			layer.remove();
			resolve();
		};
		element(doc, 'button', { text: '关闭', cls: 'anyview-button', attr: { type: 'button' }, parent: actions }).addEventListener('click', finish);
		options.signal?.addEventListener('abort', finish, { once: true });
		withHost = endWithHost(doc, host, finish);
		// The focus comes once the panel is drawn; till then, and after a click on the shade, Escape is heard from the document.
		withEscape = endOnEscape(doc, layer, finish);
		void refresh().then(() => layer.querySelector<HTMLInputElement>('input, select, button')?.focus());
	});
}
