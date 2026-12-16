/**
 * The deck's own controls, above the engine's toolbar: what the engine has no button for — hiding a slide, taking one away cleanly, moving
 * one by its thumbnail, undoing across a change made in the file, and a show that leaves hidden slides out — what is done to several objects
 * at once and to an object's own part — copied, grouped, turned, lined up, its text, bullets, the see-through of its fill, a picture's crop,
 * the cells of a table — and, for a phone, a strip of thumbnails to swipe and the slide's controls behind one button. They are plain elements
 * beside the editor, and every one of them does its work through the deck.
 */
import { askChoice, askDialog, confirmDialog } from '../../core/dialog';
import { element, setText } from '../../core/dom';
import { AppError, isAppError } from '../../core/contracts';
import type { DeckDocument, DeckShape, DeckSlide } from './deck';
import type { Bullet, Cell, Crop, TableStyle } from './shapes';
import { showMastersPanel } from './masters-panel';
import { showMotionPanel } from './motion-panel';
import { DeckShow } from './present';
import { effectName } from './timing';

/** What one control does. An error it throws is shown in the status line, not thrown on. */
export type DeckItem = { label: string; title: string; run: (deck: DeckDocument) => void | Promise<void>; enabled?(deck: DeckDocument): boolean; pressed?(deck: DeckDocument): boolean };

/** What the host gives when a picture is asked of its files. */
export type DeckPickFile = (options: { extensions: string[]; title: string }) => Promise<{ path: string; bytes: Uint8Array } | null>;

const ADD_TITLE = '加选：开启后，点选对象是加上而不是换掉，用来选多个；电脑上也可以按住 Shift 或 Ctrl 点选';
const MORE_TITLE = '对象的其他操作：层级、项目符号、行距、透明度、裁剪、替换图片与表格';

/**
 * What goes into the editor's own shaded tree: its strip of slides takes a drag, a hidden slide says so, a show leaves nothing of the editor
 * but the slide, and on a phone the strip lies along the top to be swiped.
 */
export const PPTX_STYLES = `
	/* The strip of slides: a slide is dragged onto another, before or after it by where it is let go. */
	aside > button[data-anyview-slide] { position: relative; cursor: grab; }
	aside > button[data-anyview-slide][data-dragging='true'] { opacity: 0.45; }
	aside > button[data-anyview-slide][data-drop='before'] { box-shadow: 0 -4px 0 0 var(--interactive-accent, #7f6df2); }
	aside > button[data-anyview-slide][data-drop='after'] { box-shadow: 0 4px 0 0 var(--interactive-accent, #7f6df2); }
	aside > button[data-anyview-slide][data-hidden='true'] canvas { opacity: 0.55; }
	.anyview-pptx-mark { position: absolute; left: 4px; bottom: 4px; padding: 0 4px; border-radius: 3px; background: rgba(0, 0, 0, 0.65); color: #fff; font-size: 10px; line-height: 14px; }
	/* What the plugin draws over the slide while objects are dragged: where a dragged object would land, and the guides it snaps to. It takes no pointer itself. */
	.anyview-pptx-layer { position: absolute; left: 0; top: 0; width: 100%; height: 100%; pointer-events: none; }
	/* What is played over the canvas: the slide's animations and how it comes on. While it is there it takes every press on the slide — in a show too, where the editor's own surface around it takes none. */
	.anyview-pptx-play { position: absolute; z-index: 3; cursor: pointer; touch-action: none; pointer-events: auto; }
	/* A show: the deck fills the screen, and nothing of the editor is there but the slide. */
	:host(.anyview-pptx-presenting) [data-testid="pptx-editor-toolbar"],
	:host(.anyview-pptx-presenting) aside,
	:host(.anyview-pptx-presenting) div:has(> [data-testid="pptx-notes-textarea"]) { display: none !important; }
	:host(.anyview-pptx-presenting) [role="application"] { pointer-events: none; }
	/* A phone: the strip of slides lies along the top, to be swiped, and each picture is smaller. */
	@media (max-width: 700px) {
		div:has(> aside) { flex-direction: column !important; }
		aside {
			width: auto !important;
			flex: 0 0 auto !important;
			display: flex !important;
			flex-direction: row !important;
			overflow-x: auto !important;
			overflow-y: hidden !important;
			padding: 6px !important;
			border-right: 0 !important;
			border-bottom: 1px solid #d8dee6;
		}
		aside > button { width: auto !important; flex: 0 0 auto !important; margin: 0 3px !important; }
		aside > button > span:first-child { display: none; }
		aside > button > span:last-child { width: 96px !important; }
		aside > button canvas { width: 96px !important; height: 54px !important; }
	}
`;

/** How long a drag of a slide may go without being heard of before the strip stops waiting for it. */
const DRAG_PATIENCE = 10_000;
/** The slides are read again at least this often while nothing is typed, for what the engine's own buttons changed. */
const READ_EVERY = 2_000;
const HIDE_TITLE = '隐藏当前幻灯片：放映时跳过它；再按一次取消隐藏';

export class DeckTools {
	readonly el: HTMLElement;
	private readonly statusEl: HTMLElement;
	private readonly waitEl: HTMLElement;
	private readonly slideEl: HTMLSelectElement;
	private readonly buttons: Array<{ button: HTMLButtonElement; item: DeckItem }> = [];
	private readonly timer: number;
	private readonly more: HTMLElement;
	private readonly toggle: HTMLButtonElement | null = null;
	private observer: MutationObserver | null = null;
	/** The slides as they were last read from the deck. */
	private slides: DeckSlide[] = [];
	private listed = '';
	private reading = false;
	private readAt = 0;
	private dirty = true;
	/** The slide being dragged from the strip, and when its drag began. */
	private drag: string | null = null;
	private dragAt = 0;
	private said = '';
	private where = '';
	private wasBusy = false;
	/** The show, when one is on; it keeps to itself what the deck was when it began. */
	private readonly show: DeckShow;
	private disposed = false;

	constructor(private readonly options: { host: HTMLElement; deck: DeckDocument; pickFile?: DeckPickFile }) {
		const { host, deck } = options;
		const doc = host.ownerDocument;
		host.classList.add('anyview-pptx-host');
		this.el = element(doc, 'div', { cls: 'anyview-word-tools anyview-pptx-tools', attr: { role: 'toolbar', 'aria-label': '演示文稿工具' } });
		const editor = host.querySelector<HTMLElement>('.anyview-office-shadow-host');
		if (!editor) throw new Error('演示文稿的编辑器还没有放进页面');
		host.insertBefore(this.el, editor);
		this.more = element(doc, 'div', { cls: 'anyview-pptx-more', attr: { role: 'group', 'aria-label': '历史、备注和放映' }, parent: this.el });
		const head = this.addRow();
		this.slideEl = element(doc, 'select', { cls: 'anyview-word-select anyview-pptx-slide', attr: { 'aria-label': '幻灯片' }, parent: head });
		this.slideEl.addEventListener('change', () => void this.safe((one) => one.goTo(Number(this.slideEl.value))));
		if (!deck.readOnly) {
			// Shown on a phone alone, where the rows behind it are hidden until it is pressed.
			const toggle = element(doc, 'button', { cls: 'anyview-word-button anyview-pptx-toggle', text: '更多…', attr: { type: 'button', 'aria-expanded': 'false', title: '显示或隐藏历史、备注和从头放映的控件' }, parent: head });
			this.toggle = toggle;
			toggle.addEventListener('click', () => this.fold(host.classList.contains('anyview-pptx-open')));
			// The engine has a button for a new slide; these are the rest of what is done to the slide the user is on.
			const slides = this.addRow('幻灯片');
			this.addButton(slides, { label: '复制', title: '复制当前幻灯片，连同它的备注，放在它后面', run: async (one) => { const at = one.current(); if (at) await one.duplicate(at.id); } });
			this.addButton(slides, { label: '隐藏', title: HIDE_TITLE, run: (one) => this.toggleHidden(one) });
			this.addButton(slides, { label: '删除', title: '删除当前幻灯片，并清理引用它的节、自定义放映和超链接', run: (one) => this.removeSlide(one) });
			this.addButton(slides, { label: '◀', title: '把当前幻灯片向前移一页', run: (one) => this.nudge(one, -1) });
			this.addButton(slides, { label: '▶', title: '把当前幻灯片向后移一页', run: (one) => this.nudge(one, 1) });
			this.addButton(slides, { label: '放映', title: '从当前幻灯片开始放映；隐藏的幻灯片不放映', run: (one) => this.show.start(one.current()?.number ?? 1) });			// What is done to the objects chosen on the slide. The engine's own toolbar has what is done to their text and to a shape's fill and outline.
			const some = (one: DeckDocument): boolean => one.selection().shapes.length > 0;
			const several = (one: DeckDocument): boolean => one.selection().shapes.length >= 2;
			const three = (one: DeckDocument): boolean => one.selection().shapes.length >= 3;
			const objects = this.addFoldedRow('对象');
			this.addButton(objects, { label: '复制', title: '复制所选对象，副本放在右下方（⌘D / Ctrl+D）', run: async (one) => { await one.duplicateShapes(); }, enabled: some });
			this.addButton(objects, { label: '删除', title: '删除所选对象，连同只有它们用到的图片和图表数据（Delete）', run: async (one) => { await one.remove(); }, enabled: some });
			this.addButton(objects, { label: '文字…', title: '修改所选对象的文字：一行一段，保留原来的字号、颜色和对齐；双击对象可以直接在画布上输入', run: (one) => this.askText(one), enabled: some });
			for (const [label, direction, name] of [['◀', 'left', '左'], ['▶', 'right', '右'], ['▲', 'up', '上'], ['▼', 'down', '下']] as const) {
				this.addButton(objects, { label, title: `向${name}微移一格（方向键；按住 Shift 移得更细）`, run: (one) => one.nudge(direction, false), enabled: some });
			}
			this.addButton(objects, { label: '加选', title: ADD_TITLE, run: (one) => one.setAdditive(!one.additive), pressed: (one) => one.additive });
			const lining = this.addFoldedRow('对齐');
			for (const [label, where, name] of [['左对齐', 'left', '左边'], ['水平居中', 'hcenter', '竖直中线'], ['右对齐', 'right', '右边'], ['顶端对齐', 'top', '顶边'], ['垂直居中', 'vcenter', '水平中线'], ['底端对齐', 'bottom', '底边']] as const) {
				this.addButton(lining, { label, title: `所选对象互相对齐到${name}；只选一个时对齐到幻灯片的${name}`, run: (one) => one.align(where), enabled: some });
			}
			this.addButton(lining, { label: '横向分布', title: '把三个以上的所选对象从左到右均匀排开', run: (one) => one.distribute('horizontal'), enabled: three });
			this.addButton(lining, { label: '纵向分布', title: '把三个以上的所选对象从上到下均匀排开', run: (one) => one.distribute('vertical'), enabled: three });
			const grouping = this.addFoldedRow('组合');
			this.addButton(grouping, { label: '组合', title: '把两个以上的所选对象合成一组，一起移动和缩放（⌘G / Ctrl+G）', run: (one) => one.group(), enabled: several });
			this.addButton(grouping, { label: '取消组合', title: '把所选的组拆开，各对象留在原来的位置（⇧⌘G）', run: (one) => one.ungroup(), enabled: some });
			this.addButton(grouping, { label: '左转 90°', title: '把所选对象向左转四分之一圈', run: (one) => one.rotate('left'), enabled: some });
			this.addButton(grouping, { label: '右转 90°', title: '把所选对象向右转四分之一圈', run: (one) => one.rotate('right'), enabled: some });
			this.addButton(grouping, { label: '其他…', title: MORE_TITLE, run: (one) => this.askMore(one), enabled: some });
		}
		if (!deck.readOnly) {
			// The engine's own history ends at the reopening a change in the file needs: these go on across it.
			const history = this.addFoldedRow('历史');
			this.addButton(history, { label: '撤销', title: '撤销上一步：最后一次输入，或上一项幻灯片操作', run: async (one) => { await one.undo(); }, enabled: (one) => one.canUndo() });
			this.addButton(history, { label: '重做', title: '重做一步', run: async (one) => { await one.redo(); }, enabled: (one) => one.canRedo() });
		}
		if (!deck.readOnly) {
			const notes = this.addFoldedRow('备注');
			this.addButton(notes, { label: '备注…', title: '修改当前幻灯片的演讲者备注', run: (one) => this.askNotes(one) });
			// What the slide takes from its layout, its master and the theme — and what it sets itself.
			const masters = this.addFoldedRow('母版');
			this.addButton(masters, { label: '母版与布局…', title: '查看这一页所用的布局、母版和主题；改母版的背景、标题和正文的样式与占位符位置，插入每页都显示的图标，切换布局，重置本页的覆盖', run: (one) => showMastersPanel(this.options.host, { deck: one, pickFile: this.options.pickFile }) });
			// What moves on the slide, and how it changes to the next.
			const motion = this.addFoldedRow('动画');
			this.addButton(motion, { label: '动画与切换…', title: '查看和修改这一页的动画：哪个对象、什么效果、怎么开始、延迟、时长和顺序，可以预览；设置换到下一页的切换效果', run: (one) => showMotionPanel(this.options.host, { deck: one }) });
			// What moves the objects taken away goes with them: it is listed before anything is done.
			deck.setRemovalAsker(async (shapes, effects) => {
				const lines = effects.map((one) => `「${shapes.find((each) => each.sourceId === one.target)?.name || '对象'}」的${effectName(one.name)}`);
				return confirmDialog(host, {
					title: `删除${shapes.length > 1 ? `${shapes.length} 个对象` : `「${shapes[0]?.name || '对象'}」`}？`,
					message: `它们的 ${effects.length} 个动画会一并删除：\n${lines.join('\n')}\n这一步可以撤销。`,
					okLabel: '连同动画一起删除',
					danger: true,
				});
			});
		}
		const show = this.addFoldedRow('放映');
		this.addButton(show, { label: '从头放映', title: '从第一页开始放映；隐藏的幻灯片不放映', run: (one) => this.show.start(1, true) });
		this.statusEl = element(doc, 'span', { cls: 'anyview-word-status', attr: { 'aria-live': 'polite' }, parent: head });
		this.waitEl = element(doc, 'div', { cls: 'anyview-word-wait anyview-hidden', attr: { 'aria-hidden': 'true' }, parent: editor });
		// What stands behind the phone's one button comes after the rows that stay.
		this.el.appendChild(this.more);
		// The show, when one is begun: the deck is kept as it was for when it ends, and the controls are brought up to date then.
		this.show = new DeckShow({ host, deck, after: () => this.refresh() });
		deck.setReporter((message) => {
			// What the deck says it did stays until the user is on another slide; "正在…" gives way to where they are.
			if (message === '' || message.startsWith('正在')) this.report(message);
			else this.say(message);
		});
		deck.view.watch = () => {
			this.dirty = true;
			this.refresh();
		};
		this.timer = window.setInterval(() => this.refresh(), 400);
	}

	private fold(folded: boolean): void {
		const { host } = this.options;
		host.classList.toggle('anyview-pptx-open', !folded);
		this.toggle?.setAttribute('aria-expanded', String(!folded));
		if (this.toggle) setText(this.toggle, folded ? '更多…' : '收起');
	}

	private addRow(name?: string): HTMLElement {
		return element(this.el.ownerDocument, 'div', { cls: 'anyview-word-row', attr: { role: 'group', ...(name ? { 'aria-label': name } : {}) }, parent: this.el });
	}

	/** A row among those a phone keeps behind its one button. */
	private addFoldedRow(name?: string): HTMLElement {
		return element(this.el.ownerDocument, 'div', { cls: 'anyview-word-row', attr: { role: 'group', ...(name ? { 'aria-label': name } : {}) }, parent: this.more });
	}

	private addButton(row: HTMLElement, item: DeckItem): void {
		const button = element(row.ownerDocument, 'button', { cls: 'anyview-word-button', text: item.label, attr: { type: 'button', title: item.title }, parent: row });
		button.addEventListener('click', () => void this.safe(item.run));
		this.buttons.push({ button, item });
	}

	/** What the deck is doing, or nothing; the editor is closed to input while it does. */
	report(message: string, tone: 'info' | 'warning' | 'error' = 'info'): void {
		// An error is kept as what a control said of its work; the hint shown at each refresh does not replace it.
		if (tone === 'error') this.said = message;
		else if (message !== '') this.said = '';
		setText(this.statusEl, message);
		this.statusEl.setAttribute('data-tone', tone);
		this.waitEl.classList.toggle('anyview-hidden', !this.options.deck.busy);
	}

	/** Says what became of an operation, in the status line. */
	say(message: string, tone: 'info' | 'warning' | 'error' = 'info'): void {
		this.report(message, tone);
		this.said = message;
	}

	/** Runs a control; what goes wrong is said, not thrown. */
	async safe(action: (deck: DeckDocument) => void | Promise<void>): Promise<void> {
		try {
			await action(this.options.deck);
			if (!this.options.deck.busy && !this.said) this.report('');
			await this.read();
			this.refresh();
		} catch (error) {
			if (isAppError(error) && error.code === 'cancelled') {
				this.report('');
				return;
			}
			this.report(isAppError(error) || error instanceof Error ? error.message : String(error), 'error');
		}
	}

	/** The slide the user is on, as the deck was last read; null while none is. */
	private current(): DeckSlide | null {
		const id = this.options.deck.current()?.id ?? null;
		return this.slides.find((one) => one.id === id) ?? null;
	}

	private async toggleHidden(deck: DeckDocument): Promise<void> {
		const one = this.current();
		if (one) await deck.setHidden(one.id, !one.hidden);
	}

	private async nudge(deck: DeckDocument, by: -1 | 1): Promise<void> {
		const one = this.current();
		if (one) await deck.move(one.id, one.number - 1 + by);
	}

	private async removeSlide(deck: DeckDocument): Promise<void> {
		const one = this.current();
		if (!one) return;
		const chosen = await askChoice(this.options.host, {
			title: `删除第 ${one.number} 页幻灯片？`,
			message: one.title ? `“${one.title}”` : '这一页',
			choices: [{ label: '删除', title: '删除这一页幻灯片', danger: true }, { label: '不删除' }],
		});
		if (chosen !== '删除') throw new AppError('cancelled', '已取消');
		await deck.delete(one.id);
	}

	private async askNotes(deck: DeckDocument): Promise<void> {
		const one = this.current();
		if (!one) return;
		const answer = await askDialog(this.options.host, {
			title: `第 ${one.number} 页的备注`,
			fields: [{ name: 'notes', label: '演讲者备注', type: 'textarea', value: one.notes, rows: 6, placeholder: '放映时只有演讲者看得到' }],
			okLabel: '应用',
		});
		if (answer === null) throw new AppError('cancelled', '已取消');
		await deck.setNotes(one.id, String(answer.notes ?? ''));
	}

	/** The objects chosen, as the deck holds them; refuses when there are none. */
	private async chosen(deck: DeckDocument): Promise<DeckShape[]> {
		const ids = deck.selection().shapes;
		const found = (await deck.shapes()).filter((one) => ids.includes(one.id));
		if (found.length === 0) throw new AppError('unsupported', '先选择一个对象');
		return found;
	}

	/** Asks what an object should say, a line for each paragraph, and writes it over what it says — a sure way in for Chinese, beside typing on the canvas. */
	private async askText(deck: DeckDocument): Promise<void> {
		// The text is changed of the object chosen last, the one the editor shows as chosen.
		const one = (await this.chosen(deck)).at(-1);
		if (!one) throw new AppError('unsupported', '先选择一个对象');
		if (one.stories.length === 0) throw new AppError('unsupported', `「${one.name || '这个对象'}」没有可以写文字的地方`);
		const answer = await askDialog(this.options.host, {
			title: `「${one.name || '对象'}」的文字`,
			fields: [{ name: 'text', label: '一行一段', type: 'textarea', value: one.text, rows: 6, placeholder: '在这里输入中文' }],
			okLabel: '应用',
		});
		if (answer === null) throw new AppError('cancelled', '已取消');
		await deck.setText(one.id, String(answer.text ?? '').replaceAll('\r\n', '\n').split('\n'));
	}

	/** The other operations on objects, each offered for the kind of object it is made for. */
	private async askMore(deck: DeckDocument): Promise<void> {
		const picked = await this.chosen(deck);
		const only = picked.length === 1 ? (picked[0] ?? null) : null;
		const says = picked.some((one) => one.stories.length > 0);
		const choices = [
			{ label: '置于顶层', title: '把所选对象移到所有对象的最上面' },
			{ label: '上移一层', title: '把所选对象向上移一层' },
			{ label: '下移一层', title: '把所选对象向下移一层' },
			{ label: '置于底层', title: '把所选对象移到所有对象的最下面' },
			...(says ? [{ label: '项目符号…', title: '给所选文字设置或去掉项目符号' }, { label: '行距…', title: '设置所选文字的行距' }] : []),
			{ label: '透明度…', title: '设置所选对象填充的透明程度' },
			...(only?.kind === 'picture' ? [{ label: '裁剪…', title: '从四边裁掉图片的一部分；图片的位置和大小不变' }, { label: '替换图片…', title: '换一张图片放在这里；位置和大小不变' }] : []),
			...(only?.kind === 'table'
				? [
					{ label: '合并单元格…', title: '把表格里的一块单元格合并成一个' },
					{ label: '表格样式…', title: '给表格换一种样式' },
					{ label: '插入行…', title: '在表格的某一行前面或后面加一行' },
					{ label: '删除行…', title: '删掉表格的某一行' },
					{ label: '插入列…', title: '在表格的某一列左边或右边加一列' },
					{ label: '删除列…', title: '删掉表格的某一列' },
				]
				: []),
			{ label: '全选', title: '选中这一页上的所有对象（⌘A / Ctrl+A）' },
		];
		const chosen = await askChoice(this.options.host, { title: picked.length > 1 ? `${picked.length} 个对象` : `「${only?.name || '对象'}」`, message: '要做什么？', choices });
		if (chosen === null) throw new AppError('cancelled', '已取消');
		const acts: Record<string, () => Promise<unknown>> = {
			'置于顶层': () => deck.order('front'),
			'上移一层': () => deck.order('forward'),
			'下移一层': () => deck.order('backward'),
			'置于底层': () => deck.order('back'),
			'项目符号…': () => this.askBullet(deck),
			'行距…': () => this.askSpacing(deck),
			'透明度…': () => this.askAlpha(deck),
			'裁剪…': () => this.askCrop(deck),
			'替换图片…': () => this.replacePicture(deck),
			'合并单元格…': () => this.askMerge(deck),
			'表格样式…': () => this.askTableStyle(deck),
			'插入行…': () => this.askTableLines(deck, 'row', 'insert'),
			'删除行…': () => this.askTableLines(deck, 'row', 'delete'),
			'插入列…': () => this.askTableLines(deck, 'column', 'insert'),
			'删除列…': () => this.askTableLines(deck, 'column', 'delete'),
			'全选': async () => deck.choose((await deck.shapes()).map((one) => one.id)),
		};
		const act = acts[chosen];
		if (act) await act();
	}

	/** Asks which row or column of the table chosen is meant, and adds one beside it or takes it away. */
	private async askTableLines(deck: DeckDocument, kind: 'row' | 'column', doing: 'insert' | 'delete'): Promise<void> {
		const line = kind === 'row' ? '行' : '列';
		const inserting = doing === 'insert';
		const answer = await askDialog(this.options.host, {
			title: `${inserting ? '插入' : '删除'}${line}`,
			message: `${line}从${kind === 'row' ? '上往下' : '左往右'}数，从 1 开始。`,
			fields: [
				{ name: 'at', label: `第几${line}`, type: 'number', min: 1, step: 1, value: 1 },
				...(inserting ? [{ name: 'side', label: '加在它的', type: 'select' as const, value: 'after', options: [{ label: '后面', value: 'after' }, { label: '前面', value: 'before' }] }] : []),
			],
			okLabel: inserting ? '插入' : '删除',
			...(inserting ? {} : { danger: true }),
		});
		if (answer === null) throw new AppError('cancelled', '已取消');
		const at = Number(String(answer.at ?? '1')) || 1;
		const side = answer.side === 'before' ? 'before' : 'after';
		if (kind === 'row') {
			if (inserting) await deck.insertTableRow(at, side);
			else await deck.deleteTableRow(at);
		} else if (inserting) await deck.insertTableColumn(at, side);
		else await deck.deleteTableColumn(at);
	}

	private async askBullet(deck: DeckDocument): Promise<void> {
		const kinds: Record<string, Bullet> = { '圆点 •': 'dot', '破折号 –': 'dash', '编号 1.': 'number', '无': 'none' };
		const chosen = await askChoice(this.options.host, { title: '项目符号', message: '所选文字的每一段前面加什么？', choices: [{ label: '圆点 •' }, { label: '破折号 –' }, { label: '编号 1.' }, { label: '无', title: '去掉项目符号' }] });
		if (chosen === null || !(chosen in kinds)) throw new AppError('cancelled', '已取消');
		await deck.setBullet(kinds[chosen] ?? 'none');
	}

	private async askSpacing(deck: DeckDocument): Promise<void> {
		const answer = await askDialog(this.options.host, {
			title: '行距',
			fields: [{ name: 'lines', label: '行距，按一行的百分比；留空恢复默认', type: 'number', min: 50, max: 300, step: 10 }],
			okLabel: '应用',
		});
		if (answer === null) throw new AppError('cancelled', '已取消');
		const written = String(answer.lines ?? '').trim();
		await deck.setSpacing(written === '' ? null : Number(written));
	}

	private async askAlpha(deck: DeckDocument): Promise<void> {
		const answer = await askDialog(this.options.host, {
			title: '透明度',
			fields: [{ name: 'alpha', label: '透明度（%）：0 不透明，100 完全透明；留空去掉这项设置', type: 'number', min: 0, max: 100, step: 5 }],
			okLabel: '应用',
		});
		if (answer === null) throw new AppError('cancelled', '已取消');
		const written = String(answer.alpha ?? '').trim();
		await deck.setAlpha(written === '' ? null : 100 - Number(written));
	}

	private async askCrop(deck: DeckDocument): Promise<void> {
		const side = (name: string, label: string) => ({ name, label, type: 'number' as const, min: 0, max: 60, step: 1 });
		const answer = await askDialog(this.options.host, {
			title: '裁剪图片',
			message: '从每一边裁掉图片的百分之几；图片在幻灯片上的位置和大小不变。',
			fields: [side('left', '左边（%）'), side('top', '上边（%）'), side('right', '右边（%）'), side('bottom', '下边（%）')],
			okLabel: '裁剪',
		});
		if (answer === null) throw new AppError('cancelled', '已取消');
		const of = (name: string): number => Math.max(0, Math.min(60, Number(String(answer[name] ?? '0')) || 0));
		const crop: Crop = { left: of('left'), top: of('top'), right: of('right'), bottom: of('bottom') };
		await deck.crop(crop);
	}

	private async replacePicture(deck: DeckDocument): Promise<void> {
		const pick = this.options.pickFile;
		if (!pick) throw new AppError('unsupported', '这里不能选择库里的文件');
		const file = await pick({ extensions: ['png', 'jpg', 'jpeg', 'gif', 'bmp', 'webp'], title: '选择放在这里的图片' });
		if (!file) throw new AppError('cancelled', '已取消');
		const extension = file.path.split('.').pop()?.toLowerCase() ?? '';
		const types: Record<string, string> = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', webp: 'image/webp' };
		const contentType = types[extension];
		if (!contentType) throw new AppError('unsupported', `不认识这种图片：${file.path}`);
		await deck.replacePicture(file.bytes, contentType);
	}

	private async askMerge(deck: DeckDocument): Promise<void> {
		const count = (name: string, label: string) => ({ name, label, type: 'number' as const, min: 1, step: 1 });
		const answer = await askDialog(this.options.host, {
			title: '合并单元格',
			message: '从哪一格合并到哪一格；行从上往下数，列从左往右数，都从 1 开始。各格里的文字都会保留在合并后的格子里。',
			fields: [count('firstRow', '起始行'), count('firstColumn', '起始列'), count('lastRow', '结束行'), count('lastColumn', '结束列')],
			okLabel: '合并',
		});
		if (answer === null) throw new AppError('cancelled', '已取消');
		const of = (name: string): number => Math.max(0, (Number(String(answer[name] ?? '1')) || 1) - 1);
		const first: Cell = { row: of('firstRow'), column: of('firstColumn') };
		const last: Cell = { row: of('lastRow'), column: of('lastColumn') };
		await deck.mergeCells(first, last);
	}

	private async askTableStyle(deck: DeckDocument): Promise<void> {
		const styles: Record<string, TableStyle> = { '无样式': 'none', '普通样式': 'plain', '带状样式': 'banded', '深色样式': 'dark' };
		const chosen = await askChoice(this.options.host, { title: '表格样式', choices: [{ label: '无样式' }, { label: '普通样式' }, { label: '带状样式' }, { label: '深色样式' }] });
		if (chosen === null || !(chosen in styles)) throw new AppError('cancelled', '已取消');
		await deck.setTableStyle(styles[chosen] ?? 'none');
	}

	/** The editor's shaded tree; null until the editor is shown. */
	private root(): ShadowRoot | null {
		return this.options.host.querySelector('.anyview-office-shadow-host')?.shadowRoot ?? null;
	}

	/** Whether the user is typing on a slide or in its notes: a read of the deck would end that. */
	private typing(): boolean {
		const deck = this.options.deck;
		if (deck.view.snapshot?.focused) return true;
		const active = this.root()?.activeElement;
		return active?.tagName === 'TEXTAREA';
	}

	/** Reads the slides from the deck and brings the list and the strip up to date; not while the user is typing, which a read would end. */
	async read(): Promise<void> {
		const deck = this.options.deck;
		if (this.reading || !deck.engineReady) return;
		if (this.typing()) {
			this.dirty = true;
			return;
		}
		this.dirty = false;
		this.reading = true;
		try {
			this.slides = await deck.read();
			this.readAt = Date.now();
			this.drawList();
			this.decorate();
		} catch {
			// Between a deck going and the next one showing there is nothing to read yet.
			this.dirty = true;
		} finally {
			this.reading = false;
		}
	}

	refresh(): void {
		const deck = this.options.deck;
		if (this.disposed || !deck.engineReady) return;
		// While a change is under way the deck is between two openings; the slides are read once it is over.
		if (!deck.busy && (this.dirty || Date.now() - this.readAt > READ_EVERY)) void this.read();
		try {
			this.enable(deck.busy || this.show.on);
			const one = this.current();
			const hide = this.buttons.find((each) => each.item.title === HIDE_TITLE);
			if (hide && hide.button.textContent !== (one?.hidden ? '取消隐藏' : '隐藏')) setText(hide.button, one?.hidden ? '取消隐藏' : '隐藏');
			const current = deck.current();
			if (current && this.slideEl.value !== String(current.number)) this.slideEl.value = String(current.number);
			// What was said of an operation is about the slide it was done to: once the user is on another slide, it is not said any more. A slide
			// the operation itself moved the user from — a slide taken away — is not the user going elsewhere.
			const where = String(current?.number ?? 0);
			if (where !== this.where) {
				if (!this.wasBusy) this.said = '';
				this.where = where;
			}
			// The moment a change begins is not the moment to say it is at work: one that is over before the next refresh says nothing of it.
			if (!deck.busy || this.wasBusy) this.hint();
			this.wasBusy = deck.busy;
		} catch {
			// Between a deck going and the next one showing there is nothing to read yet.
		}
	}

	/** Says, while nothing else is said, where the user is, and whether the slide is hidden. */
	private hint(): void {
		if (this.said) return;
		const one = this.current();
		this.report(one ? `第 ${one.number} / ${this.slides.length} 页${one.title ? `：${one.title}` : ''}${one.hidden ? '（已隐藏，放映时跳过）' : ''}` : '');
	}

	private enable(off: boolean): void {
		for (const { button, item } of this.buttons) {
			button.disabled = off || (item.enabled ? !item.enabled(this.options.deck) : false);
			if (item.pressed) button.setAttribute('aria-pressed', item.pressed(this.options.deck) ? 'true' : 'false');
		}
	}

	/** The list of slides beside the tools: where the user is, and a way to another slide. */
	private drawList(): void {
		const doc = this.el.ownerDocument;
		const names = this.slides.map((one) => `${one.number}${one.title ? `：${one.title}` : ''}${one.hidden ? '（已隐藏）' : ''}`);
		const key = names.join('\n');
		if (key === this.listed) return;
		this.listed = key;
		while (this.slideEl.firstChild) this.slideEl.removeChild(this.slideEl.firstChild);
		for (const [at, name] of names.entries()) element(doc, 'option', { text: name, attr: { value: String(at + 1) }, parent: this.slideEl });
	}

	/** Watches the strip of the editor: each slide's button is made to take a drag and to say when it is hidden. */
	private decorate(): void {
		const strip = this.root()?.querySelector<HTMLElement>('aside');
		if (!strip) return;
		this.observer ??= new MutationObserver(() => this.decorate());
		this.observer.observe(strip, { childList: true });
		const buttons = Array.from(strip.children).filter((one): one is HTMLElement => one.tagName === 'BUTTON');
		for (const [at, button] of buttons.entries()) {
			const one = this.slides[at];
			if (!one) continue;
			button.setAttribute('data-anyview-slide', one.id);
			button.setAttribute('data-hidden', String(one.hidden));
			button.setAttribute('aria-label', `第 ${one.number} 页${one.title ? `：${one.title}` : ''}${one.hidden ? '（已隐藏）' : ''}`);
			const mark = button.querySelector<HTMLElement>('.anyview-pptx-mark');
			if (one.hidden && !mark) button.querySelector('span:last-child')?.appendChild(element(button.ownerDocument, 'span', { cls: 'anyview-pptx-mark', text: '已隐藏', attr: { 'aria-hidden': 'true' } }));
			else if (!one.hidden && mark) mark.remove();
			if (!this.options.deck.readOnly && button.getAttribute('data-anyview-bound') !== 'true') {
				button.setAttribute('data-anyview-bound', 'true');
				button.setAttribute('draggable', 'true');
				this.droppable(button);
			}
		}
	}

	/** Lets a slide of the strip be dragged, and let go on another: before it by its top half, or on a phone by its left half, after it by the other. */
	private droppable(button: HTMLElement): void {
		button.addEventListener('dragstart', (event) => {
			this.drag = button.getAttribute('data-anyview-slide');
			this.dragAt = Date.now();
			button.setAttribute('data-dragging', 'true');
			if (event.dataTransfer) {
				event.dataTransfer.effectAllowed = 'move';
				event.dataTransfer.setData('text/plain', this.drag ?? '');
			}
		});
		button.addEventListener('dragend', () => {
			button.removeAttribute('data-dragging');
			this.drag = null;
			for (const one of Array.from(this.root()?.querySelectorAll('aside [data-drop]') ?? [])) one.removeAttribute('data-drop');
		});
		button.addEventListener('dragover', (event) => {
			if (this.done()) return;
			event.preventDefault();
			if (event.dataTransfer) event.dataTransfer.dropEffect = 'move';
			button.setAttribute('data-drop', this.before(button, event) ? 'before' : 'after');
		});
		button.addEventListener('dragleave', () => button.removeAttribute('data-drop'));
		button.addEventListener('drop', (event) => {
			event.preventDefault();
			button.removeAttribute('data-drop');
			// The slide is the one this drag holds. Where that is no longer remembered — the drag was taken as ended before it let go — it is
			// the one the drag itself carried: the slide's number.
			const carried = event.dataTransfer?.getData('text/plain') ?? '';
			const mine = this.drag ?? this.slides.find((one) => String(one.number) === carried)?.id ?? null;
			this.drag = null;
			const target = this.slides.find((one) => one.id === button.getAttribute('data-anyview-slide'));
			if (mine === null || !target) return;
			void this.safe((deck) => deck.move(mine, target.number - 1 + (this.before(button, event) ? 0 : 1)));
		});
	}

	/** Whether a let-go on a button of the strip is before its slide: by its top half where the strip stands, by its left half where it lies. */
	private before(button: HTMLElement, event: DragEvent): boolean {
		const strip = this.root()?.querySelector<HTMLElement>('aside');
		const box = button.getBoundingClientRect();
		const lying = strip !== null && strip !== undefined && strip.scrollWidth > strip.clientWidth + 1;
		return lying ? event.clientX < box.left + box.width / 2 : event.clientY < box.top + box.height / 2;
	}

	/** Whether a drag has gone on too long without being heard of: one out of the window may never say it ended. */
	private done(): boolean {
		if (this.drag !== null && Date.now() - this.dragAt > DRAG_PATIENCE) this.drag = null;
		return this.drag === null;
	}

	dispose(): void {
		this.disposed = true;
		window.clearInterval(this.timer);
		this.options.deck.setRemovalAsker(null);
		this.observer?.disconnect();
		this.observer = null;
		this.show.dispose();
	}
}
