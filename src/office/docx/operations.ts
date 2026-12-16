/**
 * The controls of a Word document that work on the package: one group for
 * each kind of change the engine has no command for. They are put on the
 * document's toolbar by the host that shows the document.
 */
import type { DocxParagraphList, DocxSelectionInfo } from '@betteroffice/docx-react';
import { AppError } from '../../core/contracts';
import type { Context } from '../../core/contracts';
import { askChoice, askDialog, type DialogChoiceEntry } from '../../core/dialog';
import type { Operation, WordDocument } from './word';
import type { PackageView } from './word';
import type { WordTools } from './toolbar';
import { listIsNumbered, paragraphsUnder, renumber, setIndent, type ParagraphAt } from './paragraphs';
import { NS, childIn, type DocxPackage, type XmlElement, type XmlDocument } from './package';
import { marginsOf, paperOf, sectionIndex, sectionsOf, sectionOf, setMargins, setPaper } from './sections';
import { appendField, evenPagesDifferent, fieldsIn, linkStory, setEvenPagesDifferent, setFirstStoryDifferent, setStoryText, storiesOf, storyStanding, storyTexts, storyToChange, type StoryAt, type StoryKind, type StoryStanding, type StoryType } from './stories';
import { cellOfElement, columnWidthOf, deleteColumn, deleteRow, gridOf, insertColumn, insertRow, mergeCells, mergeStart, rowHeightOf, setColumnWidth, setRowHeight, setVerticalAlign, spanOfCell, splitCells, type CellAt } from './tables';
import { imageFormat, insertPicture, picturesIn, proportionate, removePicture, replacePicture, resizePicture, type Picture } from './images';
import { chartsIn, createChart, readChart, removeChart, writeChart, type ChartRef } from './charts';
import { draftOf, newDraft, showChartPanel } from './chart-panel';
import { objectIndex } from './objects';
import { addReviewControls } from './review';

export type WordOperationContext = {
	word: WordDocument;
	tools: WordTools;
	ctx: Context;
};

/** A centimetre in twips, the unit a Word indent and a table's sizes are written in, and in the document's own unit. */
const CM_TO_TWIPS = 1440 / 2.54;
const CM_TO_EMU = 914400 / 2.54;

/** The paragraph of the package the editor names; refuses when the editor's paragraph is not in it. */
function paragraphAt(view: PackageView, paraId: string): ParagraphAt {
	const at = view.paragraph(paraId);
	if (!at) throw new AppError('unsupported', '文档里找不到光标所在的段落；请把光标移到正文里再试');
	return at;
}

/** Where the caret is, with the paragraph it is in; refuses when it is in no paragraph of the document. */
async function caretIn(word: WordDocument): Promise<DocxSelectionInfo & { paraId: string }> {
	const info = await word.caret();
	if (!info?.paraId) throw new AppError('unsupported', '请先把光标放到段落里');
	return { ...info, paraId: info.paraId };
}

/** How the paragraph the caret is in is listed, as the editor reports it. */
async function listAt(word: WordDocument, paraId: string): Promise<DocxParagraphList | null> {
	const read = await word.engine.readParagraphs({ story: 'body', paraIds: [paraId], view: 'accepted' });
	return read.ok ? (read.paragraphs[0]?.list ?? null) : null;
}

/** What the engine's command store answers, read structurally so that every command is asked the same way. */
type CommandStore = { execute(id: string, args: unknown): Promise<unknown>; getState(id: string, args?: unknown): { enabled: boolean } };

/** What the engine answers of a command it ran. */
type EngineAnswer = { ok: boolean; failure?: { message?: string } } | undefined;

/** Runs one of the engine's commands; refuses with the engine's reason when it did not do it. */
async function engineCommand(word: WordDocument, id: string, args: unknown): Promise<void> {
	const commands: CommandStore = word.engine.commands;
	const run: () => Promise<unknown> = commands.execute.bind(commands, id, args);
	const result = (await run()) as EngineAnswer;
	if (result && result.ok === false) throw new AppError('unsupported', result.failure?.message ?? '编辑器没有完成这项操作');
}

/** Whether the engine lets a command run now, by the caret it has; false while the document is busy or has no engine yet. */
function engineAllows(word: WordDocument, id: string): boolean {
	if (word.busy || !word.engineReady) return false;
	try {
		const commands: CommandStore = word.engine.commands;
		return commands.getState(id).enabled;
	} catch {
		return false;
	}
}

/** Asks for a length in centimetres; null when nothing was answered. */
async function askCentimetres(word: WordDocument, title: string, fallback: number): Promise<number | null> {
	const answer = await askDialog(word.host, {
		title,
		fields: [{ name: 'cm', label: '长度（厘米）', type: 'number', value: fallback, min: 0, max: 30, step: 0.01 }],
	});
	const value = Number(answer?.cm);
	return answer && Number.isFinite(value) && value >= 0 ? value : null;
}

/** A number an answer holds, when it is one; null when the answer was cancelled. */
function numberOf(answer: Record<string, string | boolean> | null, name: string, min: number, max: number, integer = false): number | null {
	if (!answer) return null;
	const value = Number(answer[name]);
	if (!Number.isFinite(value) || value < min || value > max || (integer && !Number.isInteger(value))) throw new AppError('unsupported', '请填一个不小于 ' + min + '、不大于 ' + max + (integer ? ' 的整数' : ' 的数'));
	return value;
}

/** Sets an indent on the paragraphs the selection covers. */
async function indentSelection(word: WordDocument, label: string, make: (twips: number) => Parameters<typeof setIndent>[2], centimetres = 0.75): Promise<void> {
	const info = await caretIn(word);
	let size = 0;
	if (centimetres > 0) {
		size = (await askCentimetres(word, label, centimetres)) ?? -1;
		if (size < 0) return;
	}
	await word.operate(label, (pkg, view) => {
		const at = paragraphAt(view, info.paraId);
		for (const element of paragraphsUnder(pkg, at.part, at.element, info.selectedText)) {
			setIndent(pkg, { part: at.part, element }, make(Math.round(size * CM_TO_TWIPS)));
		}
		return { label };
	});
}

/** A picture the user chose in the vault, as Word can show it; null when nothing was chosen. */
async function pickImage(ctx: Context, title: string): Promise<{ bytes: Uint8Array; name: string } | null> {
	if (!ctx.pickFile) throw new AppError('unsupported', '这里不能选择库里的文件；可以把图片粘贴进来');
	const picked = await ctx.pickFile({ extensions: ['png', 'jpg', 'jpeg', 'gif', 'bmp', 'webp'], title });
	if (!picked) return null;
	const name = picked.path.split('/').pop() ?? '图片';
	if (!imageFormat(picked.bytes)) throw new AppError('unsupported', name + ' 不是 Word 能显示的图片（支持 PNG、JPEG、GIF、BMP、WebP）');
	return { bytes: picked.bytes, name };
}

/** Where the caret is, with the paragraph it is in. */
type Caret = DocxSelectionInfo & { paraId: string };

/** The cell the caret's paragraph is in, as the package has it; refuses outside every table. */
function cellAt(pkg: DocxPackage, view: PackageView, info: Caret): CellAt {
	const at = cellOfElement(paragraphAt(view, info.paraId).element);
	if (!at) throw new AppError('unsupported', '光标不在表格的格子里');
	return at;
}

/** The picture of the caret's paragraph that the caret names; refuses when it names none. */
function pictureAt(pkg: DocxPackage, view: PackageView, info: Caret): { picture: Picture; part: string } {
	const at = paragraphAt(view, info.paraId);
	const pictures = picturesIn(pkg, at.part).filter((one) => one.paragraph === at.element);
	const index = objectIndex(info, pictures.length);
	const picture = index < 0 ? undefined : pictures[index];
	if (!picture) throw new AppError('unsupported', '请先点选一张图片');
	return { picture, part: at.part };
}

/** The chart of the caret's paragraph that the caret names; refuses when it names none. */
function chartAt(pkg: DocxPackage, view: PackageView, info: Caret): ChartRef {
	const at = paragraphAt(view, info.paraId);
	const charts = chartsIn(pkg, at.part).filter((one) => one.paragraph === at.element);
	const index = objectIndex(info, charts.length);
	const chart = index < 0 ? undefined : charts[index];
	if (!chart || !chart.chartPart) throw new AppError('unsupported', '光标所在的段落里没有可编辑的图表；请点一下图表');
	return chart;
}

/** The element next to another among its siblings, skipping what is not an element; null at the end. */
function siblingElement(element: XmlElement, direction: -1 | 1): XmlElement | null {
	const parent = element.parentNode;
	if (!parent) return null;
	const at = Array.from(parent.childNodes).indexOf(element);
	for (let index = at + direction; index >= 0 && index < parent.childNodes.length; index += direction) {
		const node = parent.childNodes.item(index);
		if (node && node.nodeType === 1) return node as XmlElement;
	}
	return null;
}

/** Moves a paragraph among the paragraphs next to it: before the one before it, or after the one after it. */
function moveParagraph(paragraph: XmlElement, direction: -1 | 1): void {
	const neighbour = siblingElement(paragraph, direction);
	if (!neighbour || neighbour.localName !== 'p') throw new AppError('unsupported', direction < 0 ? '这一段已经在最前面，不能再上移' : '这一段已经在最后面，不能再下移');
	neighbour.parentNode?.insertBefore(paragraph, direction < 0 ? neighbour : neighbour.nextSibling);
}

/** Puts a picture where the caret is: in its paragraph when that is empty, otherwise in a paragraph after it. */
async function putPicture(word: WordDocument, tools: WordTools, image: { bytes: Uint8Array; name: string }, label: string): Promise<void> {
	const info = await caretIn(word);
	let size = '';
	await word.operate(label, (pkg, view) => {
		const at = paragraphAt(view, info.paraId);
		const picture = insertPicture(pkg, { part: at.part, paragraph: at.element, bytes: image.bytes, name: image.name });
		size = Math.round((picture.widthEmu / CM_TO_EMU) * 10) / 10 + ' × ' + Math.round((picture.heightEmu / CM_TO_EMU) * 10) / 10;
		return { label };
	});
	tools.say('已' + label + '，显示为 ' + size + ' 厘米');
}

/** The id of the first paragraph of what holds paragraphs, or of a paragraph itself, as the editor will know it after the reload; undefined when it has none. */
function paragraphIn(holder: XmlElement | null | undefined): string | undefined {
	const paragraph = holder?.localName === 'p' ? holder : childIn(holder ?? null, NS.w, 'p');
	return paragraph?.getAttributeNS(NS.w14, 'paraId') ?? undefined;
}

/** The paragraph next to an element of the body: the one after it, or else the one before; undefined when neither is a paragraph. */
function nextParagraphTo(element: XmlElement): string | undefined {
	return paragraphIn([siblingElement(element, 1), siblingElement(element, -1)].find((one) => one?.localName === 'p'));
}

/** The lines of a border, as the engine names the actions that draw them. */
const BORDER_LINES: Record<string, string> = {
	all: 'borderAll',
	none: 'borderNone',
	outside: 'borderOutside',
	inside: 'borderInside',
	top: 'borderTop',
	bottom: 'borderBottom',
	left: 'borderLeft',
	right: 'borderRight',
};

/** The menu of what can be done to the table the caret is in. */
async function tableMenu(word: WordDocument): Promise<void> {
	const choice = await askChoice(word.host, {
		title: '表格操作',
		message: '对光标所在的格子进行操作。',
		choices: [
			{ label: '在上方插入一行', title: '新的一行与所在行的格子相同，都是空的' },
			{ label: '在下方插入一行' },
			{ label: '在左侧插入一列' },
			{ label: '在右侧插入一列' },
			{ label: '删除所在行', danger: true, title: '最后一行不能删除' },
			{ label: '删除所在列', danger: true, title: '删去最后一列时整个表格一起删除' },
			{ label: '向右合并', title: '与右边的格子合成一个' },
			{ label: '向左合并' },
			{ label: '向下合并', title: '与下边的格子合成一个，内容留在上面的格子里' },
			{ label: '向上合并' },
			{ label: '拆分格子…', title: '把跨了几列的格子拆回几个' },
			{ label: '取消合并', title: '合并的格子拆回合并前的样子' },
			{ label: '行高…' },
			{ label: '列宽…' },
			{ label: '文字靠上' },
			{ label: '文字垂直居中' },
			{ label: '文字靠下' },
			{ label: '底纹…' },
			{ label: '边框…' },
			{ label: '删除整个表格', danger: true },
		],
	});
	if (choice === null) return;
	const info = await caretIn(word);
	// A change to the cell the caret is in; the grid of its table is checked once the change is made. What the change returns is the paragraph the caret goes to when its own did not survive it.
	const cell =
		(change: (at: CellAt) => string | void): ((pkg: DocxPackage, view: PackageView) => Operation) =>
		(pkg, view) => {
			const follow = change(cellAt(pkg, view, info));
			return follow ? { label: choice, follow } : { label: choice };
		};
	switch (choice) {
		case '在上方插入一行':
			await word.operate(choice, cell((at) => insertRow(at, 'above')));
			return;
		case '在下方插入一行':
			await word.operate(choice, cell((at) => insertRow(at, 'below')));
			return;
		case '在左侧插入一列':
			await word.operate(choice, cell((at) => insertColumn(at, 'left')));
			return;
		case '在右侧插入一列':
			await word.operate(choice, cell((at) => insertColumn(at, 'right')));
			return;
		case '删除所在行':
			await word.operate(
				choice,
				cell((at) => {
					const column = at.grid.rows[at.row]?.findIndex((one) => one.cell === at.cell) ?? 0;
					deleteRow(at);
					// The caret goes to the cell that is now where its row was: the row below, or the last one.
					const row = gridOf(at.grid.table).rows[Math.min(at.row, at.grid.rows.length - 2)] ?? gridOf(at.grid.table).rows.at(-1);
					return paragraphIn(row?.[Math.min(column, (row?.length ?? 1) - 1)]?.cell);
				}),
			);
			return;
		case '删除所在列':
			await word.operate(
				choice,
				cell((at) => {
					const table = at.grid.table;
					const around = nextParagraphTo(table);
					deleteColumn(at);
					// The last column took the table with it: the caret goes to the paragraph next to where the table was.
					if (!table.parentNode) return around;
					const row = gridOf(table).rows[at.row];
					return paragraphIn(row?.[Math.min(at.place.start, (row?.length ?? 1) - 1)]?.cell);
				}),
			);
			return;
		case '向右合并':
			await word.operate(choice, cell((at) => paragraphIn(mergeCells(at, 'right').cell)));
			return;
		case '向左合并':
			await word.operate(choice, cell((at) => paragraphIn(mergeCells(at, 'left').cell)));
			return;
		case '向下合并':
			await word.operate(choice, cell((at) => paragraphIn(mergeCells(at, 'below').cell)));
			return;
		case '向上合并':
			await word.operate(choice, cell((at) => paragraphIn(mergeCells(at, 'above').cell)));
			return;
		case '取消合并':
			await word.operate(choice, cell((at) => {
				const start = mergeStart(at);
				if (!start.merged && spanOfCell(start) <= 1) throw new AppError('unsupported', '这个格子没有合并');
				if (start.merged) splitCells(start, { rows: true });
				const again = cellOfElement(start.cell);
				if (again && spanOfCell(again) > 1) splitCells(again, { columns: spanOfCell(again) });
			}));
			return;
		case '删除整个表格':
			await word.operate(
				choice,
				cell((at) => {
					const around = nextParagraphTo(at.grid.table);
					at.grid.table.parentNode?.removeChild(at.grid.table);
					return around;
				}),
			);
			return;
		case '文字靠上':
			await word.operate(choice, cell((at) => setVerticalAlign(at, 'top')));
			return;
		case '文字垂直居中':
			await word.operate(choice, cell((at) => setVerticalAlign(at, 'center')));
			return;
		case '文字靠下':
			await word.operate(choice, cell((at) => setVerticalAlign(at, 'bottom')));
			return;
		default:
			break;
	}
	// What asks for a number is offered what the cell is now.
	const now = await word.read((pkg, view) => cellAt(pkg, view, info));
	if (choice === '拆分格子…') {
		const span = spanOfCell(mergeStart(now));
		const merged = mergeStart(now).merged !== null;
		if (span <= 1 && !merged) throw new AppError('unsupported', '这个格子没有合并，无需拆分');
		const answer = await askDialog(word.host, {
			title: '拆分格子',
			message: merged ? '纵向合并的格子拆回每行一格' : '格子里的内容留在左边第一格，其余格子是空的',
			fields: [{ name: 'columns', label: '横向拆成几格', type: 'number', value: Math.max(2, span), min: 2, max: Math.max(2, span), step: 1 }],
		});
		const columns = numberOf(answer, 'columns', 2, Math.max(2, span), true);
		if (columns === null) return;
		await word.operate(choice, cell((at) => splitCells(at, { columns, rows: mergeStart(at).merged !== null })));
		return;
	}
	if (choice === '行高…') {
		const height = rowHeightOf(now);
		const answer = await askDialog(word.host, {
			title: '行高',
			fields: [
				{ name: 'cm', label: '高度（厘米）', type: 'number', value: height ? Math.round((height.twips / CM_TO_TWIPS) * 100) / 100 : 1, min: 0.1, max: 100, step: 0.01 },
				{ name: 'rule', label: '按这个高度', type: 'select', value: height?.rule ?? 'atLeast', options: [{ value: 'atLeast', label: '至少' }, { value: 'exact', label: '固定' }] },
			],
		});
		const cm = numberOf(answer, 'cm', 0.1, 100);
		if (cm === null) return;
		await word.operate(choice, cell((at) => setRowHeight(at, Math.round(cm * CM_TO_TWIPS), answer?.rule === 'exact' ? 'exact' : 'atLeast')));
		return;
	}
	if (choice === '列宽…') {
		const width = columnWidthOf(now);
		const cm = await askCentimetres(word, '列宽', width ? Math.round((width / CM_TO_TWIPS) * 100) / 100 : 3);
		if (cm === null) return;
		if (cm <= 0) throw new AppError('unsupported', '列宽须大于 0');
		await word.operate(choice, cell((at) => setColumnWidth(at, Math.round(cm * CM_TO_TWIPS))));
		return;
	}
	if (choice === '底纹…') {
		const answer = await askDialog(word.host, {
			title: '格子底纹',
			fields: [
				{ name: 'color', label: '颜色', type: 'color', value: '#ffd54a' },
				{ name: 'none', label: '去掉底纹', type: 'checkbox' },
			],
		});
		if (!answer) return;
		await engineCommand(word, 'tableAction', { type: 'cellFillColor', color: answer.none ? null : String(answer.color).slice(1) });
		return;
	}
	if (choice === '边框…') {
		const answer = await askDialog(word.host, {
			title: '格子边框',
			fields: [
				{
					name: 'lines',
					label: '哪些线',
					type: 'select',
					value: 'all',
					options: [
						{ value: 'all', label: '全部框线' },
						{ value: 'outside', label: '外框线' },
						{ value: 'inside', label: '内框线' },
						{ value: 'top', label: '上框线' },
						{ value: 'bottom', label: '下框线' },
						{ value: 'left', label: '左框线' },
						{ value: 'right', label: '右框线' },
						{ value: 'none', label: '无框线' },
					],
				},
				{ name: 'width', label: '线宽（磅）', type: 'number', value: 0.5, min: 0.25, max: 6, step: 0.25 },
				{ name: 'color', label: '颜色', type: 'color', value: '#000000' },
			],
		});
		const width = numberOf(answer, 'width', 0.25, 6);
		if (!answer || width === null) return;
		const lines = BORDER_LINES[String(answer.lines)] ?? BORDER_LINES.all!;
		// The engine sets the colour and the width of its own borders, then draws the lines asked for, or takes them all away.
		await engineCommand(word, 'tableAction', { type: 'borderColor', color: String(answer.color).slice(1) });
		await engineCommand(word, 'tableAction', { type: 'borderWidth', size: Math.round(width * 8) });
		await engineCommand(word, 'tableAction', lines);
		return;
	}
}

/** How a picture sits among the text, as the engine's command does it. */
const WRAPS: ReadonlyArray<[string, string]> = [
	['嵌入型：随文字排列', 'inline'],
	['四周型环绕，靠左', 'squareLeft'],
	['四周型环绕，靠右', 'squareRight'],
	['上下型环绕', 'topAndBottom'],
	['衬于文字下方', 'behind'],
	['浮于文字上方', 'inFront'],
];
/** How a picture is turned, as the engine's command does it. */
const TURNS: ReadonlyArray<[string, string]> = [
	['向右旋转 90°', 'rotateCW'],
	['向左旋转 90°', 'rotateCCW'],
	['水平翻转', 'flipH'],
	['垂直翻转', 'flipV'],
];

/** The section the caret's paragraph is in: the part its properties are in, where they are, which section it is and how many there are. */
type SectionAt = { part: string; properties: XmlElement; index: number; count: number };

/** The section a paragraph of the body belongs to; refuses when the document has no section properties. */
function sectionAt(doc: XmlDocument | null, at: ParagraphAt): SectionAt {
	const properties = sectionOf(doc, at.element);
	if (!properties) throw new AppError('unsupported', '文档没有分节属性，无法确定光标所在的节');
	return { part: at.part, properties, index: sectionIndex(doc, properties), count: sectionsOf(doc).length };
}

/** Finds, in the package a control reads or changes, the section the caret was in when the control was used. */
function sectionUnder(pkg: DocxPackage, view: PackageView, info: Caret): SectionAt {
	const at = paragraphAt(view, info.paraId);
	return sectionAt(pkg.xml(at.part), at);
}

const KIND_LABEL: Record<StoryKind, string> = { header: '页眉', footer: '页脚' };
const TYPE_LABEL: Record<StoryType, string> = { default: '默认页', first: '首页', even: '偶数页' };

/** Where a header or footer is shown, as "首页页眉". */
const placeOf = (at: StoryAt): string => TYPE_LABEL[at.type] + KIND_LABEL[at.kind];

/**
 * The header or footer of a kind of page of a section, as a part only this
 * section names, ready to be changed: one that others show too is copied
 * first. A header or footer for the first page or the even pages is shown
 * only when the section, or the document, says so; asking for one says it.
 */
function storyFor(pkg: DocxPackage, section: SectionAt, at: StoryAt): string {
	if (at.type === 'first') setFirstStoryDifferent(pkg, section.part, storiesOf(pkg, section.part), section.index, true);
	if (at.type === 'even') setEvenPagesDifferent(pkg, true);
	const story = storyToChange(pkg, section.part, storiesOf(pkg, section.part), section.index, at, true);
	if (!story) throw new AppError('unsupported', '找不到可以修改的' + KIND_LABEL[at.kind]);
	return story;
}

/** How a header or footer of a kind of page stands, as the menu tells of it. */
function describeStory(one: StoryStanding, type: StoryType): string {
	// The first page and the even pages show one of their own only when the section, or the document, says so.
	if (!one.shown) return TYPE_LABEL[type] + '同默认页';
	if (one.line === null) return TYPE_LABEL[type] + '空白（未设置）';
	const how = one.use.own
		? one.sharingWith.length > 0
			? '，与第 ' + one.sharingWith.map((other) => other + 1).join('、') + ' 节共用'
			: '，本节独有'
		: '，沿用第 ' + ((one.use.from ?? 0) + 1) + ' 节';
	return TYPE_LABEL[type] + '「' + (one.line === '' ? '（空）' : one.line) + '」' + how;
}

/** What can be done to the headers and footers of the section the caret is in, told first what its pages show now. */
async function storiesMenu(word: WordDocument, tools: WordTools): Promise<void> {
	const info = await caretIn(word);
	const now = await word.read((pkg, view) => {
		const section = sectionUnder(pkg, view, info);
		const stories = storiesOf(pkg, section.part);
		const standing = (at: StoryAt): StoryStanding => storyStanding(pkg, stories, section.index, at);
		return {
			section,
			firstDifferent: stories[section.index]!.firstDifferent,
			evenDifferent: evenPagesDifferent(pkg),
			standing,
			// What a story says as plain text, for the field it is changed in, and whether it holds fields that would be lost.
			plain: (at: StoryAt): string => {
				const part = stories[section.index]![at.kind][at.type].part;
				return part ? storyTexts(pkg, part).join(' ') : '';
			},
			fields: (at: StoryAt): number => {
				const part = stories[section.index]![at.kind][at.type].part;
				return part ? fieldsIn(pkg, part).length : 0;
			},
		};
	});
	const { section } = now;
	const lines = [`第 ${section.index + 1} 节（共 ${section.count} 节）。`];
	for (const kind of ['header', 'footer'] as const) {
		lines.push(KIND_LABEL[kind] + '：' + (['default', 'first', 'even'] as const).map((type) => describeStory(now.standing({ kind, type }), type)).join('；') + '。');
	}
	lines.push(`首页不同：${now.firstDifferent ? '开' : '关'}；奇偶页不同：${now.evenDifferent ? '开' : '关'}。`);
	/** Something the menu offers, with what it does when it is chosen. */
	type Offered = { entry: DialogChoiceEntry; run: () => Promise<void> };
	const offered: Offered[] = [];
	for (const kind of ['header', 'footer'] as const) {
		for (const type of ['default', 'first', 'even'] as const) {
			const at: StoryAt = { kind, type };
			const one = now.standing(at);
			const place = placeOf(at);
			const label = place + '文字';
			offered.push({
				entry: {
					label: label + '…',
					title: one.linked || one.sharingWith.length > 0 ? '把共用或沿用的' + KIND_LABEL[kind] + '复制一份，只改本节' : '把这段' + KIND_LABEL[kind] + '的整段内容换成一段文字；留空则清空',
				},
				run: async () => {
					const answer = await askDialog(word.host, {
						title: label,
						message:
							`把本节${place}的整段内容换成这段文字；留空则清空。页码和总页数请用“插入页码…”和“插入总页数…”，这里只写普通文字。` +
							(now.fields(at) > 0 ? `现在的${place}里有页码域，换成文字后就没有了。` : ''),
						fields: [{ name: 'text', label: '文字', type: 'text', value: now.plain(at) }],
					});
					if (!answer) return;
					await word.operate(label, (pkg, view) => {
						setStoryText(pkg, storyFor(pkg, sectionUnder(pkg, view, info), at), String(answer.text));
						return { label };
					});
					tools.say(answer.text === '' ? `已清空本节${place}` : `已改本节${place}`);
				},
			});
			// Whether it follows the section before it is asked only of a kind of page that is shown, and never of the first section, which has none before it.
			if (type !== 'default' && !one.shown) continue;
			if (section.index === 0) continue;
			if (one.linked) {
				const own = place + '改为本节独有';
				offered.push({
					entry: { label: place + '：改为本节独有', title: '复制一份只给本节用，之后只改本节，不再跟着前一节变' },
					run: async () => {
						await word.operate(own, (pkg, view) => {
							storyFor(pkg, sectionUnder(pkg, view, info), at);
							return { label: own };
						});
						tools.say(`本节${place}已改为独有，内容与前一节相同`);
					},
				});
			} else if (one.use.own) {
				const follow = place + '改为沿用前一节';
				offered.push({
					entry: { label: place + '：改为沿用前一节', title: '本节不再单独设置，显示与前一节相同的内容' },
					run: async () => {
						await word.operate(follow, (pkg, view) => {
							const current = sectionUnder(pkg, view, info);
							linkStory(pkg, current.part, storiesOf(pkg, current.part), current.index, at);
							return { label: follow };
						});
						tools.say(`本节${place}已改为沿用前一节`);
					},
				});
			}
		}
	}
	for (const [name, instruction, what] of [
		['插入页码', 'PAGE', '页码'],
		['插入总页数', 'NUMPAGES', '总页数'],
	] as const) {
		offered.push({
			entry: { label: name + '…', title: `在页眉或页脚的末尾插入 ${instruction} 域，显示所在页的${what}；每次显示时按实际页数计算` },
			run: async () => {
				const answer = await askDialog(word.host, {
					title: name,
					message: `${what}是域，显示时按实际页数计算，不写死成数字。首页和偶数页的页眉页脚只在“首页不同”“奇偶页不同”开着时显示，选了就会开启。`,
					fields: [
						{ name: 'kind', label: '放在', type: 'select', value: 'footer', options: [{ value: 'header', label: '页眉' }, { value: 'footer', label: '页脚' }] },
						{ name: 'type', label: '哪些页', type: 'select', value: 'default', options: [{ value: 'default', label: '默认页' }, { value: 'first', label: '首页' }, { value: 'even', label: '偶数页' }] },
					],
				});
				if (!answer) return;
				const at: StoryAt = {
					kind: answer.kind === 'header' ? 'header' : 'footer',
					type: answer.type === 'first' ? 'first' : answer.type === 'even' ? 'even' : 'default',
				};
				const place = placeOf(at);
				const label = name + '到' + place;
				await word.operate(label, (pkg, view) => {
					appendField(pkg, storyFor(pkg, sectionUnder(pkg, view, info), at), instruction);
					return { label };
				});
				tools.say(`已在${place}末尾插入${what}域`);
			},
		});
	}
	const firstOn = !now.firstDifferent;
	offered.push({
		entry: { label: firstOn ? '开启首页不同' : '关闭首页不同', title: '本节的首页是否显示与其他页不同的页眉和页脚' },
		run: async () => {
			const label = firstOn ? '开启首页不同' : '关闭首页不同';
			await word.operate(label, (pkg, view) => {
				const current = sectionUnder(pkg, view, info);
				setFirstStoryDifferent(pkg, current.part, storiesOf(pkg, current.part), current.index, firstOn);
				return { label };
			});
			tools.say(firstOn ? `本节首页的页眉页脚已设为不同，先留空；可用“首页页眉文字…”填写` : '本节首页改为与其他页相同的页眉页脚');
		},
	});
	const evenOn = !now.evenDifferent;
	offered.push({
		entry: { label: evenOn ? '开启奇偶页不同' : '关闭奇偶页不同', title: '整篇文档的偶数页是否显示自己的页眉和页脚' },
		run: async () => {
			const label = evenOn ? '开启奇偶页不同' : '关闭奇偶页不同';
			await word.operate(label, (pkg) => {
				setEvenPagesDifferent(pkg, evenOn);
				return { label };
			});
			tools.say(evenOn ? '偶数页的页眉页脚已设为不同，先留空；可用“偶数页页眉文字…”填写' : '偶数页改为与其他页相同的页眉页脚');
		},
	});
	const choice = await askChoice(word.host, { title: '页眉页脚', message: lines.join('\n'), choices: offered.map((one) => one.entry) });
	const chosen = offered.find((one) => one.entry.label === choice);
	if (chosen) await chosen.run();
}

/** Asks for the paper and the margins of a section and sets them; the paper's two sides and its direction are checked to have changed together. */
async function pageSetup(word: WordDocument, tools: WordTools): Promise<void> {
	const info = await caretIn(word);
	const now = await word.read((pkg, view) => {
		const section = sectionUnder(pkg, view, info);
		return { section, paper: paperOf(section.properties), margins: marginsOf(section.properties) };
	});
	const cm = (twips: number): number => Math.round((twips / CM_TO_TWIPS) * 100) / 100;
	const answer = await askDialog(word.host, {
		title: '页面设置',
		message: `第 ${now.section.index + 1} 节（共 ${now.section.count} 节）。横向时纸的长边作宽，纵向时作高；边距从纸的各边算起。`,
		fields: [
			{ name: 'orientation', label: '方向', type: 'select', value: now.paper.landscape ? 'landscape' : 'portrait', options: [{ value: 'portrait', label: '纵向' }, { value: 'landscape', label: '横向' }] },
			{ name: 'width', label: '宽度（厘米）', type: 'number', value: cm(now.paper.width), min: 1, max: 200, step: 0.01 },
			{ name: 'height', label: '高度（厘米）', type: 'number', value: cm(now.paper.height), min: 1, max: 200, step: 0.01 },
			{ name: 'top', label: '上边距（厘米）', type: 'number', value: cm(now.margins.top), min: 0, max: 100, step: 0.01 },
			{ name: 'bottom', label: '下边距（厘米）', type: 'number', value: cm(now.margins.bottom), min: 0, max: 100, step: 0.01 },
			{ name: 'left', label: '左边距（厘米）', type: 'number', value: cm(now.margins.left), min: 0, max: 100, step: 0.01 },
			{ name: 'right', label: '右边距（厘米）', type: 'number', value: cm(now.margins.right), min: 0, max: 100, step: 0.01 },
		],
	});
	const width = numberOf(answer, 'width', 1, 200);
	const height = numberOf(answer, 'height', 1, 200);
	const top = numberOf(answer, 'top', 0, 100);
	const bottom = numberOf(answer, 'bottom', 0, 100);
	const left = numberOf(answer, 'left', 0, 100);
	const right = numberOf(answer, 'right', 0, 100);
	if (width === null || height === null || top === null || bottom === null || left === null || right === null) return;
	const landscape = answer?.orientation === 'landscape';
	const longer = Math.max(width, height);
	const shorter = Math.min(width, height);
	// The margins must leave a centimetre of paper for the text on each way.
	if (longer - left - right < 1 || shorter - top - bottom < 1) throw new AppError('unsupported', '边距太大，纸上放不下文字：宽和高各至少要留出 1 厘米');
	const size = { width: Math.round((landscape ? longer : shorter) * CM_TO_TWIPS), height: Math.round((landscape ? shorter : longer) * CM_TO_TWIPS), landscape };
	const margins = { top: Math.round(top * CM_TO_TWIPS), bottom: Math.round(bottom * CM_TO_TWIPS), left: Math.round(left * CM_TO_TWIPS), right: Math.round(right * CM_TO_TWIPS) };
	const which = now.section.index + 1;
	await word.operate('页面设置', (pkg, view) => {
		const section = sectionUnder(pkg, view, info);
		const doc = pkg.xml(section.part);
		if (!doc) throw new AppError('unsupported', '找不到文档正文');
		setPaper(doc, section.properties, size);
		setMargins(doc, section.properties, margins);
		// Read back what was written: turning the paper turns its two sides with its direction, or the setting is not made.
		const paper = paperOf(section.properties);
		if (paper.landscape !== size.landscape || paper.width !== size.width || paper.height !== size.height) throw new AppError('verify-failed', '纸张的宽高与方向没有同时改变，已放弃这次设置');
		const written = marginsOf(section.properties);
		if (written.top !== margins.top || written.bottom !== margins.bottom || written.left !== margins.left || written.right !== margins.right) throw new AppError('verify-failed', '页边距没有按填写的值写入，已放弃这次设置');
		return { label: '页面设置' };
	});
	tools.say(`第 ${which} 节已设为${landscape ? '横向' : '纵向'} ${cm(size.width)} × ${cm(size.height)} 厘米，边距 上 ${top} 下 ${bottom} 左 ${left} 右 ${right} 厘米`);
}

export function addWordOperations(context: WordOperationContext): void {
	const { word, tools, ctx } = context;
	// A document that is only viewed is offered none of them: a control that can do nothing is not shown.
	if (word.readOnly) return;
	const editing = (): boolean => word.settings.mode === 'editing';
	const imageSelected = (): boolean => editing() && engineAllows(word, 'imageTransform');
	const chartSelected = (): boolean => editing() && word.objectAt()?.kind === 'chart';
	tools.add({
		label: '段落与编号',
		items: [
			{
				label: '首行缩进…',
				title: '段落的第一行向里缩进',
				enabled: editing,
				run: () => indentSelection(word, '首行缩进', (twips) => ({ firstLine: twips })),
			},
			{
				label: '悬挂缩进…',
				title: '段落的第一行留在外面，其余行向里缩进',
				enabled: editing,
				run: () => indentSelection(word, '悬挂缩进', (twips) => ({ hanging: twips })),
			},
			{
				label: '清除缩进',
				title: '去掉段落的首行缩进和悬挂缩进',
				enabled: editing,
				run: () => indentSelection(word, '清除缩进', () => ({ firstLine: null, hanging: null }), 0),
			},
			{
				label: '重新编号…',
				title: '编号列表从这一段重新开始',
				enabled: editing,
				run: async () => {
					const info = await caretIn(word);
					if (!listIsNumbered(await listAt(word, info.paraId))) throw new AppError('unsupported', '这一段不在编号列表里');
					const answer = await askDialog(word.host, {
						title: '重新编号',
						message: '这一段及其后面同属一个列表的各项从几开始编号。',
						fields: [{ name: 'start', label: '开始于', type: 'number', value: 1, min: 0, max: 9999, step: 1 }],
					});
					if (!answer) return;
					const start = Number(answer.start);
					if (!Number.isInteger(start) || start < 0) throw new AppError('unsupported', '开始编号须是不小于 0 的整数');
					await word.operate('重新编号', (pkg, view) => {
						renumber(pkg, paragraphAt(view, info.paraId), { action: 'restart', start });
						return { label: '重新编号' };
					});
					tools.say(`已从 ${start} 重新编号`);
				},
			},
			{
				label: '续接上一个列表',
				title: '把这一段接到前面同一种编号列表的末尾',
				enabled: editing,
				run: async () => {
					const info = await caretIn(word);
					let moved = 0;
					await word.operate('续接列表', (pkg, view) => {
						moved = renumber(pkg, paragraphAt(view, info.paraId), { action: 'continue' }).moved;
						return { label: '续接列表' };
					});
					tools.say(`已续接前面的列表，共 ${moved} 项`);
				},
			},
		],
	});
	tools.add({
		label: '表格',
		items: [
			{
				label: '插入表格…',
				title: '在光标处插入一个表格',
				enabled: editing,
				run: async () => {
					const answer = await askDialog(word.host, {
						title: '插入表格',
						fields: [
							{ name: 'rows', label: '行数', type: 'number', value: 3, min: 1, max: 50, step: 1 },
							{ name: 'columns', label: '列数', type: 'number', value: 3, min: 1, max: 30, step: 1 },
						],
					});
					const rows = numberOf(answer, 'rows', 1, 50, true);
					const columns = numberOf(answer, 'columns', 1, 30, true);
					if (rows === null || columns === null) return;
					await engineCommand(word, 'insertTable', { rows, columns });
				},
			},
			{
				label: '表格操作…',
				title: '光标所在表格的行、列、合并、拆分、尺寸、对齐、底纹与边框',
				enabled: () => editing() && engineAllows(word, 'tableAction'),
				run: () => tableMenu(word),
			},
		],
	});
	tools.add({
		label: '图片与图表',
		items: [
			{
				label: '插入图片…',
				title: '从库里选一张图片，放到光标所在的段落里，或其后',
				enabled: editing,
				run: async () => {
					const image = await pickImage(ctx, '选择要插入的图片');
					if (image) await putPicture(word, tools, image, '插入图片');
				},
			},
			{
				label: '替换图片…',
				title: '换掉选中的图片：位置和宽度不变，高度按新图的比例',
				enabled: imageSelected,
				run: async () => {
					const info = await caretIn(word);
					const image = await pickImage(ctx, '选择替换的图片');
					if (!image) return;
					await word.operate('替换图片', (pkg, view) => {
						const at = pictureAt(pkg, view, info);
						replacePicture(pkg, at.picture, at.part, image.bytes, image.name);
						return { label: '替换图片' };
					});
					tools.say('已替换图片');
				},
			},
			{
				label: '删除图片',
				title: '从文档里去掉选中的图片；别处还在用的图片文件保留',
				enabled: imageSelected,
				run: async () => {
					const info = await caretIn(word);
					let kept = false;
					await word.operate('删除图片', (pkg, view) => {
						kept = !removePicture(pkg, pictureAt(pkg, view, info).picture).mediaRemoved;
						return { label: '删除图片' };
					});
					tools.say(kept ? '已删除图片；它的文件别处还在用，已保留' : '已删除图片');
				},
			},
			{
				label: '图片大小…',
				title: '按文档单位设定图片的宽和高',
				enabled: imageSelected,
				run: async () => {
					const info = await caretIn(word);
					const now = await word.read((pkg, view) => pictureAt(pkg, view, info).picture);
					const answer = await askDialog(word.host, {
						title: '图片大小',
						message: '锁定纵横比时，以宽度为准。',
						fields: [
							{ name: 'width', label: '宽度（厘米）', type: 'number', value: Math.round((now.widthEmu / CM_TO_EMU) * 100) / 100, min: 0.1, max: 100, step: 0.01 },
							{ name: 'height', label: '高度（厘米）', type: 'number', value: Math.round((now.heightEmu / CM_TO_EMU) * 100) / 100, min: 0.1, max: 100, step: 0.01 },
							{ name: 'lock', label: '锁定纵横比', type: 'checkbox', value: true },
						],
					});
					const width = numberOf(answer, 'width', 0.1, 100);
					const height = numberOf(answer, 'height', 0.1, 100);
					if (width === null || height === null) return;
					const keep = answer?.lock === true;
					await word.operate('图片大小', (pkg, view) => {
						const picture = pictureAt(pkg, view, info).picture;
						// With the proportions kept, the width decides; without, both as given.
						const size = keep ? proportionate(picture, { widthEmu: Math.round(width * CM_TO_EMU) }) : { widthEmu: Math.round(width * CM_TO_EMU), heightEmu: Math.round(height * CM_TO_EMU) };
						resizePicture(picture, size.widthEmu, size.heightEmu);
						return { label: '图片大小' };
					});
					tools.say('图片大小已改');
				},
			},
			{
				label: '图片上移一段',
				title: '把图片所在的段落移到上一段之前',
				enabled: imageSelected,
				run: async () => {
					const info = await caretIn(word);
					await word.operate('上移图片', (pkg, view) => {
						moveParagraph(pictureAt(pkg, view, info).picture.paragraph, -1);
						return { label: '上移图片' };
					});
				},
			},
			{
				label: '图片下移一段',
				title: '把图片所在的段落移到下一段之后',
				enabled: imageSelected,
				run: async () => {
					const info = await caretIn(word);
					await word.operate('下移图片', (pkg, view) => {
						moveParagraph(pictureAt(pkg, view, info).picture.paragraph, 1);
						return { label: '下移图片' };
					});
				},
			},
			{
				label: '环绕与翻转…',
				title: '图片随文字排列还是浮动环绕，以及旋转与翻转',
				enabled: imageSelected,
				run: async () => {
					const choice = await askChoice(word.host, {
						title: '环绕与翻转',
						message: '选中图片的文字环绕方式，或把它旋转、翻转。',
						choices: [...WRAPS.map(([label]) => ({ label })), ...TURNS.map(([label]) => ({ label }))],
					});
					if (choice === null) return;
					const wrap = WRAPS.find(([label]) => label === choice);
					const turn = TURNS.find(([label]) => label === choice);
					if (wrap) await engineCommand(word, 'imageWrap', { wrap: wrap[1] });
					if (turn) await engineCommand(word, 'imageTransform', { action: turn[1] });
				},
			},
			{
				label: '插入图表…',
				title: '在光标所在的段落之后插入柱状图、条形图、折线图或饼图，数据随文档保存',
				enabled: editing,
				run: async () => {
					const info = await caretIn(word);
					const model = await showChartPanel(word.host, { draft: newDraft(), creating: true, signal: ctx.signal });
					if (!model) return;
					await word.operate('插入图表', async (pkg, view) => {
						const at = paragraphAt(view, info.paraId);
						await createChart(pkg, { part: at.part, paragraph: at.element, model, name: model.title === '' ? '图表' : model.title });
						return { label: '插入图表' };
					});
					tools.say('已插入图表，数据在文档里');
				},
			},
			{
				label: '图表数据…',
				title: '查看和修改所在图表的分类、系列、数值、标题与图例',
				enabled: chartSelected,
				run: async () => {
					const info = await caretIn(word);
					const chart = await word.read((pkg, view) => {
						const part = chartAt(pkg, view, info).chartPart!;
						return { part, model: readChart(pkg, part) };
					});
					const model = await showChartPanel(word.host, { draft: draftOf(chart.model), signal: ctx.signal });
					if (!model) return;
					// Where the data is kept stays where it was; the panel changed what is in it.
					const written = { ...model, source: chart.model.source };
					await word.operate('修改图表数据', async (pkg, view) => {
						const part = chartAt(pkg, view, info).chartPart!;
						await writeChart(pkg, part, written);
						return { label: '修改图表数据', touches: written.source ? [written.source.workbook] : [] };
					});
					tools.say('图表数据已改');
				},
			},
			{
				label: '删除图表',
				title: '从文档里去掉所在的图表，连同它自己的数据',
				enabled: chartSelected,
				run: async () => {
					const info = await caretIn(word);
					let removed: string[] = [];
					await word.operate('删除图表', (pkg, view) => {
						removed = removeChart(pkg, chartAt(pkg, view, info)).removed;
						return { label: '删除图表', touches: removed };
					});
					tools.say(removed.length > 0 ? '已删除图表及其数据' : '已删除这一处图表；别处还在用它的数据');
				},
			},
		],
	});
	tools.add({
		label: '页面与分节',
		items: [
			{
				label: '插入分页',
				title: '从光标处开始新的一页，仍在同一节里',
				enabled: () => editing() && engineAllows(word, 'insertPageBreak'),
				run: async () => {
					await engineCommand(word, 'insertPageBreak', null);
					tools.say('已插入分页');
				},
			},
			{
				label: '插入下一页分节',
				title: '从下一页开始新的一节，纸张、边距和页眉页脚可以单独设置',
				enabled: () => editing() && engineAllows(word, 'insertSectionBreakNextPage'),
				run: async () => {
					await engineCommand(word, 'insertSectionBreakNextPage', null);
					tools.say('已分节：从下一页开始新的一节');
				},
			},
			{
				label: '插入连续分节',
				title: '从光标处开始新的一节而不换页，纸张和页眉页脚可以单独设置',
				enabled: () => editing() && engineAllows(word, 'insertSectionBreakContinuous'),
				run: async () => {
					await engineCommand(word, 'insertSectionBreakContinuous', null);
					tools.say('已分节：从光标处开始新的一节，不换页');
				},
			},
			{
				label: '页面设置…',
				title: '光标所在节的纸张大小、方向和页边距',
				enabled: editing,
				run: () => pageSetup(word, tools),
			},
			{
				label: '页眉页脚…',
				title: '光标所在节的页眉页脚：文字、页码与总页数、首页不同、奇偶页不同、沿用前一节或改为本节独有',
				enabled: editing,
				run: () => storiesMenu(word, tools),
			},
		],
	});
	// Comments and revisions have their controls and their list from the review module.
	addReviewControls(context);
	// A picture pasted from the clipboard goes in where the caret is. The
	// engine asks the system for a file where the plugin has the clipboard,
	// and would let such a paste by: the paste is taken here, before it
	// reaches the engine, and the picture is put in as one chosen from the
	// vault is.
	word.host.addEventListener(		'paste',
		(event) => {
			const file = Array.from(event.clipboardData?.items ?? [])
				.filter((one) => one.kind === 'file')
				.map((one) => one.getAsFile())
				.find((one) => one && one.type.startsWith('image/'));
			if (!file) return;
			event.preventDefault();
			event.stopImmediatePropagation();
			void tools.safe(async () => {
				const bytes = new Uint8Array(await file.arrayBuffer());
				const format = imageFormat(bytes);
				if (!format) throw new AppError('unsupported', '剪贴板里的图片不是 Word 能显示的格式（支持 PNG、JPEG、GIF、BMP、WebP）');
				await putPicture(word, tools, { bytes, name: '粘贴的图片.' + format.extension }, '粘贴图片');
			});
		},
		{ capture: true, signal: ctx.signal },
	);
}
