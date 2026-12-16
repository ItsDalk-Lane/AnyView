// Builds synthetic OOXML samples with real containers. Advanced objects that
// the generators cannot express (charts, pivot caches, slide timing) are added
// by scripts/office-advanced.mjs after this step.
import { mkdir, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import {
	AlignmentType,
	Bookmark,
	CommentRangeEnd,
	CommentRangeStart,
	CommentReference,
	Document,
	FootnoteReferenceRun,
	Footer,
	Header,
	HeadingLevel,
	ImageRun,
	InsertedTextRun,
	DeletedTextRun,
	InternalHyperlink,
	LevelFormat,
	Math,
	MathFraction,
	MathRun,
	PageNumber,
	PageOrientation,
	Packer,
	Paragraph,
	SectionType,
	SimpleField,
	Table,
	TableCell,
	TableOfContents,
	TableRow,
	TextRun,
	WidthType,
} from 'docx';
import ExcelJS from 'exceljs';
import PptxGenJS from 'pptxgenjs';

const root = new URL('../tests/fixtures/source/', import.meta.url).pathname;
const png = Buffer.from(
	'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==',
	'base64',
);

await mkdir(root, { recursive: true });

const header = new Header({ children: [new Paragraph({ children: [new TextRun('内测')] })] });
const footer = new Footer({
	children: [new Paragraph({ alignment: 'center', children: [new TextRun({ children: ['第 ', PageNumber.CURRENT, ' 页 / ', PageNumber.TOTAL_PAGES] })] })],
});

const mergedTable = new Table({
	width: { size: 100, type: WidthType.PERCENTAGE },
	rows: [
		new TableRow({
			children: [
				new TableCell({
					columnSpan: 2,
					children: [new Paragraph('合并标题')],
				}),
			],
		}),
		new TableRow({
			children: [
				new TableCell({ children: [new Paragraph('A')] }),
				new TableCell({ children: [new Paragraph('B')] }),
			],
		}),
	],
});

const doc = new Document({
	creator: 'AnyView fixtures',
	title: '项目',
	comments: {
		children: [
			{
				id: 0,
				author: '本地用户',
				initials: 'AV',
				date: new Date('2026-01-02T03:04:05Z'),
				children: [new Paragraph('请核对第二节方向。')],
			},
		],
	},
	// One numbered list of three items, to have an item inserted into its middle and its numbering restarted.
	numbering: {
		config: [
			{
				reference: 'steps',
				levels: [
					{
						level: 0,
						format: LevelFormat.DECIMAL,
						text: '%1.',
						alignment: AlignmentType.START,
						style: { paragraph: { indent: { left: 720, hanging: 360 } } },
					},
				],
			},
		],
	},
	sections: [
		{
			properties: { type: SectionType.NEXT_PAGE },
			headers: { default: header },
			footers: { default: footer },
			children: [
				new Paragraph({ text: '计划甲', heading: HeadingLevel.TITLE }),
				// The second place the note says "计划", for a comment anchored at one of two.
				new Paragraph('计划说明：先甲后乙，再核对方向。'),
				new Paragraph({ text: '第一步', numbering: { reference: 'steps', level: 0 } }),
				new Paragraph({ text: '第二步', numbering: { reference: 'steps', level: 0 } }),
				new Paragraph({ text: '第三步', numbering: { reference: 'steps', level: 0 } }),
				new Paragraph({
					children: [
						new CommentRangeStart(0),
						new TextRun('第一段正文'),
						new InsertedTextRun({
							text: '（新增）',
							id: 1,
							author: '本地用户',
							date: new Date('2026-01-02T03:04:05Z'),
						}),
						new DeletedTextRun({
							text: '（旧文字）',
							id: 2,
							author: '本地用户',
							date: new Date('2026-01-02T03:04:05Z'),
						}),
						new CommentRangeEnd(0),
						// In a run of its own, as Word writes it: a reference outside a run is no reference.
						new TextRun({ children: [new CommentReference(0)] }),
					],
				}),
				new Paragraph({
					children: [
						new ImageRun({
							data: png,
							transformation: { width: 120, height: 120 },
							type: 'png',
						}),
					],
				}),
				mergedTable,
			],
		},
		{
			properties: {
				type: SectionType.NEXT_PAGE,
				page: {
					size: { orientation: PageOrientation.LANDSCAPE },
				},
			},
			children: [new Paragraph({ text: '第二节：横向纸' })],
		},
	],
});

await writeFile(join(root, '项目.docx'), Buffer.from(await Packer.toBuffer(doc)));

// The sample for what must be kept: a font nothing has installed, a formula, a footnote, simple and complex
// fields, a bookmark, a table with merged cells. The legacy picture, the embedded object and the document
// protection are put in by scripts/office-advanced.mjs, which this library cannot express.
const keep = new Document({
	creator: 'AnyView fixtures',
	title: '保留',
	styles: {
		default: {
			document: {
				run: { font: '完全没装的字体', size: 21 },
			},
		},
	},
	footnotes: {
		1: { children: [new Paragraph('脚注一：随正文保留。')] },
	},
	sections: [
		{
			properties: { type: SectionType.NEXT_PAGE },
			children: [
				new Paragraph('保留样本：公式、脚注、域、书签与旧式对象。'),
				new Paragraph({
					children: [
						new TextRun('一个公式：'),
						new Math({
							children: [
								new MathRun('x='),
								new MathFraction({
									numerator: [new MathRun('a+b')],
									denominator: [new MathRun('c')],
								}),
							],
						}),
					],
				}),
				new Paragraph({ children: [new TextRun('带脚注的文字'), new FootnoteReferenceRun(1)] }),
				new Paragraph({ children: [new Bookmark({ id: 'refTarget', children: [new TextRun('书签目标')] })] }),
				new Paragraph({
					children: [
						new TextRun({ children: ['引用：', new SimpleField('REF refTarget \\h'), '　页码：', new SimpleField('PAGE')] }),
					],
				}),
				new Paragraph({ text: '目录：' }),
				new TableOfContents('目录', { hyperlink: true }),
				new Paragraph({ children: [new InternalHyperlink({ anchor: 'refTarget', children: [new TextRun('跳到书签')] })] }),
				new Paragraph('保护之外还可以改字。'),
			],
		},
	],
});

await writeFile(join(root, '保留.docx'), Buffer.from(await Packer.toBuffer(keep)));

const workbook = new ExcelJS.Workbook();
workbook.creator = 'AnyView fixtures';
const detail = workbook.addWorksheet('明细', {
	views: [{ state: 'frozen', xSplit: 1, ySplit: 1 }],
});
detail.columns = [
	{ header: '地区', key: 'region', width: 12 },
	{ header: '产品', key: 'product', width: 12 },
	{ header: '数量', key: 'qty', width: 10 },
	{ header: '单价', key: 'price', width: 10 },
	{ header: '金额', key: 'amount', width: 12 },
];
const rows = [
	['华东', '笔', 2, 10, 20],
	['华北', '纸', 3, 5, 15],
	['华东', '纸', 4, 5, 20],
	['华北', '笔', 1, 10, 10],
];
rows.forEach((row, index) => {
	const r = index + 2;
	const added = detail.addRow(row);
	added.getCell(1).value = row[0];
	added.getCell(2).value = row[1];
	added.getCell(3).value = row[2];
	added.getCell(4).value = row[3];
	added.getCell(5).value = { formula: `C${r}*D${r}`, result: row[4] };
});
const summary = workbook.addWorksheet('汇总');
summary.mergeCells('A1:C1');
summary.getCell('A1').value = '销售汇总';
summary.getCell('A1').alignment = { horizontal: 'center' };
summary.getCell('B2').value = { formula: 'SUM(明细!E2:E5)', result: 65 };
const hidden = workbook.addWorksheet('隐藏');
hidden.state = 'hidden';
hidden.getCell('A1').value = 'hidden';
await workbook.xlsx.writeFile(join(root, '销量.xlsx'));

// Chapter 09's X06 goes over everything before it in one workbook: the data and the summary again, a sheet that has nothing to do with the
// figures (its font is changed there), a sheet to be protected (the protection is put on by the tests, with a made-up password), a hidden
// sheet, two named ranges and a picture. The chart and the pivot table are made by the controls during the run.
const regression = new ExcelJS.Workbook();
regression.creator = 'AnyView fixtures';
const rDetail = regression.addWorksheet('明细', {
	views: [{ state: 'frozen', xSplit: 1, ySplit: 1 }],
});
rDetail.columns = detail.columns;
rows.forEach((row, index) => {
	const r = index + 2;
	const added = rDetail.addRow(row);
	added.getCell(1).value = row[0];
	added.getCell(2).value = row[1];
	added.getCell(3).value = row[2];
	added.getCell(4).value = row[3];
	added.getCell(5).value = { formula: `C${r}*D${r}`, result: row[4] };
});
const rSummary = regression.addWorksheet('汇总');
rSummary.mergeCells('A1:C1');
rSummary.getCell('A1').value = '销售汇总';
rSummary.getCell('A1').alignment = { horizontal: 'center' };
rSummary.getCell('B2').value = { formula: 'SUM(明细!E2:E5)', result: 65 };
// What the chart made during the run is drawn from, by the regions; and a picture beside it.
rSummary.getCell('E1').value = '地区';
rSummary.getCell('F1').value = '金额';
rSummary.getCell('E2').value = '华北';
rSummary.getCell('F2').value = { formula: 'SUMIF(明细!$A$2:$A$5,E2,明细!$E$2:$E$5)', result: 25 };
rSummary.getCell('E3').value = '华东';
rSummary.getCell('F3').value = { formula: 'SUMIF(明细!$A$2:$A$5,E3,明细!$E$2:$E$5)', result: 40 };
const rPicture = regression.addImage({ buffer: png, extension: 'png' });
rSummary.addImage(rPicture, { tl: { col: 8, row: 1 }, ext: { width: 32, height: 32 } });
const notes = regression.addWorksheet('说明');
notes.getCell('A1').value = '回归样本';
notes.getCell('A2').value = '这一张工作表与数值无关';
notes.getCell('A3').value = '字体在这里改';
const locked = regression.addWorksheet('锁定');
locked.getCell('A1').value = '受保护的工作表';
locked.getCell('B2').value = '这一格没有锁';
locked.getCell('B2').protection = { locked: false };
const rHidden = regression.addWorksheet('隐藏');
rHidden.state = 'hidden';
rHidden.getCell('A1').value = 'hidden';
regression.definedNames.add('汇总!$B$2', '总额');
regression.definedNames.add('明细!$A$1:$E$5', '销量');
await regression.xlsx.writeFile(join(root, '回归.xlsx'));

const pptx = new PptxGenJS();
pptx.layout = 'LAYOUT_WIDE';
pptx.author = 'AnyView fixtures';
pptx.title = '演示';
const slide1 = pptx.addSlide();
slide1.addText('甲', { x: 0.5, y: 0.4, w: 4, h: 0.8, fontSize: 32 });
slide1.addShape(pptx.ShapeType.rect, { x: 0.6, y: 2, w: 2.2, h: 1.2, fill: { color: '4472C4' } });
slide1.addImage({ data: `data:image/png;base64,${png.toString('base64')}`, x: 4, y: 1.8, w: 1.2, h: 1.2 });
slide1.addNotes('甲页备注');
const slide2 = pptx.addSlide();
slide2.addText('乙', { x: 0.6, y: 0.5, w: 3, h: 0.8, fontSize: 28 });
slide2.addText('正文', { x: 0.8, y: 2, w: 4, h: 1 });
slide2.addNotes('乙页备注');
const slide3 = pptx.addSlide();
slide3.addText('丙', { x: 0.7, y: 0.6, w: 3, h: 0.8, fontSize: 28 });
slide3.addChart(pptx.ChartType.bar, [
	{ name: '系列', labels: ['A', 'B'], values: [10, 20] },
], { x: 5, y: 2, w: 4, h: 3 });
await pptx.writeFile({ fileName: join(root, '演示.pptx') });

// A deck with a table of its own, for what is done to a table's cells, rows and columns, and a picture to crop and to replace.
const table = new PptxGenJS();
table.layout = 'LAYOUT_WIDE';
table.author = 'AnyView fixtures';
table.title = '表格';
const tablePage = table.addSlide();
tablePage.addText('销售表', { x: 0.6, y: 0.4, w: 4, h: 0.8, fontSize: 28 });
tablePage.addTable(
	[
		[{ text: '地区' }, { text: '产品' }, { text: '金额' }],
		[{ text: '华东' }, { text: '笔' }, { text: '20' }],
		[{ text: '华北' }, { text: '本' }, { text: '35' }],
	],
	{ x: 0.8, y: 2, w: 8, h: 2.2, border: { type: 'solid', pt: 1, color: '999999' } },
);
tablePage.addImage({ data: `data:image/png;base64,${png.toString('base64')}`, x: 9.6, y: 2, w: 2.4, h: 2.4 });
await table.writeFile({ fileName: join(root, '表格.pptx') });

console.log(`office fixtures written to ${root}`);
console.log('The chart, the legacy picture, the embedded object and the protection are not in yet: run `node scripts/office-advanced.mjs` next, or the samples fail their tests.');
