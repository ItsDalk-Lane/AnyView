/**
 * Synthetic samples of the sizes the acceptance chapter asks a test to go through — the text, the rows, the pages and the cells of its
 * gradients — made in memory for the stress suite. Nothing in them is real: every text is a number and a word.
 */
import { PDFDocument, StandardFonts } from '@cantoo/pdf-lib';
import { Document, Packer, PageBreak, Paragraph, TextRun } from 'docx';
import ExcelJS from 'exceljs';
import PptxGenJS from 'pptxgenjs';

const KiB = 1024;
const MiB = 1024 * KiB;

/** A text of `bytes` bytes — more by a line at most: of lines of forty bytes when `lines`, or one long line. */
export function textOf(bytes: number, lines: boolean): string {
	const line = '第 0000 行 压力样本 pressure sample line text\n';
	if (!lines) return 'x'.repeat(bytes);
	const out: string[] = [];
	for (let index = 0, size = 0; size < bytes; index += 1, size += Buffer.byteLength(line)) {
		out.push(`第 ${String(index).padStart(5, '0')} 行 压力样本 pressure sample line\n`);
	}
	return out.join('');
}

/** A CSV text of `rows` records and `columns` fields each, the first record naming the fields. */
export function csvOf(rows: number, columns = 10): string {
	const head = Array.from({ length: columns }, (_, column) => `列${column + 1}`).join(',');
	const out = [head];
	for (let row = 0; row < rows; row += 1) out.push(Array.from({ length: columns }, (_, column) => `r${row}c${column}`).join(','));
	return `${out.join('\r\n')}\r\n`;
}

/** An HTML page of `blocks` parts, each with a button and a script of its own; the last script does not end on its own, and the page names a picture that is not there. */
export function htmlOf(blocks: number): string {
	const parts = Array.from(
		{ length: blocks },
		(_, index) => `<section id="s${index}"><h2>第 ${index + 1} 段</h2><button id="b${index}">0</button><script>const b${index}=document.getElementById('b${index}');b${index}.addEventListener('click',()=>{b${index}.textContent=String(Number(b${index}.textContent)+1)});</script></section>`,
	);
	return `<!doctype html><html lang="zh"><head><meta charset="utf-8"><title>压力样本</title><link rel="stylesheet" href="样式.css"></head><body><h1>压力样本：${blocks} 段</h1><img src="离线图片.png" alt="">${parts.join('\n')}${
		blocks > 1 ? '<script>while(true){}</script>' : ''
	}</body></html>`;
}

/** A document of `pages` pages by its page breaks, thirty paragraphs on each. */
export async function docxOf(pages: number): Promise<Uint8Array> {
	const children: Paragraph[] = [];
	for (let page = 0; page < pages; page += 1) {
		for (let index = 0; index < 30; index += 1) {
			children.push(new Paragraph({ children: [new TextRun(`第 ${page + 1} 页 第 ${index + 1} 段 pressure sample paragraph`)] }));
		}
		children.push(new Paragraph({ children: [new PageBreak()] }));
	}
	return new Uint8Array(await Packer.toBuffer(new Document({ sections: [{ children }] })));
}

/** A deck of `pages` slides, a title and a text box on each. */
export async function pptxOf(pages: number): Promise<Uint8Array> {
	const deck = new PptxGenJS();
	for (let page = 0; page < pages; page += 1) {
		const slide = deck.addSlide();
		slide.addText(`第 ${page + 1} 页`, { x: 0.5, y: 0.4, w: 8, h: 1, fontSize: 28 });
		slide.addText(`pressure sample slide ${page + 1}`, { x: 0.5, y: 1.8, w: 8, h: 1, fontSize: 18 });
	}
	return new Uint8Array(await deck.write({ outputType: 'nodebuffer' }) as ArrayBuffer);
}

/** A workbook of `sheets` sheets, `cells` used cells on each in rows of ten. */
export async function xlsxOf(sheets: number, cells: number): Promise<Uint8Array> {
	const book = new ExcelJS.Workbook();
	for (let sheet = 0; sheet < sheets; sheet += 1) {
		const one = book.addWorksheet(`表${sheet + 1}`);
		for (let row = 1; row <= cells / 10; row += 1) {
			for (let column = 1; column <= 10; column += 1) one.getCell(row, column).value = `s${sheet + 1}r${row}c${column}`;
		}
	}
	return new Uint8Array(await book.xlsx.writeBuffer());
}

/** A PDF of `pages` pages, a line of Latin text on each — no font is embedded for it. */
export async function pdfOf(pages: number): Promise<Uint8Array> {
	const doc = await PDFDocument.create();
	const font = await doc.embedFont(StandardFonts.Helvetica);
	for (let page = 0; page < pages; page += 1) {
		const one = doc.addPage([595.28, 841.89]);
		one.drawText(`Pressure sample page ${page + 1} of ${pages}`, { x: 50, y: 780, size: 14, font });
	}
	return new Uint8Array(await doc.save());
}

export const SIZE = { KiB, MiB };
