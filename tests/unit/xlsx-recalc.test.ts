import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { beforeAll, describe, expect, it } from 'vitest';
import { DocxPackage } from '../../src/office/docx/package';
import { recalculateWorkbook, startCore } from '../../src/office/xlsx/recalc';

const DETAIL = 'xl/worksheets/sheet1.xml';
const SUMMARY = 'xl/worksheets/sheet2.xml';

/** The core as the device has it: the WebAssembly file of the package. */
const core = (): Uint8Array => new Uint8Array(readFileSync(join(import.meta.dirname, '../../node_modules/@betteroffice/xlsx/dist/generated/xlsx_wasm_bg.wasm')));

async function sample(): Promise<DocxPackage> {
	return DocxPackage.open(new Uint8Array(readFileSync(join(import.meta.dirname, '../fixtures/source/销量.xlsx'))));
}

const cell = (r: string, attributes: string, inside: string): string => `<c r="${r}"${attributes === '' ? '' : ` ${attributes}`}>${inside}</c>`;
const formula = (r: string, text: string, cached: string, type = ''): string => cell(r, type, `<f>${text}</f><v>${cached}</v>`);

type Kept = { formula: string | null; value: string | null; type: string | null };

/** What the file writes of a cell: its formula, if one, and its cached result. */
function kept(pkg: DocxPackage, part: string, a1: string): Kept {
	const whole = pkg.text(part).match(new RegExp(`<c r="${a1}"(?: [^>]*)?>.*?</c>`))?.[0] ?? '';
	const plain = (text: string | undefined): string | null => (text === undefined ? null : text.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&amp;/g, '&'));
	return { formula: plain(whole.match(/<f[^>]*>(.*?)<\/f>/)?.[1]), value: plain(whole.match(/<v>(.*?)<\/v>/)?.[1]), type: whole.match(/ t="([^"]+)"/)?.[1] ?? null };
}

/** The sample with its detail sheet's data changed as said. */
async function changed(edit: (sheetData: string) => string): Promise<Uint8Array> {
	const pkg = await sample();
	pkg.setText(DETAIL, edit(pkg.text(DETAIL)));
	return new Uint8Array(await pkg.bytes());
}

/** Adds rows of cells after the data the sample has. */
const withRows = (rows: string[]): ((sheet: string) => string) => (sheet) => sheet.replace('</sheetData>', `${rows.join('')}</sheetData>`);

describe('recalculating every formula apart from the editor (chapter 09, X02)', () => {
	beforeAll(async () => {
		await startCore(core().buffer as ArrayBuffer);
	});

	it('X02.2 computes every formula of a file whose stored results are stale, keeps the formulas and what else the file holds, and says it all went well', async () => {
		// C2 changed to 4 by hand, with the results the file stored left as they were: E2 still says 20 and the summary 65.
		const bytes = await changed((sheet) => sheet.replace(/(<c r="C2"[^>]*>)<v>2<\/v>/, '$1<v>4</v>'));
		const result = recalculateWorkbook(bytes);
		expect([result.limited, result.budgetExhausted, result.unevaluated, result.warnings]).toEqual([[], false, [], []]);
		const pkg = await DocxPackage.open(result.bytes);
		// The handbook's figures: E2 becomes 40, the total 85; the other rows are as they were.
		expect(kept(pkg, DETAIL, 'E2')).toEqual({ formula: 'C2*D2', value: '40', type: null });
		expect(kept(pkg, DETAIL, 'C2')?.value).toBe('4');
		expect([kept(pkg, DETAIL, 'E3')?.value, kept(pkg, DETAIL, 'E4')?.value, kept(pkg, DETAIL, 'E5')?.value]).toEqual(['15', '20', '10']);
		expect(kept(pkg, SUMMARY, 'B2')).toEqual({ formula: 'SUM(明细!E2:E5)', value: '85', type: null });
		// What is not a formula is where it was: the merged title, the frozen header, and the hidden sheet.
		expect(pkg.text(SUMMARY)).toContain('<mergeCell ref="A1:C1"/>');
		expect(pkg.text(DETAIL)).toMatch(/<pane [^>]*ySplit="1"/);
		expect(pkg.text('xl/workbook.xml')).toContain('state="hidden"');
	});

	it('X02.5 computes what a workbook is asked to compute, against figures worked out apart from any engine, keeping every formula', async () => {
		const bytes = await changed(
			withRows([
				`<row r="10">${formula('H10', 'IF(C2&gt;1,"多","少")', 'x', 't="str"')}${formula('H11', 'AVERAGE(C2:C5)', '999')}${formula('H12', 'COUNTIF(A2:A5,"华东")', '999')}${formula('H13', 'SUMIF(A2:A5,"华北",E2:E5)', '999')}${formula('H14', 'VLOOKUP("纸",B2:E5,4,FALSE)', '999')}</row>`,
				`<row r="11">${formula('H15', 'INDEX(E2:E5,MATCH("纸",B2:B5,0))', '999')}${formula('H16', '汇总!B2*2', '999')}${formula('H17', '1/0', '999')}</row>`,
			]),
		);
		const result = recalculateWorkbook(bytes);
		// A division by zero is an error the formula has, not a formula left uncomputed.
		expect(result.unevaluated).toEqual([]);
		const pkg = await DocxPackage.open(result.bytes);
		// Quantities 2, 3, 4, 1: their mean is 2.5. 华东 is on rows 2 and 4; 华北 on rows 3 and 5, whose amounts are 15 and 10. 纸 is on row 3,
		// amount 15. The total is 65, doubled 130.
		const expected: Record<string, Kept> = {
			H10: { formula: 'IF(C2>1,"多","少")', value: '多', type: 'str' },
			H11: { formula: 'AVERAGE(C2:C5)', value: '2.5', type: null },
			H12: { formula: 'COUNTIF(A2:A5,"华东")', value: '2', type: null },
			H13: { formula: 'SUMIF(A2:A5,"华北",E2:E5)', value: '25', type: null },
			H14: { formula: 'VLOOKUP("纸",B2:E5,4,FALSE)', value: '15', type: null },
			H15: { formula: 'INDEX(E2:E5,MATCH("纸",B2:B5,0))', value: '15', type: null },
			H16: { formula: '汇总!B2*2', value: '130', type: null },
			H17: { formula: '1/0', value: '#DIV/0!', type: 'e' },
		};
		for (const [a1, one] of Object.entries(expected)) expect(kept(pkg, DETAIL, a1)).toEqual(one);
	});

	it('X02.3 ends at a circle of references, giving its cells 0 and keeping the formulas; what it cannot run it leaves with the result the file stored, and names it', async () => {
		const bytes = await changed(
			withRows([
				`<row r="20">${cell('H20', '', '<f>H21+1</f><v>5</v>')}${cell('H21', '', '<f>H20+1</f><v>5</v>')}</row>`,
				`<row r="22">${formula('H22', 'FOO(1)', '7')}${formula('H23', 'WEBSERVICE("http://example.invalid/")', 'old', 't="str"')}${cell('H24', '', '<f>RTD("x","y","z")</f>')}</row>`,
			]),
		);
		const result = recalculateWorkbook(bytes);
		const pkg = await DocxPackage.open(result.bytes);
		expect([kept(pkg, DETAIL, 'H20'), kept(pkg, DETAIL, 'H21')]).toEqual([
			{ formula: 'H21+1', value: '0', type: null },
			{ formula: 'H20+1', value: '0', type: null },
		]);
		// A function the engine does not know, and external data and script functions: the expressions stay, the stored results stay, nothing is run.
		// A function newer than the file format's first release is written as Excel writes it, with the marker of the future before its name.
		expect(kept(pkg, DETAIL, 'H22')).toEqual({ formula: 'FOO(1)', value: '7', type: null });
		expect(kept(pkg, DETAIL, 'H23')).toEqual({ formula: '_xlfn.WEBSERVICE("http://example.invalid/")', value: 'old', type: 'str' });
		expect(kept(pkg, DETAIL, 'H24')).toEqual({ formula: 'RTD("x","y","z")', value: null, type: null });
		expect(result.unevaluated.map((one) => [one.address.replace(/^.*!/, ''), one.functions])).toEqual([
			['H22', ['FOO']],
			['H23', ['WEBSERVICE']],
			['H24', ['RTD']],
		]);
		expect(result.limited).toEqual([]);
		// The workbook's own figures are still computed: a circle and what cannot run stop nothing else.
		expect(kept(pkg, SUMMARY, 'B2')?.value).toBe('65');
	});
});
