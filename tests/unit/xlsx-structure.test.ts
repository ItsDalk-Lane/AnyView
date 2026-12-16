import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { XMLSerializer } from '@xmldom/xmldom';
import { describe, expect, it } from 'vitest';
import { DocxPackage, parseXml } from '../../src/office/docx/package';
import {
	activateSheet,
	activeSheetIndex,
	copySheet,
	definedNameProblem,
	deleteSheet,
	insertSheet,
	moveSheet,
	partsBelow,
	removeDefinedName,
	renameSheet,
	setDefinedName,
	setSheetState,
	sheetNameProblem,
	structureLocked,
} from '../../src/office/xlsx/structure';
import { definedNamesOf, sheetDoc, sheetsOf, WORKBOOK } from '../../src/office/xlsx/sheets';

const DETAIL = '明细';
const SUMMARY = '汇总';
const HIDDEN = '隐藏';
const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';

async function sample(): Promise<DocxPackage> {
	return DocxPackage.open(new Uint8Array(readFileSync(join(import.meta.dirname, '../fixtures/source/销量.xlsx'))));
}

const text = (pkg: DocxPackage, part: string): string => pkg.text(part);
const names = (pkg: DocxPackage): string[] => sheetsOf(pkg).map((one) => one.name);
const serialized = (part: string): string => new XMLSerializer().serializeToString(parseXml(part, 'probe'));

/** Adds to the detail sheet a drawing with a chart of its amounts and a picture. */
function withDrawing(pkg: DocxPackage): void {
	const types = pkg.xml('[Content_Types].xml')!;
	for (const [partName, contentType] of [
		['/xl/drawings/drawing1.xml', 'application/vnd.openxmlformats-officedocument.drawing+xml'],
		['/xl/charts/chart1.xml', 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml'],
	] as const) {
		const entry = types.createElementNS('http://schemas.openxmlformats.org/package/2006/content-types', 'Override');
		entry.setAttribute('PartName', partName);
		entry.setAttribute('ContentType', contentType);
		types.documentElement!.appendChild(entry);
	}
	pkg.setText(
		'xl/drawings/drawing1.xml',
		'<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><xdr:twoCellAnchor><xdr:from><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>9</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>10</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="图表 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor><xdr:oneCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>8</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="914400" cy="914400"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="3" name="图片 1"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:oneCellAnchor></xdr:wsDr>',
	);
	pkg.setText(
		'xl/drawings/_rels/drawing1.xml.rels',
		`<Relationships xmlns="${REL}"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/></Relationships>`,
	);
	pkg.setText(
		'xl/charts/chart1.xml',
		'<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:title><c:tx><c:rich><a:p><a:r><a:t>金额</a:t></a:r></a:p></c:rich></c:tx></c:title><c:plotArea><c:barChart><c:ser><c:idx val="0"/><c:order val="0"/><c:cat><c:strRef><c:f>明细!$A$2:$A$5</c:f></c:strRef></c:cat><c:val><c:numRef><c:f>明细!$E$2:$E$5</c:f><c:numCache><c:ptCount val="4"/><c:pt idx="0"><c:v>20</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>',
	);
	pkg.add('xl/media/image1.png', new Uint8Array([137, 80, 78, 71, 1, 2, 3]));
	pkg.addRelationship('xl/worksheets/sheet1.xml', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing', '../drawings/drawing1.xml');
	pkg.setText('xl/worksheets/sheet1.xml', text(pkg, 'xl/worksheets/sheet1.xml').replace('</worksheet>', '<drawing r:id="rId1"/></worksheet>'));
}

const sheetXml = (pkg: DocxPackage, name: string): string => text(pkg, sheetsOf(pkg).find((one) => one.name === name)?.part ?? '');

describe('the sheets of a workbook as a whole (chapter 09, X01)', () => {
	it('says why a sheet cannot have a name, and takes the one it is being named again out of the count', async () => {
		const pkg = await sample();
		expect(sheetNameProblem(pkg, '测试')).toBeNull();
		expect(sheetNameProblem(pkg, '')).toBe('工作表名称不能为空');
		expect(sheetNameProblem(pkg, '一'.repeat(32))).toBe('工作表名称最多 31 个字符');
		expect(sheetNameProblem(pkg, 'a/b')).toContain('不能包含');
		expect(sheetNameProblem(pkg, 'a?b')).toContain('不能包含');
		expect(sheetNameProblem(pkg, "'q")).toContain('单引号');
		expect(sheetNameProblem(pkg, 'History')).toContain('保留');
		expect(sheetNameProblem(pkg, '明细')).toContain('已经有一张');
		expect(sheetNameProblem(pkg, '明细', '明细')).toBeNull();
		// Names are told apart without regard to letter case, as Excel does.
		expect(sheetNameProblem(pkg, 'ABC')).toBeNull();
		insertSheet(pkg, 'ABC', 3);
		expect(sheetNameProblem(pkg, 'abc')).toContain('已经有一张');
	});

	it('adds an empty worksheet at the end and between the others, with a part, a relationship and a content type of its own', async () => {
		const pkg = await sample();
		const added = insertSheet(pkg, '测试', 3);
		expect(added).toEqual({ id: 4, name: '测试', state: 'visible', relationship: 'rId7', part: 'xl/worksheets/sheet4.xml' });
		expect(names(pkg)).toEqual([DETAIL, SUMMARY, HIDDEN, '测试']);
		expect(text(pkg, WORKBOOK)).toContain('<sheet sheetId="4" name="测试" r:id="rId7"/></sheets>');
		expect(text(pkg, 'xl/_rels/workbook.xml.rels')).toContain('<Relationship Id="rId7" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet4.xml"/>');
		expect(text(pkg, '[Content_Types].xml')).toContain('<Override PartName="/xl/worksheets/sheet4.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>');
		// The new sheet takes the row height and the column width the others are written with, without what one Excel version added to them.
		expect(text(pkg, 'xl/worksheets/sheet4.xml')).toContain('<sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15" outlineLevelRow="0" outlineLevelCol="0"/><sheetData/></worksheet>');
		expect(text(pkg, 'docProps/app.xml')).toContain('<vt:variant><vt:i4>4</vt:i4></vt:variant>');
		expect(text(pkg, 'docProps/app.xml')).toContain('<vt:vector size="4" baseType="lpstr"><vt:lpstr>明细</vt:lpstr><vt:lpstr>汇总</vt:lpstr><vt:lpstr>隐藏</vt:lpstr><vt:lpstr>测试</vt:lpstr></vt:vector>');
		// The file said nothing of which tab is open, and still does not.
		expect(text(pkg, WORKBOOK)).not.toContain('bookViews');
		insertSheet(pkg, 'X', 0);
		expect(names(pkg)).toEqual(['X', DETAIL, SUMMARY, HIDDEN, '测试']);
		expect(text(pkg, WORKBOOK)).toContain('<sheets><sheet sheetId="5" name="X" r:id="rId8"/><sheet sheetId="1" name="明细"');
		// An id is not used twice, even after a sheet was taken away.
		deleteSheet(pkg, 'X');
		expect(insertSheet(pkg, 'Y', 9).id).toBe(5);
		expect(insertSheet(pkg, 'Z', -1).name).toBe('Z');
		expect(names(pkg)).toEqual(['Z', DETAIL, SUMMARY, HIDDEN, '测试', 'Y']);
	});

	it('copies a worksheet with its cells, and with the drawing on it, its chart and its picture under names of their own; the chart of the copy reads the copy', async () => {
		const pkg = await sample();
		withDrawing(pkg);
		expect(partsBelow(pkg, 'xl/worksheets/sheet1.xml').sort()).toEqual(['xl/charts/chart1.xml', 'xl/drawings/drawing1.xml', 'xl/media/image1.png']);
		const copy = copySheet(pkg, DETAIL, '明细 副本', 2);
		expect(names(pkg)).toEqual([DETAIL, SUMMARY, '明细 副本', HIDDEN]);
		expect(copy.part).toBe('xl/worksheets/sheet4.xml');
		const copied = sheetXml(pkg, '明细 副本');
		expect(copied).toContain('<c r="E2"><f>C2*D2</f><v>20</v></c>');
		expect(copied).toContain('<pane xSplit="1" ySplit="1" topLeftCell="B2" activePane="bottomRight" state="frozen"/>');
		expect(copied).toContain('<drawing r:id="rId1"/>');
		expect(text(pkg, 'xl/worksheets/_rels/sheet4.xml.rels')).toContain('Target="../drawings/drawing2.xml"');
		expect([...pkg.parts.keys()].filter((one) => one.startsWith('xl/drawings/') || one.startsWith('xl/charts/') || one.startsWith('xl/media/')).sort()).toEqual([
			'xl/charts/chart1.xml',
			'xl/charts/chart2.xml',
			'xl/drawings/_rels/drawing1.xml.rels',
			'xl/drawings/_rels/drawing2.xml.rels',
			'xl/drawings/drawing1.xml',
			'xl/drawings/drawing2.xml',
			'xl/media/image1.png',
			'xl/media/image2.png',
		]);
		expect(text(pkg, 'xl/drawings/_rels/drawing2.xml.rels')).toContain('Target="../charts/chart2.xml"');
		expect(text(pkg, 'xl/drawings/_rels/drawing2.xml.rels')).toContain('Target="../media/image2.png"');
		expect(text(pkg, 'xl/charts/chart2.xml')).toContain('<c:f>\'明细 副本\'!$E$2:$E$5</c:f>');
		expect(text(pkg, 'xl/charts/chart1.xml')).toContain('<c:f>明细!$E$2:$E$5</c:f>');
		expect(text(pkg, 'xl/charts/chart2.xml')).toContain('<a:t>金额</a:t>');
		expect(pkg.bytesOf('xl/media/image2.png')).toEqual(new Uint8Array([137, 80, 78, 71, 1, 2, 3]));
		expect(text(pkg, '[Content_Types].xml').match(/drawing2\.xml" ContentType="[^"]+"/)?.[0]).toBe('drawing2.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"');
		expect(text(pkg, '[Content_Types].xml').match(/chart2\.xml" ContentType="[^"]+"/)?.[0]).toBe('chart2.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"');
		// The names of the sheet copied are the copy's too, placed as the copy is.
		setDefinedName(pkg, '数量', 'C2:C5', 0);
		setDefinedName(pkg, '总额', '汇总!B2', null);
		const second = copySheet(pkg, DETAIL, '副本二', 0);
		expect(second.part).toBe('xl/worksheets/sheet5.xml');
		expect(definedNamesOf(pkg)).toEqual([
			{ name: '数量', refersTo: '明细!C2:C5', localSheet: 1, hidden: false },
			{ name: '总额', refersTo: '汇总!B2', localSheet: null, hidden: false },
			{ name: '数量', refersTo: '副本二!C2:C5', localSheet: 0, hidden: false },
		]);
		expect(text(pkg, 'docProps/app.xml')).toContain('<vt:vector size="5" baseType="lpstr"><vt:lpstr>副本二</vt:lpstr><vt:lpstr>明细</vt:lpstr><vt:lpstr>汇总</vt:lpstr><vt:lpstr>明细 副本</vt:lpstr><vt:lpstr>隐藏</vt:lpstr>');
		// What was written opens again as a package with all of it in place.
		const reopened = await DocxPackage.open(await pkg.bytes());
		expect(names(reopened)).toEqual(['副本二', DETAIL, SUMMARY, '明细 副本', HIDDEN]);
		expect(reopened.has('xl/charts/chart2.xml')).toBe(true);
	});

	it('takes a sheet away with everything only it led to, numbers the names of the other sheets again, and leaves references to it with nothing', async () => {
		const pkg = await sample();
		withDrawing(pkg);
		pkg.setText('xl/worksheets/sheet1.xml', text(pkg, 'xl/worksheets/sheet1.xml').replace('<c r="E5"><f>C5*D5</f><v>10</v></c>', '<c r="E5"><f>C5*D5</f><v>10</v></c><c r="F2"><f>汇总!B2*2</f><v>130</v></c>'));
		setDefinedName(pkg, '总额', '汇总!B2', null);
		setDefinedName(pkg, '数量', 'C2:C5', 0);
		setDefinedName(pkg, '合计', 'C2:C5', 1);
		deleteSheet(pkg, SUMMARY);
		expect(names(pkg)).toEqual([DETAIL, HIDDEN]);
		expect(text(pkg, WORKBOOK)).not.toContain('汇总');
		expect(pkg.has('xl/worksheets/sheet2.xml')).toBe(false);
		expect(text(pkg, 'xl/_rels/workbook.xml.rels')).not.toContain('sheet2.xml');
		expect(text(pkg, '[Content_Types].xml')).not.toContain('sheet2.xml');
		expect(sheetXml(pkg, DETAIL)).toContain('<f>#REF!*2</f>');
		expect(definedNamesOf(pkg)).toEqual([
			{ name: '总额', refersTo: '#REF!', localSheet: null, hidden: false },
			{ name: '数量', refersTo: '明细!C2:C5', localSheet: 0, hidden: false },
		]);
		// The sheet that drew took its drawing, its chart and its picture with it; what the other sheets share stays.
		// Another sheet is shown first: the last one shown is never taken away.
		setSheetState(pkg, HIDDEN, 'visible');
		deleteSheet(pkg, DETAIL);
		expect(names(pkg)).toEqual([HIDDEN]);
		for (const part of ['xl/drawings/drawing1.xml', 'xl/drawings/_rels/drawing1.xml.rels', 'xl/charts/chart1.xml', 'xl/media/image1.png', 'xl/worksheets/_rels/sheet1.xml.rels']) expect(pkg.has(part), part).toBe(false);
		expect(text(pkg, '[Content_Types].xml')).not.toContain('drawing');
		expect(pkg.has('xl/styles.xml')).toBe(true);
		expect(pkg.has('xl/sharedStrings.xml')).toBe(true);
		expect(pkg.has('xl/theme/theme1.xml')).toBe(true);
		// The names of the sheets that are gone went with them; a name of the workbook that stood for their cells is left with nothing.
		expect(definedNamesOf(pkg)).toEqual([{ name: '总额', refersTo: '#REF!', localSheet: null, hidden: false }]);
		expect(text(pkg, 'docProps/app.xml')).toContain('<vt:i4>1</vt:i4>');
		// The last sheet that is shown is not taken away, nor hidden.
		setSheetState(pkg, HIDDEN, 'visible');
		expect(() => deleteSheet(pkg, HIDDEN)).toThrow('不能删除或隐藏最后一张可见的工作表');
		expect(() => setSheetState(pkg, HIDDEN, 'hidden')).toThrow('最后一张可见的工作表');
		expect(() => deleteSheet(pkg, '没有')).toThrow('没有工作表');
	});

	it('gives a sheet another name and writes every reference to it again', async () => {
		const pkg = await sample();
		withDrawing(pkg);
		setDefinedName(pkg, '数量', '明细!$C$2:$C$5', null);
		pkg.setText('xl/worksheets/sheet1.xml', text(pkg, 'xl/worksheets/sheet1.xml').replace('<c r="E5"><f>C5*D5</f><v>10</v></c>', '<c r="E5"><f>C5*D5</f><v>10</v></c><c r="F2"><f>汇总!B2*2</f><v>130</v></c>'));
		const detail = sheetDoc(pkg, sheetsOf(pkg)[0]!.part);
		const links = detail.createElementNS('http://schemas.openxmlformats.org/spreadsheetml/2006/main', 'hyperlinks');
		const link = detail.createElementNS('http://schemas.openxmlformats.org/spreadsheetml/2006/main', 'hyperlink');
		link.setAttribute('ref', 'G2');
		link.setAttribute('location', "明细!E2");
		links.appendChild(link);
		detail.documentElement!.insertBefore(links, detail.documentElement!.getElementsByTagNameNS('http://schemas.openxmlformats.org/spreadsheetml/2006/main', 'pageMargins').item(0));
		expect(() => renameSheet(pkg, DETAIL, '汇总')).toThrow('已经有一张');
		expect(() => renameSheet(pkg, DETAIL, 'a:b')).toThrow('不能包含');
		expect(() => renameSheet(pkg, '没有', 'x')).toThrow('没有工作表');
		renameSheet(pkg, DETAIL, '销售明细');
		expect(names(pkg)).toEqual(['销售明细', SUMMARY, HIDDEN]);
		expect(sheetXml(pkg, SUMMARY)).toContain('<f>SUM(销售明细!E2:E5)</f>');
		expect(text(pkg, 'xl/charts/chart1.xml')).toContain('<c:f>销售明细!$E$2:$E$5</c:f>');
		expect(definedNamesOf(pkg)).toEqual([{ name: '数量', refersTo: '销售明细!$C$2:$C$5', localSheet: null, hidden: false }]);
		expect(sheetXml(pkg, '销售明细')).toContain('location="销售明细!E2"');
		expect(text(pkg, 'docProps/app.xml')).toContain('<vt:lpstr>销售明细</vt:lpstr>');
		// A name with a space in it is written in quotes, and a reference to another sheet is left alone.
		renameSheet(pkg, '销售明细', '销售 明细');
		expect(sheetXml(pkg, SUMMARY)).toContain('<f>SUM(\'销售 明细\'!E2:E5)</f>');
		expect(text(pkg, 'xl/charts/chart1.xml')).toContain('<c:f>\'销售 明细\'!$E$2:$E$5</c:f>');
		// A reference in the renamed sheet to another sheet is left alone, and so are its references to itself.
		expect(sheetXml(pkg, '销售 明细')).toContain('<f>汇总!B2*2</f>');
		expect(sheetXml(pkg, '销售 明细')).toContain('<f>C2*D2</f>');
	});

	it('moves a sheet in the workbook\'s order, and numbers the names of the sheets and the open tab again', async () => {
		const pkg = await sample();
		setDefinedName(pkg, '数量', 'C2:C5', 0);
		setDefinedName(pkg, '合计', 'C2:C5', 1);
		setDefinedName(pkg, '隐藏的', 'A1', 2);
		activateSheet(pkg, 2);
		moveSheet(pkg, HIDDEN, 0);
		expect(names(pkg)).toEqual([HIDDEN, DETAIL, SUMMARY]);
		expect(text(pkg, WORKBOOK)).toContain('<bookViews><workbookView activeTab="0"/></bookViews>');
		expect(sheetXml(pkg, HIDDEN)).toContain('tabSelected="1"');
		expect(sheetXml(pkg, SUMMARY)).not.toContain('tabSelected');
		expect(definedNamesOf(pkg).map((one) => [one.name, one.localSheet])).toEqual([['数量', 1], ['合计', 2], ['隐藏的', 0]]);
		expect(text(pkg, 'docProps/app.xml')).toContain('<vt:lpstr>隐藏</vt:lpstr><vt:lpstr>明细</vt:lpstr><vt:lpstr>汇总</vt:lpstr>');
		// The chain of calculation numbers sheets by their place, so it is dropped.
		pkg.add('xl/calcChain.xml', new Uint8Array());
		pkg.addRelationship(WORKBOOK, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain', 'calcChain.xml');
		moveSheet(pkg, DETAIL, 2);
		expect(names(pkg)).toEqual([HIDDEN, SUMMARY, DETAIL]);
		expect(pkg.has('xl/calcChain.xml')).toBe(false);
		expect(text(pkg, WORKBOOK)).toContain('<calcPr calcId="171027" fullCalcOnLoad="1"/>');
		expect(activeSheetIndex(pkg)).toBe(0);
		moveSheet(pkg, DETAIL, 0);
		expect(names(pkg)).toEqual([DETAIL, HIDDEN, SUMMARY]);
		expect(activeSheetIndex(pkg)).toBe(1);
		expect(definedNamesOf(pkg).map((one) => [one.name, one.localSheet])).toEqual([['数量', 0], ['合计', 2], ['隐藏的', 1]]);
		// Moving to where it is changes nothing.
		moveSheet(pkg, DETAIL, 0);
		expect(names(pkg)).toEqual([DETAIL, HIDDEN, SUMMARY]);
	});

	it('hides a sheet and shows it again, keeping the last shown one and the tab the workbook opens at', async () => {
		const pkg = await sample();
		setSheetState(pkg, SUMMARY, 'hidden');
		expect(text(pkg, WORKBOOK)).toContain('<sheet sheetId="2" name="汇总" state="hidden" r:id="rId5"/>');
		// One shown sheet is left: hiding it is refused.
		expect(() => setSheetState(pkg, DETAIL, 'hidden')).toThrow('最后一张可见的工作表');
		setSheetState(pkg, HIDDEN, 'visible');
		expect(text(pkg, WORKBOOK)).toContain('<sheet sheetId="3" name="隐藏" r:id="rId6"/>');
		setSheetState(pkg, SUMMARY, 'visible');
		// Hiding the sheet the workbook opens at opens it at the first shown one instead.
		activateSheet(pkg, 0);
		setSheetState(pkg, DETAIL, 'hidden');
		expect(text(pkg, WORKBOOK)).toContain('<workbookView activeTab="1"/>');
		expect(sheetXml(pkg, SUMMARY)).toContain('tabSelected="1"');
		expect(sheetXml(pkg, DETAIL)).not.toContain('tabSelected');
		expect(activeSheetIndex(pkg)).toBe(1);
		expect(() => setSheetState(pkg, '没有', 'hidden')).toThrow('没有工作表');
	});

	it('gives the workbook names for cells and takes them away, refusing what does not hold together', async () => {
		const pkg = await sample();
		setDefinedName(pkg, '总额', '=汇总!B2', null);
		setDefinedName(pkg, '数量', 'C2:C5', 0);
		setDefinedName(pkg, '带空格的名字', '明细!$A$1', null);
		expect(definedNamesOf(pkg)).toEqual([
			{ name: '总额', refersTo: '汇总!B2', localSheet: null, hidden: false },
			{ name: '数量', refersTo: '明细!C2:C5', localSheet: 0, hidden: false },
			{ name: '带空格的名字', refersTo: '明细!$A$1', localSheet: null, hidden: false },
		]);
		expect(text(pkg, WORKBOOK)).toContain('<definedNames><definedName name="总额">汇总!B2</definedName><definedName name="数量" localSheetId="0">明细!C2:C5</definedName><definedName name="带空格的名字">明细!$A$1</definedName></definedNames><calcPr');
		// A name of the same kind is replaced; the same name for one sheet and for the workbook are two.
		setDefinedName(pkg, '总额', '汇总!B3', null);
		setDefinedName(pkg, '总额', 'B2', 1);
		expect(definedNamesOf(pkg).filter((one) => one.name === '总额')).toEqual([
			{ name: '总额', refersTo: '汇总!B3', localSheet: null, hidden: false },
			{ name: '总额', refersTo: '汇总!B2', localSheet: 1, hidden: false },
		]);
		expect(() => setDefinedName(pkg, 'A1', 'B2', null)).toThrow('单元格地址');
		expect(() => setDefinedName(pkg, 'x y', 'B2', null)).toThrow('字母');
		expect(() => setDefinedName(pkg, '对', 'SUM(B2', null)).toThrow('括号');
		expect(() => setDefinedName(pkg, '对', '"x', null)).toThrow('引号');
		expect(() => setDefinedName(pkg, '对', '', null)).toThrow('名称要指向');
		expect(() => setDefinedName(pkg, '对', 'B2', 7)).toThrow('没有这张工作表');
		expect(definedNameProblem('税率')).toBeNull();
		expect(definedNameProblem('TRUE')).toContain('TRUE');
		removeDefinedName(pkg, '总额', null);
		removeDefinedName(pkg, '总额', 1);
		removeDefinedName(pkg, '数量', 0);
		removeDefinedName(pkg, '带空格的名字', null);
		expect(definedNamesOf(pkg)).toEqual([]);
		expect(text(pkg, WORKBOOK)).not.toContain('definedNames');
	});

	it('says whether the workbook protects its structure, and opens the workbook at a tab that is selected', async () => {
		const pkg = await sample();
		expect(structureLocked(pkg)).toBe(false);
		expect(activeSheetIndex(pkg)).toBe(0);
		pkg.setText(WORKBOOK, text(pkg, WORKBOOK).replace('<sheets>', '<workbookProtection lockStructure="1"/><sheets>'));
		expect(structureLocked(pkg)).toBe(true);
		expect(serialized(text(pkg, WORKBOOK))).toContain('<workbookProtection lockStructure="1"/>');
		pkg.setText(WORKBOOK, text(pkg, WORKBOOK).replace(' lockStructure="1"', ' lockStructure="0"'));
		expect(structureLocked(pkg)).toBe(false);
		activateSheet(pkg, 2);
		expect(activeSheetIndex(pkg)).toBe(2);
		expect(sheetXml(pkg, HIDDEN)).toContain('<sheetView workbookViewId="0" tabSelected="1"/>');
		expect(sheetXml(pkg, DETAIL)).not.toContain('tabSelected');
		expect(() => activateSheet(pkg, 3)).toThrow('没有这张工作表');
	});
});
