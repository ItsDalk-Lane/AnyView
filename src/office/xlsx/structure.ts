/**
 * The sheets of a workbook as a whole: adding one, copying one with all it
 * draws, taking one away, giving it another name, moving it and hiding it.
 *
 * The engine has no command for any of these, so they are made in the package.
 * Whatever refers to a sheet by its name — formulas in every sheet, the names
 * of the workbook, what charts take their data from — is written again with
 * the new name, because a reference left pointing where it did would be wrong.
 * The last sheet that is shown is never taken away or hidden, as a workbook
 * has to have one.
 */
import { AppError } from '../../core/contracts';
import {
	NS,
	appendTo,
	declare,
	elementsIn,
	isXmlPart,
	joinPart,
	relativePart,
	relsOf,
	rootOf,
	serializeXml,
	childrenIn,
	childIn,
	parseXml,
	type XmlElement,
	type XmlDocument,
} from '../docx/package';
import { DocxPackage } from '../docx/package';
import { SHEET_NS } from './sheet-cells';
import { checkedFormula, read, renamedFormula, withoutSheet, writeReference } from './formula';
import {
	WORKBOOK,
	WORKSHEET_RELATIONSHIP,
	WORKSHEET_TYPE,
	definedNamesOf,
	rewriteDefinedNames,
	rewriteFormulas,
	sheetDoc,
	sheetsOf,
	structureChanged,
	workbookElement,
	markSelectedTab,
	orderAttributes,
	type DefinedName,
	type SheetEntry,
	type SheetState,
} from './sheets';

const M = SHEET_NS.main;
const RELATIONSHIP = 'http://schemas.openxmlformats.org/package/2006/relationships';
const CONTENT_TYPES = 'http://schemas.openxmlformats.org/package/2006/content-types';
const CHART = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
const PROPERTIES = 'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties';
const VT = 'http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes';
const LAST_SHEET_MESSAGE = '不能删除或隐藏最后一张可见的工作表';

const sheetElements = (workbook: XmlDocument): XmlElement[] => childrenIn(childIn(rootOf(workbook), M, 'sheets'), M, 'sheet');

const workbookOf = (pkg: DocxPackage): XmlDocument => {
	const workbook = pkg.xml(WORKBOOK);
	if (!workbook) throw new AppError('format-mismatch', '包缺少工作簿部件');
	declare(workbook, 'r', NS.r);
	return workbook;
};

const entryNamed = (pkg: DocxPackage, name: string): { entry: SheetEntry; index: number } => {
	const entries = sheetsOf(pkg);
	const index = entries.findIndex((one) => one.name === name);
	if (index < 0) throw new AppError('unsupported', `工作簿里没有工作表「${name}」`);
	return { entry: entries[index]!, index };
};

/** Why a sheet cannot have a name; null when it can. `current` is the sheet that is being named again. */
export function sheetNameProblem(pkg: DocxPackage, name: string, current: string | null = null): string | null {
	if (name === '') return '工作表名称不能为空';
	if (name.length > 31) return '工作表名称最多 31 个字符';
	if (/[:\\/?*[\]]/.test(name)) return '工作表名称不能包含 : \\ / ? * [ ]';
	if (name.startsWith("'") || name.endsWith("'")) return '工作表名称不能以单引号开头或结尾';
	if (/^history$/i.test(name)) return 'History 是 Excel 保留的名称，不能用作工作表名称';
	return sheetsOf(pkg).some((one) => one.name !== current && one.name.toLowerCase() === name.toLowerCase()) ? `已经有一张叫「${name}」的工作表` : null;
}

/** The tab the workbook opens at, from 0; the first one when the file does not say. */
export function activeSheetIndex(pkg: DocxPackage): number {
	const view = childIn(childIn(pkg.xml(WORKBOOK)?.documentElement ?? null, M, 'bookViews'), M, 'workbookView');
	const tab = Number(view?.getAttribute('activeTab') ?? '0');
	return Number.isInteger(tab) && tab >= 0 && tab < sheetsOf(pkg).length ? tab : 0;
}

/** Makes a sheet the one the workbook opens at, and marks it as the tab that is selected. */
export function activateSheet(pkg: DocxPackage, index: number): void {
	const entries = sheetsOf(pkg);
	if (index < 0 || index >= entries.length) throw new AppError('unsupported', '没有这张工作表');
	const workbook = workbookOf(pkg);
	const views = workbookElement(workbook, 'bookViews');
	const view = childIn(views, M, 'workbookView') ?? appendTo(workbook, views, '', M, 'workbookView');
	view.setAttribute('activeTab', String(index));
	entries.forEach((one, at) => {
		if (!isXmlPart(one.part)) return;
		try {
			markSelectedTab(sheetDoc(pkg, one.part), at === index);
		} catch {
			// A sheet that is not a worksheet, as a chart sheet, has no view of cells to mark.
		}
	});
}

/** Changes the number of every name that belongs to one sheet, as sheets moved; a name whose sheet is gone (`null`) goes with it. Only where the file numbers them. */
function renumberLocalSheets(pkg: DocxPackage, change: (old: number) => number | null): void {
	const workbook = pkg.xml(WORKBOOK);
	const holder = workbook ? childIn(rootOf(workbook), M, 'definedNames') : null;
	if (!holder) return;
	for (const one of elementsIn(holder, M, 'definedName')) {
		const written = one.getAttribute('localSheetId');
		if (written === null) continue;
		const next = change(Number(written));
		if (next === null) one.parentNode?.removeChild(one);
		else one.setAttribute('localSheetId', String(next));
	}
	if (childrenIn(holder, M, 'definedName').length === 0) holder.parentNode?.removeChild(holder);
}

/** Moves the number of the tab the workbook opens at, when the file writes one. */
function moveActiveTab(pkg: DocxPackage, change: (old: number) => number): void {
	const workbook = pkg.xml(WORKBOOK);
	const view = workbook ? childIn(childIn(rootOf(workbook), M, 'bookViews'), M, 'workbookView') : null;
	if (view?.getAttribute('activeTab') !== null && view) view.setAttribute('activeTab', String(change(activeSheetIndex(pkg))));
}

/** The content type a part is declared with by its own name; null when it has none. */
function overrideFor(pkg: DocxPackage, part: string): string | null {
	const doc = pkg.xml('[Content_Types].xml');
	return doc ? (childrenIn(rootOf(doc), CONTENT_TYPES, 'Override').find((one) => one.getAttribute('PartName') === `/${part}`)?.getAttribute('ContentType') ?? null) : null;
}

/** A name for a part beside another: `drawing2.xml` for `drawing1.xml`. */
function spareName(pkg: DocxPackage, beside: string): string {
	const cut = beside.lastIndexOf('/');
	const name = beside.slice(cut + 1);
	return pkg.unusedName(beside.slice(0, cut), name.replace(/\.[^.]*$/, '').replace(/\d+$/, ''), name.slice(name.lastIndexOf('.') + 1));
}

/** Copies a part and everything it leads to, under names of their own, keeping the ids of the relationships between them. */
function copyTree(pkg: DocxPackage, from: string, to: string, made: Map<string, string>): void {
	made.set(from, to);
	const bytes = pkg.bytesOf(from);
	if (!bytes) throw new AppError('format-mismatch', `包缺少部件 ${from}`);
	pkg.add(to, bytes.slice());
	const type = overrideFor(pkg, from);
	if (type) pkg.declareContentType({ partName: to, contentType: type });
	const relationships = pkg.relationships(from);
	if (childrenIn(relationships.documentElement, RELATIONSHIP, 'Relationship').length === 0) return;
	const copy = parseXml(serializeXml(relationships), `${from} 的关系`);
	for (const one of childrenIn(rootOf(copy), RELATIONSHIP, 'Relationship')) {
		if (one.getAttribute('TargetMode') === 'External') continue;
		const target = joinPart(from, one.getAttribute('Target') ?? '');
		let next = made.get(target);
		if (!next) {
			if (!pkg.has(target)) throw new AppError('format-mismatch', `部件 ${from} 的关系指向不存在的部件 ${target}`);
			next = spareName(pkg, target);
			copyTree(pkg, target, next, made);
		}
		one.setAttribute('Target', relativePart(to, next));
	}
	pkg.setText(relsOf(to), serializeXml(copy));
}

/** The relationship targets of a part, as the parts they lead to. The package's own relationships lead from its root. */
function targetsOf(pkg: DocxPackage, part: string): string[] {
	if (!isXmlPart(part) || !pkg.has(part)) return [];
	const base = part === '_rels/.rels' ? '' : part;
	return childrenIn(pkg.relationships(part).documentElement, RELATIONSHIP, 'Relationship')
		.filter((one) => one.getAttribute('TargetMode') !== 'External')
		.map((one) => joinPart(base, one.getAttribute('Target') ?? ''));
}

/** The chart parts among some parts: those whose root is a chart's space. */
function chartDocs(pkg: DocxPackage, parts: string[]): XmlDocument[] {
	const out: XmlDocument[] = [];
	for (const part of parts) {
		if (!isXmlPart(part) || !pkg.has(part)) continue;
		const doc = pkg.xml(part);
		if (doc?.documentElement?.namespaceURI === CHART && doc.documentElement.localName === 'chartSpace') out.push(doc);
	}
	return out;
}

/** Writes again what every chart takes from cells: the formulas of its series, its categories and its title. */
function rewriteCharts(docs: XmlDocument[], change: (formula: string) => string): void {
	for (const doc of docs) {
		for (const one of elementsIn(doc, CHART, 'f')) {
			const text = one.textContent ?? '';
			if (text !== '') one.textContent = change(text);
		}
	}
}

/** The parts a part reaches through its relationships, and those they reach. */
export function partsBelow(pkg: DocxPackage, part: string): string[] {
	const seen = new Set<string>([part]);
	const queue = [part];
	while (queue.length > 0) {
		const one = queue.pop() ?? '';
		for (const target of targetsOf(pkg, one)) {
			if (!seen.has(target)) {
				seen.add(target);
				queue.push(target);
			}
		}
	}
	return [...seen].filter((one) => one !== part);
}

/** A new worksheet's part: empty, with the row height and the column width the workbook's first worksheet is written with. */
function newSheetPart(pkg: DocxPackage): string {
	const part = pkg.unusedName('xl/worksheets', 'sheet', 'xml');
	pkg.setText(
		part,
		`<worksheet xmlns="${M}" xmlns:r="${NS.r}"><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/><sheetData/></worksheet>`,
	);
	const doc = sheetDoc(pkg, part);
	const format = childIn(rootOf(doc), M, 'sheetFormatPr');
	for (const one of sheetsOf(pkg)) {
		if (one.part === part || !format) continue;
		const found = elementsIn(pkg.xml(one.part)?.documentElement ?? null, M, 'sheetFormatPr')[0];
		if (!found) continue;
		for (let index = 0; index < found.attributes.length; index++) {
			const item = found.attributes.item(index);
			// What the sheet says of itself, not what a particular version of Excel added to it.
			if (item && item.namespaceURI === null) format.setAttribute(item.name, item.value);
		}
		break;
	}
	return part;
}

const unusedSheetId = (entries: SheetEntry[]): number => entries.reduce((largest, one) => Math.max(largest, one.id), 0) + 1;

/** Puts the element of a sheet into the workbook's list at a place in it, with a relationship to its part. */
function addSheetElement(pkg: DocxPackage, workbook: XmlDocument, entry: { name: string; part: string; id: number }, at: number): void {
	const relationship = pkg.addRelationship(WORKBOOK, WORKSHEET_RELATIONSHIP, relativePart(WORKBOOK, entry.part));
	const list = childIn(rootOf(workbook), M, 'sheets') ?? workbookElement(workbook, 'sheets');
	// Taken before the sheet is in the list, so that it is never the one it is put in front of.
	const next = sheetElements(workbook)[at] ?? null;
	const sheet = appendTo(workbook, list, '', M, 'sheet');
	sheet.setAttribute('sheetId', String(entry.id));
	sheet.setAttribute('name', entry.name);
	sheet.setAttributeNS(NS.r, 'r:id', relationship);
	list.insertBefore(sheet, next);
}

/** Writes the workbook's sheets into the document's properties, where the file keeps their count and titles. */
function refreshTitles(pkg: DocxPackage): void {
	const part = 'docProps/app.xml';
	const doc = pkg.has(part) ? pkg.xml(part) : null;
	if (!doc) return;
	const pairs = childIn(doc.documentElement, PROPERTIES, 'HeadingPairs');
	const titles = childIn(doc.documentElement, PROPERTIES, 'TitlesOfParts');
	const counts = pairs ? elementsIn(pairs, VT, 'i4') : [];
	const labels = pairs ? elementsIn(pairs, VT, 'lpstr') : [];
	const vector = titles ? childIn(titles, VT, 'vector') : null;
	// The sheets are what the first pair counts, and their titles come before anything else listed.
	if (!titles || !vector || counts[0] === undefined || labels[0]?.textContent !== 'Worksheets') return;
	const names = sheetsOf(pkg).map((one) => one.name);
	counts[0].textContent = String(names.length);
	const listed = elementsIn(titles, VT, 'lpstr');
	names.forEach((name, at) => {
		if (listed[at]) listed[at].textContent = name;
		else vector.appendChild(appendTo(doc, vector, 'vt', VT, 'lpstr')).textContent = name;
	});
	for (const one of listed.slice(names.length)) one.parentNode?.removeChild(one);
	vector.setAttribute('size', String(elementsIn(titles, VT, 'lpstr').length));
}

/** Adds an empty worksheet with a name, at a place in the workbook's order; the end of it when the place is beyond. */
export function insertSheet(pkg: DocxPackage, name: string, index: number): SheetEntry {
	const problem = sheetNameProblem(pkg, name);
	if (problem) throw new AppError('unsupported', problem);
	const entries = sheetsOf(pkg);
	const workbook = workbookOf(pkg);
	const at = Math.min(Math.max(index, 0), entries.length);
	const part = newSheetPart(pkg);
	pkg.declareContentType({ partName: part, contentType: WORKSHEET_TYPE });
	addSheetElement(pkg, workbook, { name, part, id: unusedSheetId(entries) }, at);
	renumberLocalSheets(pkg, (old) => (old >= at ? old + 1 : old));
	moveActiveTab(pkg, (old) => (old >= at ? old + 1 : old));
	refreshTitles(pkg);
	return sheetsOf(pkg)[at]!;
}

/** Copies a worksheet with everything on it — what it draws, its comments, its names — under a new name, at a place in the workbook's order. What the copy refers to by the old sheet's name still refers to the old sheet; a chart on the copy takes its data from the copy. */
export function copySheet(pkg: DocxPackage, from: string, name: string, index: number): SheetEntry {
	const problem = sheetNameProblem(pkg, name);
	if (problem) throw new AppError('unsupported', problem);
	const workbook = workbookOf(pkg);
	// Only a worksheet is copied; a chart sheet is not.
	const { entry: origin, index: source } = entryNamed(pkg, from);
	sheetDoc(pkg, origin.part);
	const entries = sheetsOf(pkg);
	const at = Math.min(Math.max(index, 0), entries.length);
	const part = pkg.unusedName('xl/worksheets', 'sheet', 'xml');
	const made = new Map<string, string>();
	copyTree(pkg, origin.part, part, made);
	const copy = sheetDoc(pkg, part);
	for (const sheetView of childrenIn(childIn(rootOf(copy), M, 'sheetViews'), M, 'sheetView')) sheetView.removeAttribute('tabSelected');
	addSheetElement(pkg, workbook, { name, part, id: unusedSheetId(entries) }, at);
	renumberLocalSheets(pkg, (old) => (old >= at ? old + 1 : old));
	moveActiveTab(pkg, (old) => (old >= at ? old + 1 : old));
	// The names of the sheet copied are the copy's too, and what they stood for on that sheet they stand for on the copy.
	for (const one of definedNamesOf(pkg).filter((it) => it.localSheet === (source >= at ? source + 1 : source))) {
		setDefinedName(pkg, one.name, renamedFormula(one.refersTo, from, name), at);
	}
	rewriteCharts(chartDocs(pkg, partsBelow(pkg, part)), (text) => renamedFormula(text, from, name));
	refreshTitles(pkg);
	return sheetsOf(pkg)[at]!;
}

/** Takes a sheet away with everything only it led to. The last sheet that is shown stays, and every reference to the sheet is left with nothing. */
export function deleteSheet(pkg: DocxPackage, name: string): void {
	const workbook = workbookOf(pkg);
	const { entry, index } = entryNamed(pkg, name);
	const entries = sheetsOf(pkg);
	if (entries.length === 1 || (entry.state === 'visible' && entries.filter((one) => one.state === 'visible').length <= 1)) throw new AppError('unsupported', LAST_SHEET_MESSAGE);
	sheetElements(workbook)[index]?.parentNode?.removeChild(sheetElements(workbook)[index]!);
	pkg.removeRelationship(WORKBOOK, entry.relationship);	if (pkg.has(relsOf(entry.part))) pkg.remove(relsOf(entry.part));
	pkg.remove(entry.part);
	pkg.undeclareContentType(entry.part);
	renumberLocalSheets(pkg, (old) => (old === index ? null : old > index ? old - 1 : old));
	moveActiveTab(pkg, (old) => (old > index ? old - 1 : Math.min(old, entries.length - 2)));
	rewriteDefinedNames(pkg, (text) => withoutSheet(text, name));
	for (const one of sheetsOf(pkg)) rewriteFormulas(sheetDoc(pkg, one.part), (text) => withoutSheet(text, name));
	rewriteCharts(chartDocs(pkg, [...pkg.parts.keys()]), (text) => withoutSheet(text, name));
	removeUnreferenced(pkg);
	refreshTitles(pkg);
	structureChanged(pkg);
}

/** Takes away every part no relationship reaches any more, with its content type. The package's own parts stay. */
function removeUnreferenced(pkg: DocxPackage): void {
	const reached = new Set<string>(['_rels/.rels', '[Content_Types].xml']);
	const queue = ['_rels/.rels'];
	while (queue.length > 0) {
		const part = queue.pop() ?? '';
		if (pkg.has(relsOf(part))) reached.add(relsOf(part));
		for (const target of targetsOf(pkg, part)) {
			if (!reached.has(target) && pkg.has(target)) {
				reached.add(target);
				queue.push(target);
			}
		}
	}
	// The workbook is what everything hangs from; it is never taken away, whatever was reached.
	const workbook = pkg.xml(WORKBOOK);
	if (workbook) reached.add(WORKBOOK);
	for (const part of [...pkg.parts.keys()]) {
		if (reached.has(part)) continue;
		pkg.remove(part);
		pkg.undeclareContentType(part);
	}
}

/** Gives a sheet another name, and writes every reference to it again: in the formulas of every sheet, in links inside the workbook, in the names, in charts and in what pivot tables read. */
export function renameSheet(pkg: DocxPackage, from: string, to: string): void {
	const problem = sheetNameProblem(pkg, to, from);
	if (problem) throw new AppError('unsupported', problem);
	const workbook = workbookOf(pkg);
	entryNamed(pkg, from);
	sheetElements(workbook).find((one) => one.getAttribute('name') === from)?.setAttribute('name', to);
	for (const one of sheetsOf(pkg)) {
		const doc = sheetDoc(pkg, one.part);
		rewriteFormulas(doc, (text) => renamedFormula(text, from, to));
		for (const link of elementsIn(childIn(rootOf(doc), M, 'hyperlinks'), M, 'hyperlink')) {
			const location = link.getAttribute('location');
			if (location) link.setAttribute('location', renamedFormula(location, from, to));
		}
	}
	rewriteDefinedNames(pkg, (text) => renamedFormula(text, from, to));
	rewriteCharts(chartDocs(pkg, [...pkg.parts.keys()]), (text) => renamedFormula(text, from, to));
	for (const part of [...pkg.parts.keys()]) {
		const source = part.startsWith('xl/pivotCache/') && isXmlPart(part) ? elementsIn(pkg.xml(part)?.documentElement ?? null, M, 'worksheetSource') : [];
		for (const one of source) {
			if (one.getAttribute('sheet') === from) one.setAttribute('sheet', to);
		}
	}
	refreshTitles(pkg);
}

/** Moves a sheet to another place in the workbook's order. */
export function moveSheet(pkg: DocxPackage, name: string, toIndex: number): void {
	const workbook = workbookOf(pkg);
	entryNamed(pkg, name);
	const entries = sheetsOf(pkg);
	const index = entries.findIndex((one) => one.name === name);
	const to = Math.min(Math.max(toIndex, 0), entries.length - 1);
	if (to === index) return;
	const list = childIn(rootOf(workbook), M, 'sheets') ?? rootOf(workbook);
	const element = sheetElements(workbook)[index]!;
	list.removeChild(element);
	list.insertBefore(element, sheetElements(workbook)[to] ?? null);
	const place = (old: number): number => (old === index ? to : index < old && old <= to ? old - 1 : to <= old && old < index ? old + 1 : old);
	renumberLocalSheets(pkg, place);
	moveActiveTab(pkg, place);
	refreshTitles(pkg);
	structureChanged(pkg);
}

/** Shows a sheet, or hides it. The last sheet that is shown stays shown, and the workbook does not open at a hidden one. */
export function setSheetState(pkg: DocxPackage, name: string, state: SheetState): void {
	const workbook = workbookOf(pkg);
	const { entry, index } = entryNamed(pkg, name);
	const entries = sheetsOf(pkg);
	if (state !== 'visible' && entry.state === 'visible' && entries.filter((one) => one.state === 'visible').length <= 1) throw new AppError('unsupported', LAST_SHEET_MESSAGE);
	const element = sheetElements(workbook)[index]!;
	if (state === 'visible') element.removeAttribute('state');
	else element.setAttribute('state', state);
	orderAttributes(element, ['sheetId', 'name', 'state', 'r:id']);
	if (state !== 'visible' && activeSheetIndex(pkg) === index) {
		const first = entries.findIndex((one) => one.state === 'visible' && one.name !== name);
		activateSheet(pkg, Math.max(0, first));
	}
}

/** Whether the workbook's structure is protected, which keeps its sheets from being added, taken away, named again or moved. */
export function structureLocked(pkg: DocxPackage): boolean {
	const protection = childIn(pkg.xml(WORKBOOK)?.documentElement ?? null, M, 'workbookProtection');
	return protection !== null && ['1', 'true', 'on'].includes(protection.getAttribute('lockStructure') ?? '');
}

/** Why a name cannot be given to cells or a value; null when it can. */
export function definedNameProblem(name: string): string | null {
	if (name === '') return '名称不能为空';
	if (!/^[\p{L}_\\][\p{L}\p{N}_.\\]*$/u.test(name)) return '名称要以字母、下划线或反斜杠开头，只能包含字母、数字、下划线、点和反斜杠';
	if (/^\$?[A-Za-z]{1,3}\$?\d+$/.test(name) || /^R\d+C\d+$/i.test(name)) return '名称不能和单元格地址一样';
	if (/^(?:TRUE|FALSE)$/i.test(name)) return '名称不能是 TRUE 或 FALSE';
	return null;
}

/** What a name stands for, as the file writes it: without a leading `=`, its quotes closed and its brackets balanced, and a reference without a sheet read as the sheet `home`. */
function checkedRefersTo(refersTo: string, home: string | null): string {
	const text = checkedFormula(refersTo.trim().replace(/^=/, ''));
	let depth = 0;
	for (const character of text) {
		if (character === '(') depth += 1;
		if (character === ')' && (depth -= 1) < 0) break;
	}
	if (depth !== 0) throw new AppError('unsupported', '名称里的括号没有闭合');
	const tokens = read(text);
	const holds = tokens.some((one) => one.kind === 'ref') || /^(?:[-+]?\d+(?:\.\d+)?|"(?:[^"]|"")*"|TRUE|FALSE)$/i.test(text) || /[A-Z_][A-Z0-9_.]*\s*\(/i.test(text);
	if (!holds) throw new AppError('unsupported', '名称要指向单元格、区域或一个值');
	if (home === null) return text;
	return tokens
		.map((one) => (one.kind === 'text' ? one.text : one.reference.sheet === null ? writeReference({ ...one.reference, sheet: home }) : writeReference(one.reference)))
		.join('');
}

/** Gives the workbook a name for cells or a value. A name of one sheet is told by `localSheet` which sheet it is of, `null` for the whole workbook; a name of the same kind is replaced. */
export function setDefinedName(pkg: DocxPackage, name: string, refersTo: string, localSheet: number | null): void {
	const problem = definedNameProblem(name);
	if (problem) throw new AppError('unsupported', problem);
	const sheets = sheetsOf(pkg);
	if (localSheet !== null && (localSheet < 0 || localSheet >= sheets.length)) throw new AppError('unsupported', '没有这张工作表');
	const workbook = workbookOf(pkg);
	const text = checkedRefersTo(refersTo, localSheet === null ? null : sheets[localSheet]!.name);
	removeDefinedName(pkg, name, localSheet);
	const holder = workbookElement(workbook, 'definedNames');
	const element = appendTo(workbook, holder, '', M, 'definedName');
	element.setAttribute('name', name);
	if (localSheet !== null) element.setAttribute('localSheetId', String(localSheet));
	element.textContent = text;
}

/** Takes a name away from the workbook. */
export function removeDefinedName(pkg: DocxPackage, name: string, localSheet: number | null): void {
	const workbook = pkg.xml(WORKBOOK);
	const holder = workbook ? childIn(rootOf(workbook), M, 'definedNames') : null;
	if (!holder) return;
	for (const one of elementsIn(holder, M, 'definedName')) {
		const written = one.getAttribute('localSheetId');
		if (one.getAttribute('name') === name && (written === null ? null : Number(written)) === localSheet) one.parentNode?.removeChild(one);
	}
	if (childrenIn(holder, M, 'definedName').length === 0) holder.parentNode?.removeChild(holder);
}

/** Whether a worksheet is protected, which keeps its cells from changing in the ways it does not allow. */
export function sheetLocked(doc: XmlDocument): boolean {
	return childIn(rootOf(doc), M, 'sheetProtection') !== null;
}

export type { DefinedName, SheetEntry, SheetState };
