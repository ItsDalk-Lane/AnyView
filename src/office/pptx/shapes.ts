/**
 * The objects of a slide as the file holds them: where each stands and how it is turned, the groups they are put in and taken out of, copies of
 * them, and what is set in their own parts — bullets and the spacing of the lines of a text, the see-through of a fill, the crop of a picture,
 * a picture replaced by another, cells of a table merged. The editor selects, moves and resizes a single object, and sets its fill, its outline
 * and its order; the rest is done here, on the package, as a tree — nothing is found by matching the text of a whole part.
 */
import { AppError } from '../../core/contracts';
import { NS, type DocxPackage, type XmlElement, type XmlDocument, appendTo, childIn, childrenIn, declare, everyElement, joinPart, prependTo, relsOf, relativePart } from '../docx/package';
import { PPT, presentationPartOf, reachedFrom } from './slides';
import { removeEffectsOfIn } from './timing';

const RELATIONSHIP = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const CHART_CONTENT_TYPE = 'application/vnd.openxmlformats-drawingml.chart+xml';
const P = PPT.p;
const A = PPT.a;
/** The turn of a degree, as the file counts it. */
const UNITS_PER_DEGREE = 60_000;
/** How far a copy is put from what it is a copy of, in EMU: about 0.7 cm down and to the right, as PowerPoint puts one. */
const COPY_STEP = 256_000;
/** The folders whose parts an object alone may lead to. What nothing leads to in them goes with the object that led to it. */
const OWNED_FOLDERS = ['ppt/media/', 'ppt/charts/', 'ppt/embeddings/'];

/** An object of a slide as its tree holds it at the top. */
export type ShapeRecord = {
	/** The id the file gives the object on its slide. */
	id: number;
	kind: 'shape' | 'picture' | 'group' | 'table' | 'chart' | 'other';
	name: string;
	/** In EMU, as the object's own transform says; a group's are its own, not its objects'. */
	x: number;
	y: number;
	width: number;
	height: number;
	/** Clockwise, from 0 to under 360. */
	rotationDeg: number;
	/** Whether the object is turned over left to right, and top to bottom, about its own centre. */
	flipH: boolean;
	flipV: boolean;
	/** The text of the object, a line for each paragraph; empty for what has none. */
	text: string;
};

/** What an object's transform says of it. */
export type Box = { x: number; y: number; width: number; height: number; rotationDeg: number; flipH: boolean; flipV: boolean };

const isObject = (one: XmlElement): boolean => one.namespaceURI === P && one.localName !== null && ['sp', 'pic', 'graphicFrame', 'grpSp'].includes(one.localName);

/** The tree of objects of a slide part; null when the part is no slide. */
function treeOf(pkg: DocxPackage, part: string): XmlElement | null {
	const doc = pkg.xml(part);
	const root = doc ? doc.documentElement : null;
	if (!root || root.namespaceURI !== P || root.localName !== 'sld') return null;
	return childIn(childIn(root, P, 'cSld'), P, 'spTree');
}

/** The objects a slide's tree holds at its top, in their order. */
function topObjects(tree: XmlElement): XmlElement[] {
	const out: XmlElement[] = [];
	for (let index = 0; index < tree.childNodes.length; index++) {
		const node = tree.childNodes.item(index);
		if (node && node.nodeType === 1 && isObject(node as XmlElement)) out.push(node as XmlElement);
	}
	return out;
}

/** The properties that name an object: its id, its name, and whether it may be grouped. */
function namingOf(one: XmlElement): XmlElement | null {
	for (const local of ['nvSpPr', 'nvPicPr', 'nvGraphicFramePr', 'nvGrpSpPr']) {
		const found = childIn(one, P, local);
		if (found) return childIn(found, P, 'cNvPr');
	}
	return null;
}

const idOf = (one: XmlElement): number | null => {
	const id = namingOf(one)?.getAttribute('id');
	return id ? Number(id) : null;
};

/** What an object is called in a message: its name, or its kind when it has none. */
const KIND_NAMES: Record<string, string> = { sp: '形状', pic: '图片', grpSp: '组合', graphicFrame: '图表或表格' };
const calledOf = (one: XmlElement): string => namingOf(one)?.getAttribute('name')?.trim() || KIND_NAMES[one.localName ?? ''] || one.localName || '';

/** Every object a slide has at the top of its tree with a number; most files have one, a file that numbers its objects wrongly may have more. */
function objectsWithId(pkg: DocxPackage, part: string, id: number): XmlElement[] {
	const tree = treeOf(pkg, part);
	return tree ? topObjects(tree).filter((each) => idOf(each) === id) : [];
}

/**
 * A number that is the number of more than one object on a slide. An operation told only the number could change any of them — a merge
 * meant for a table would come to a title that shares its number — so which ones share it is said, and the operation is refused.
 */
function sharedNumber(part: string, id: number, all: XmlElement[]): AppError {
	return new AppError(
		'unsupported',
		`幻灯片 ${part} 上有 ${all.length} 个对象的编号同为 ${id}（${all.map(calledOf).join('、')}），无法确定要改的是哪一个。这份文件的编号有重复，未做修改`,
	);
}

/** The object of a slide with an id; refuses when the slide has none such, or more than one. */
function objectWithId(pkg: DocxPackage, part: string, id: number): XmlElement {
	const all = objectsWithId(pkg, part, id);
	if (all.length > 1) throw sharedNumber(part, id, all);
	const one = all[0];
	if (!one) throw new AppError('unsupported', `幻灯片 ${part} 上没有编号为 ${id} 的对象`);
	return one;
}

/**
 * The objects of a slide with the numbers given, each one object, in the order of the numbers; a number given twice is asked for once.
 * A number no object has gives `missing`; one that more than one object has is refused, as something else might be changed by mistake.
 */
function namedObjects(pkg: DocxPackage, part: string, ids: number[], missing: string): XmlElement[] {
	const groups = [...new Set(ids)].map((id) => ({ id, all: objectsWithId(pkg, part, id) }));
	const shared = groups.find((one) => one.all.length > 1);
	if (shared) throw sharedNumber(part, shared.id, shared.all);
	if (groups.some((one) => one.all.length === 0)) throw new AppError('unsupported', missing);
	return groups.map((one) => one.all[0]!);
}

/** An object's transform, wherever its kind keeps it: in its shape properties, in its group's, or — for a frame holding a table or a chart — on the frame. */
export function xfrmOf(one: XmlElement): XmlElement | null {
	return childIn(childIn(one, P, 'spPr') ?? childIn(one, P, 'grpSpPr') ?? one, A, 'xfrm') ?? childIn(one, P, 'xfrm');
}

const numberIn = (one: XmlElement | null, name: string): number => Number(one?.getAttribute(name) ?? 0);
/** A turn as the file counts it, in degrees from 0 to under 360. */
const degrees = (units: number): number => ((units / UNITS_PER_DEGREE) % 360 + 360) % 360;

export function boxOf(one: XmlElement): Box {
	const xfrm = xfrmOf(one);
	const off = childIn(xfrm, A, 'off');
	const ext = childIn(xfrm, A, 'ext');
	return {
		x: numberIn(off, 'x'),
		y: numberIn(off, 'y'),
		width: numberIn(ext, 'cx'),
		height: numberIn(ext, 'cy'),
		rotationDeg: degrees(numberIn(xfrm, 'rot')),
		flipH: xfrm?.getAttribute('flipH') === '1',
		flipV: xfrm?.getAttribute('flipV') === '1',
	};
}

/** The transform of an object, made where its kind keeps it when it has none: first among a shape's properties, before what a frame shows. */
function xfrmToWrite(doc: XmlDocument, one: XmlElement): XmlElement {
	const owner = childIn(one, P, 'spPr') ?? childIn(one, P, 'grpSpPr');
	if (owner) return childIn(owner, A, 'xfrm') ?? prependTo(doc, owner, 'a', A, 'xfrm');
	const own = childIn(one, P, 'xfrm');
	if (own) return own;
	const made = doc.createElementNS(A, 'a:xfrm');
	const graphic = childIn(one, A, 'graphic');
	if (graphic) one.insertBefore(made, graphic);
	else one.appendChild(made);
	return made;
}

/** Writes where an object stands, how big it is and how it is turned; its child space, for a group, is left as it is. */
export function writeBox(doc: XmlDocument, one: XmlElement, box: Box): void {
	const xfrm = xfrmToWrite(doc, one);
	const off = childIn(xfrm, A, 'off') ?? appendTo(doc, xfrm, 'a', A, 'off');
	const ext = childIn(xfrm, A, 'ext') ?? appendTo(doc, xfrm, 'a', A, 'ext');
	off.setAttribute('x', String(Math.round(box.x)));
	off.setAttribute('y', String(Math.round(box.y)));
	ext.setAttribute('cx', String(Math.round(box.width)));
	ext.setAttribute('cy', String(Math.round(box.height)));
	// A turn of none is not written, as the file does not write what is the default.
	const turn = ((box.rotationDeg % 360) + 360) % 360;
	if (turn === 0) xfrm.removeAttribute('rot');
	else xfrm.setAttribute('rot', String(Math.round(turn * UNITS_PER_DEGREE)));
	if (box.flipH) xfrm.setAttribute('flipH', '1');
	else xfrm.removeAttribute('flipH');
	if (box.flipV) xfrm.setAttribute('flipV', '1');
	else xfrm.removeAttribute('flipV');
}

/** The room an object takes on the slide with its turn: its box turned is a box again, around the same centre. */
function roomOf(box: Box): { x: number; y: number; width: number; height: number } {
	if (box.rotationDeg % 180 === 0) return box;
	const turn = (box.rotationDeg * Math.PI) / 180;
	const width = Math.abs(box.width * Math.cos(turn)) + Math.abs(box.height * Math.sin(turn));
	const height = Math.abs(box.width * Math.sin(turn)) + Math.abs(box.height * Math.cos(turn));
	return { x: box.x + box.width / 2 - width / 2, y: box.y + box.height / 2 - height / 2, width, height };
}

/** The text of an object: its paragraphs, a line each — for a table, those of every cell in their order. */
function textOf(one: XmlElement): string {
	return Array.from(one.getElementsByTagNameNS(A, 'p'))
		.map((paragraph) => Array.from(paragraph.getElementsByTagNameNS(A, 't')).map((each) => each.textContent ?? '').join(''))
		.join('\n');
}

/** The objects of a slide at the top of its tree, in their order. */
export function shapesIn(pkg: DocxPackage, part: string): ShapeRecord[] {
	const tree = treeOf(pkg, part);
	if (!tree) throw new AppError('unsupported', `${part} 不是幻灯片部件`);
	return topObjects(tree).map((one) => {
		const box = boxOf(one);
		const graphic = childIn(childIn(one, A, 'graphic'), A, 'graphicData');
		const table = graphic ? childIn(graphic, A, 'tbl') : null;
		return {
			id: idOf(one) ?? 0,
			kind: one.localName === 'sp' ? 'shape' : one.localName === 'pic' ? 'picture' : one.localName === 'grpSp' ? 'group' : table ? 'table' : graphic?.getAttribute('uri')?.includes('chart') ? 'chart' : 'other',
			name: namingOf(one)?.getAttribute('name') ?? '',
			x: box.x,
			y: box.y,
			width: box.width,
			height: box.height,
			rotationDeg: box.rotationDeg,
			flipH: box.flipH,
			flipV: box.flipV,
			text: textOf(one),
		};
	});
}

/** An id no object of a slide has. */
function unusedId(tree: XmlElement): number {
	let highest = 0;
	for (const one of Array.from(tree.getElementsByTagNameNS(P, 'cNvPr'))) highest = Math.max(highest, Number(one.getAttribute('id') ?? 0));
	return highest + 1;
}

/** Turns an object by the degrees given, clockwise; its own turn is replaced, not added to. */
export function setRotationIn(pkg: DocxPackage, part: string, id: number, rotationDeg: number): void {
	const one = objectWithId(pkg, part, id);
	writeBox(pkg.xml(part)!, one, { ...boxOf(one), rotationDeg });
}

/**
 * Puts objects of a slide together in a group. The group takes the room its objects take, and each stands in it as it stood on the slide.
 * Gives the group's id. The objects are the ones named, and they must be at the top of the slide's tree: two at least.
 */
export function groupIn(pkg: DocxPackage, part: string, ids: number[]): number {
	const doc = pkg.xml(part);
	const tree = treeOf(pkg, part);
	if (!doc || !tree) throw new AppError('unsupported', `${part} 不是幻灯片部件`);
	const objects = namedObjects(pkg, part, ids, '至少选择两个幻灯片上的对象才能组合');
	if (objects.length < 2) throw new AppError('unsupported', '至少选择两个幻灯片上的对象才能组合');
	const rooms = objects.map((one) => roomOf(boxOf(one)));
	const x = Math.min(...rooms.map((one) => one.x));
	const y = Math.min(...rooms.map((one) => one.y));
	const width = Math.max(...rooms.map((one) => one.x + one.width)) - x;
	const height = Math.max(...rooms.map((one) => one.y + one.height)) - y;
	const group = doc.createElementNS(P, 'p:grpSp');
	const naming = appendTo(doc, group, 'p', P, 'nvGrpSpPr');
	const cnv = appendTo(doc, naming, 'p', P, 'cNvPr');
	cnv.setAttribute('id', String(unusedId(tree)));
	cnv.setAttribute('name', '组合');
	appendTo(doc, naming, 'p', P, 'cNvGrpSpPr');
	appendTo(doc, naming, 'p', P, 'nvPr');
	const props = appendTo(doc, group, 'p', P, 'grpSpPr');
	const xfrm = appendTo(doc, props, 'a', A, 'xfrm');
	for (const [local, values] of [['off', [x, y]], ['ext', [width, height]], ['chOff', [x, y]], ['chExt', [width, height]]] as const) {
		const one = appendTo(doc, xfrm, 'a', A, local);
		one.setAttribute(local === 'off' || local === 'chOff' ? 'x' : 'cx', String(Math.round(values[0])));
		one.setAttribute(local === 'off' || local === 'chOff' ? 'y' : 'cy', String(Math.round(values[1])));
	}
	// The group stands where the first of its objects stood, and holds them in their order.
	const first = objects[0]!;
	const after = first.nextSibling;
	for (const one of objects) group.appendChild(one);
	tree.insertBefore(group, after);
	return Number(cnv.getAttribute('id'));
}

/**
 * Takes a group apart: its objects go back to the top of the slide's tree, each where it stood on the slide — through the group's own scale,
 * its turns and its flips — with the group's turn added to its own and the group's flips to its own.
 */
export function ungroupIn(pkg: DocxPackage, part: string, groupId: number): number[] {
	const doc = pkg.xml(part);
	const tree = treeOf(pkg, part);
	// A group that shares its number with another object is not taken apart: which one was meant cannot be known.
	const numbered = tree ? objectsWithId(pkg, part, groupId) : [];
	if (numbered.length > 1) throw sharedNumber(part, groupId, numbered);
	const group = numbered[0]?.localName === 'grpSp' ? numbered[0] : undefined;
	if (!doc || !tree || !group) throw new AppError('unsupported', `幻灯片 ${part} 上没有编号为 ${groupId} 的组合`);
	const own = boxOf(group);
	const xfrm = xfrmOf(group)!;
	const childOff = childIn(xfrm, A, 'chOff');
	const childExt = childIn(xfrm, A, 'chExt');
	const from = { x: numberIn(childOff, 'x'), y: numberIn(childOff, 'y') };
	const scale = { x: own.width / (numberIn(childExt, 'cx') || 1), y: own.height / (numberIn(childExt, 'cy') || 1) };
	const centre = { x: own.x + own.width / 2, y: own.y + own.height / 2 };
	const turn = (own.rotationDeg * Math.PI) / 180;
	const after = group.nextSibling;
	const out: number[] = [];
	for (const child of topObjects(group)) {
		const box = boxOf(child);
		// The object's centre in the group's child space, then in the group's room on the slide.
		let x = own.x + (box.x + box.width / 2 - from.x) * scale.x;
		let y = own.y + (box.y + box.height / 2 - from.y) * scale.y;
		// The group's flips, about the group's centre, then its turn, about the same.
		if (own.flipH) x = 2 * centre.x - x;
		if (own.flipV) y = 2 * centre.y - y;
		if (own.rotationDeg !== 0) {
			const dx = x - centre.x;
			const dy = y - centre.y;
			x = centre.x + dx * Math.cos(turn) - dy * Math.sin(turn);
			y = centre.y + dx * Math.sin(turn) + dy * Math.cos(turn);
		}
		const width = box.width * scale.x;
		const height = box.height * scale.y;
		writeBox(doc, child, {
			x: x - width / 2,
			y: y - height / 2,
			width,
			height,
			rotationDeg: box.rotationDeg + own.rotationDeg,
			flipH: box.flipH !== own.flipH,
			flipV: box.flipV !== own.flipV,
		});
		tree.insertBefore(child, after);
		out.push(idOf(child) ?? 0);
	}
	tree.removeChild(group);
	return out;
}

/** Whether a relationship of a slide leads to a chart, which a copy of what shows it needs a copy of its own. */
const isChartRelationship = (type: string): boolean => type === `${RELATIONSHIP}/chart`;

/** The relationship attributes by which an object names a part: the picture it shows, the chart it draws from, the workbook it embeds, the link it follows. */
const PART_ATTRIBUTES = new Set(['embed', 'id', 'link']);

/**
 * Makes what an object names lead to the same thing for the copy of it on the slide the copy goes to: a picture, a link or anything else
 * shared is led to by the relationship that slide has to it already — or by a new one; a chart gets a chart part of its own, with what it
 * embeds shared from where the charts' folder sees it.
 */
function leadTheCopy(pkg: DocxPackage, copy: XmlElement, from: string, to: string): void {
	for (const element of everyElement(copy)) {
		for (const attribute of Array.from(element.attributes)) {
			if (attribute.namespaceURI !== NS.r || !PART_ATTRIBUTES.has(attribute.localName ?? '')) continue;
			const relation = pkg.relationship(from, attribute.value);
			const type = relation?.getAttribute('Type') ?? '';
			const written = relation?.getAttribute('Target') ?? '';
			if (!relation || !written) continue;
			const outside = relation.getAttribute('TargetMode') === 'External';
			const shared = outside ? written : joinPart(from, written);
			if (!outside && isChartRelationship(type)) {
				// A chart of the copy's own, with the workbook it embeds shared.
				const made = pkg.unusedName('ppt/charts', 'chart', 'xml');
				pkg.add(made, pkg.bytesOf(shared) ?? new Uint8Array());
				if (pkg.has(relsOf(shared))) pkg.add(relsOf(made), pkg.bytesOf(relsOf(shared))!);
				pkg.declareContentType({ partName: made, contentType: CHART_CONTENT_TYPE });
				attribute.value = pkg.addRelationship(to, type, relativePart(to, made));
				continue;
			}
			const leads = (target: string): boolean => (outside ? target === shared : joinPart(to, target) === shared);
			const existing = pkg.relationshipsOfType(to, type).find((one) => leads(one.target));
			attribute.value = existing?.id ?? pkg.addRelationship(to, type, outside ? written : relativePart(to, shared), outside ? 'External' : undefined);
		}
	}
}

/** Numbers a copy and what it holds within it, each with an id of its own counting from the first, and names the copy as one. Gives how many ids it took. */
function numberCopy(copy: XmlElement, first: number): number {
	const naming = namingOf(copy);
	if (naming) naming.setAttribute('name', `${naming.getAttribute('name') ?? ''} 副本`);
	let taken = 0;
	for (const each of Array.from(copy.getElementsByTagNameNS(P, 'cNvPr'))) each.setAttribute('id', String(first + taken++));
	return taken;
}

/**
 * Copies objects of a slide: each copy is put a step down and to the right of what it copies, with an id of its own and a name that says it is a
 * copy, right after it. A picture shares its picture part; a chart gets a chart part of its own, with what it embeds shared. Gives the copies' ids.
 */
export function duplicateIn(pkg: DocxPackage, part: string, ids: number[]): number[] {
	const doc = pkg.xml(part);
	const tree = treeOf(pkg, part);
	if (!doc || !tree) throw new AppError('unsupported', `${part} 不是幻灯片部件`);
	const objects = namedObjects(pkg, part, ids, '要复制的对象不在幻灯片上');
	const out: number[] = [];
	// Ids count on from the highest the slide has, each copy taking as many as it names.
	let next = unusedId(tree);
	for (const one of objects) {
		const copy = one.cloneNode(true) as XmlElement;
		next += numberCopy(copy, next);
		const box = boxOf(copy);
		writeBox(doc, copy, { ...box, x: box.x + COPY_STEP, y: box.y + COPY_STEP });
		leadTheCopy(pkg, copy, part, part);
		tree.insertBefore(copy, one.nextSibling);
		out.push(idOf(copy) ?? 0);
	}
	return out;
}

/**
 * Copies objects of one slide onto another, as a paste does: each with an id of its own on the slide it goes to, `steps` steps down and to the
 * right of where it stood — one paste after another lands each further along — at the top of that slide's order of objects. What they name
 * is made to lead there as a copy's does. Gives the copies' ids.
 */
export function pasteInto(pkg: DocxPackage, from: string, to: string, ids: number[], steps = 1): number[] {
	const source = treeOf(pkg, from);
	const doc = pkg.xml(to);
	const tree = treeOf(pkg, to);
	if (!source || !doc || !tree) throw new AppError('unsupported', '粘贴的目标不是幻灯片部件');
	const objects = namedObjects(pkg, from, ids, '要粘贴的对象已经不在幻灯片上');
	if (objects.length === 0) throw new AppError('unsupported', '要粘贴的对象已经不在幻灯片上');
	const out: number[] = [];
	let next = unusedId(tree);
	for (const one of objects) {
		const copy = doc.importNode<XmlElement>(one, true);
		next += numberCopy(copy, next);
		const box = boxOf(copy);
		writeBox(doc, copy, { ...box, x: box.x + COPY_STEP * steps, y: box.y + COPY_STEP * steps });
		leadTheCopy(pkg, copy, from, to);
		tree.appendChild(copy);
		out.push(idOf(copy) ?? 0);
	}
	return out;
}

/** The paragraphs of an object's text. */
function paragraphsOf(one: XmlElement): XmlElement[] {
	const body = childIn(one, P, 'txBody');
	return body ? childrenIn(body, A, 'p') : [];
}

/** The properties of a paragraph, made as its first child when it has none. */
function propertiesOf(doc: XmlDocument, paragraph: XmlElement): XmlElement {
	return childIn(paragraph, A, 'pPr') ?? prependProperties(doc, paragraph);
}

function prependProperties(doc: XmlDocument, paragraph: XmlElement): XmlElement {
	declare(doc, 'a', A);
	const made = doc.createElementNS(A, 'a:pPr');
	paragraph.insertBefore(made, paragraph.firstChild);
	return made;
}

/** The kinds of bullets a paragraph may have. */
export type Bullet = 'none' | 'dot' | 'dash' | 'number';

/**
 * Sets the bullet of every paragraph of an object's text. A paragraph with a bullet is indented by the bullet's width, as PowerPoint lays a list:
 * the text at 342900 EMU from the box's edge, the bullet hanging before it.
 */
export function setBulletIn(pkg: DocxPackage, part: string, id: number, bullet: Bullet): void {
	const doc = pkg.xml(part)!;
	for (const paragraph of paragraphsOf(objectWithId(pkg, part, id))) {
		const props = propertiesOf(doc, paragraph);
		for (const one of childrenIn(props, A, 'buNone').concat(childrenIn(props, A, 'buChar'), childrenIn(props, A, 'buAutoNum'))) props.removeChild(one);
		if (bullet === 'none') {
			props.removeAttribute('marL');
			props.removeAttribute('indent');
			// `buNone` stands where any bullet would: before the tab stops and the paragraph's own run properties.
			const before = childrenIn(props, A, 'tabLst')[0] ?? childrenIn(props, A, 'defRPr')[0] ?? childrenIn(props, A, 'extLst')[0] ?? null;
			props.insertBefore(appendTo(doc, props, 'a', A, 'buNone'), before);
			continue;
		}
		props.setAttribute('marL', '342900');
		props.setAttribute('indent', '-342900');
		const before = childrenIn(props, A, 'tabLst')[0] ?? childrenIn(props, A, 'defRPr')[0] ?? childrenIn(props, A, 'extLst')[0] ?? null;
		const made = bullet === 'number' ? appendTo(doc, props, 'a', A, 'buAutoNum') : appendTo(doc, props, 'a', A, 'buChar');
		if (bullet === 'number') made.setAttribute('type', 'arabicPeriod');
		else made.setAttribute('char', bullet === 'dot' ? '•' : '–');
		props.insertBefore(made, before);
	}
}

/** Sets the spacing of the lines of every paragraph of an object's text, as a percentage of a line; null leaves it to the defaults. */
export function setLineSpacingIn(pkg: DocxPackage, part: string, id: number, percent: number | null): void {
	const doc = pkg.xml(part)!;
	for (const paragraph of paragraphsOf(objectWithId(pkg, part, id))) {
		const props = propertiesOf(doc, paragraph);
		const existing = childIn(props, A, 'lnSpc');
		if (percent === null) {
			if (existing) props.removeChild(existing);
			continue;
		}
		// The spacing of lines comes first among a paragraph's properties.
		const made = existing ?? prependTo(doc, props, 'a', A, 'lnSpc');
		const by = childIn(made, A, 'spcPct') ?? appendTo(doc, made, 'a', A, 'spcPct');
		by.setAttribute('val', String(Math.round(percent * 1000)));
	}
}

/**
 * Sets how see-through the fill of an object is, as a percentage of it that shows: 100 is solid. Null takes the setting away. Only a fill of a
 * plain or a theme colour can be made see-through; an object with another fill refuses.
 */
export function setFillAlphaIn(pkg: DocxPackage, part: string, id: number, percent: number | null): void {
	const one = objectWithId(pkg, part, id);
	const doc = pkg.xml(part)!;
	const fill = childIn(childIn(one, P, 'spPr'), A, 'solidFill');
	const colour = fill ? (childIn(fill, A, 'srgbClr') ?? childIn(fill, A, 'schemeClr')) : null;
	if (!colour) throw new AppError('unsupported', '这个对象没有可以设透明度的纯色填充');
	const alpha = childIn(colour, A, 'alpha');
	if (percent === null) {
		if (alpha) colour.removeChild(alpha);
		return;
	}
	const made = alpha ?? appendTo(doc, colour, 'a', A, 'alpha');
	made.setAttribute('val', String(Math.round(Math.max(0, Math.min(100, percent)) * 1000)));
}

/** How much of each side of a picture is cut off, in percent of the picture. */
export type Crop = { left: number; top: number; right: number; bottom: number };

/** Cuts the sides off a picture: the picture keeps its box, and shows less of itself in it. */
export function cropPictureIn(pkg: DocxPackage, part: string, id: number, crop: Crop): void {
	const one = objectWithId(pkg, part, id);
	if (one.localName !== 'pic') throw new AppError('unsupported', '这个对象不是图片');
	const doc = pkg.xml(part)!;
	const fill = childIn(one, P, 'blipFill');
	if (!fill) throw new AppError('unsupported', '图片没有它的填充');
	const rect = childIn(fill, A, 'srcRect') ?? afterBlip(doc, fill);
	for (const [side, attribute] of [['left', 'l'], ['top', 't'], ['right', 'r'], ['bottom', 'b']] as const) {
		const value = Math.max(0, Math.min(100, crop[side]));
		if (value === 0) rect.removeAttribute(attribute);
		else rect.setAttribute(attribute, String(Math.round(value * 1000)));
	}
}

/** The crop of a picture, where its fill keeps it: before the stretch of it. */
function afterBlip(doc: XmlDocument, fill: XmlElement): XmlElement {
	declare(doc, 'a', A);
	const made = doc.createElementNS(A, 'a:srcRect');
	const blip = childIn(fill, A, 'blip');
	if (blip?.nextSibling) fill.insertBefore(made, blip.nextSibling);
	else fill.appendChild(made);
	return made;
}

/**
 * Shows another picture in the place of one: a part of its own is added for it, with its relationship, and the picture names that instead of
 * what it showed; its box stays, and a crop it had is let go.
 */
export function replacePictureIn(pkg: DocxPackage, part: string, id: number, bytes: Uint8Array, contentType: string): void {
	const one = objectWithId(pkg, part, id);
	if (one.localName !== 'pic') throw new AppError('unsupported', '这个对象不是图片');
	const extension = contentType === 'image/jpeg' ? 'jpeg' : contentType === 'image/gif' ? 'gif' : contentType === 'image/bmp' ? 'bmp' : contentType === 'image/webp' ? 'webp' : 'png';
	const media = pkg.unusedName('ppt/media', 'image', extension);
	pkg.add(media, bytes);
	pkg.declareContentType({ extension, contentType });
	const relation = pkg.addRelationship(part, `${RELATIONSHIP}/image`, relativePart(part, media));
	const blip = childIn(childIn(one, P, 'blipFill'), A, 'blip');
	if (!blip) throw new AppError('unsupported', '图片没有它的填充');
	blip.setAttributeNS(NS.r, 'r:embed', relation);
	const crop = childIn(childIn(one, P, 'blipFill'), A, 'srcRect');
	if (crop) crop.parentNode?.removeChild(crop);
}

/** Where a cell of a table is, from 0. */
export type Cell = { row: number; column: number };

/** The table an object of a slide shows; refuses when it shows none. */
function tableOf(pkg: DocxPackage, part: string, id: number): XmlElement {
	const one = objectWithId(pkg, part, id);
	const table = childIn(childIn(childIn(one, A, 'graphic'), A, 'graphicData'), A, 'tbl');
	if (!table) throw new AppError('unsupported', '这个对象不是表格');
	return table;
}

/**
 * Merges the cells of a table from one to another, a rectangle, as PowerPoint keeps a merge: what each held goes on in the cell that remains,
 * a paragraph after the others, and that cell spans the columns of the rectangle — and its rows, when there are more than one. The cells to the
 * right of it, within the rectangle, are let go; under it, one empty cell a row stays to mark where the merge reaches.
 */
export function mergeCellsIn(pkg: DocxPackage, part: string, id: number, first: Cell, last: Cell): void {
	const table = tableOf(pkg, part, id);
	const doc = pkg.xml(part)!;
	const from = { row: Math.min(first.row, last.row), column: Math.min(first.column, last.column) };
	const to = { row: Math.max(first.row, last.row), column: Math.max(first.column, last.column) };
	const rows = childrenIn(table, A, 'tr');
	if (to.row >= rows.length) throw new AppError('unsupported', '表格没有这么多行');
	// Cells are counted with what each spans, as the grid counts them.
	const cellsOf = (row: XmlElement): Array<{ cell: XmlElement; column: number; span: number }> => {
		const out: Array<{ cell: XmlElement; column: number; span: number }> = [];
		let column = 0;
		for (const cell of childrenIn(row, A, 'tc')) {
			const span = Number(cell.getAttribute('gridSpan') ?? 1);
			out.push({ cell, column, span });
			column += span;
		}
		return out;
	};
	const kept = cellsOf(rows[from.row]!).find((one) => one.column === from.column)?.cell;
	if (!kept) throw new AppError('unsupported', '表格没有这个单元格');
	const columns = to.column - from.column + 1;
	const keptBody = childIn(kept, A, 'txBody') ?? appendTo(doc, kept, 'a', A, 'txBody');
	// What a cell holds goes on in the cell that remains, when it holds anything.
	const take = (cell: XmlElement): void => {
		for (const paragraph of childrenIn(childIn(cell, A, 'txBody'), A, 'p')) {
			if (paragraph.textContent !== '') keptBody.appendChild(paragraph.cloneNode(true));
		}
	};
	for (const [index, row] of rows.entries()) {
		if (index < from.row || index > to.row) continue;
		// The cell of this row that stands where the merge starts.
		const lead = cellsOf(row).find((one) => one.column === from.column)?.cell ?? null;
		for (const { cell, column, span } of cellsOf(row)) {
			if (cell === kept || column + span <= from.column || column > to.column) continue;
			take(cell);
			// Under the first row the cell stays, empty and marked as merged, so that the row keeps a cell for each column.
			if (index > from.row && cell === lead) {
				emptyCell(doc, cell);
				cell.setAttribute('gridSpan', String(columns));
				cell.setAttribute('vMerge', '1');
				cell.removeAttribute('rowSpan');
			} else row.removeChild(cell);
		}
	}
	// What the cell that remains spans is said of the cell itself, as the file says it.
	kept.setAttribute('gridSpan', String(columns));
	if (to.row > from.row) kept.setAttribute('rowSpan', String(to.row - from.row + 1));
	else kept.removeAttribute('rowSpan');
}

/** Empties a cell of what it said, leaving it one empty paragraph. */
function emptyCell(doc: XmlDocument, cell: XmlElement): void {
	const body = childIn(cell, A, 'txBody') ?? appendTo(doc, cell, 'a', A, 'txBody');
	for (const paragraph of childrenIn(body, A, 'p')) body.removeChild(paragraph);
	appendTo(doc, body, 'a', A, 'p');
}

/** The styles a table may be given: those PowerPoint names, by the ids it keeps for them. */
export const TABLE_STYLES = {
	none: null,
	plain: '{2D5ABB26-0587-4C30-8999-92F81FD0307C}',
	banded: '{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}',
	dark: '{3C2FFA5D-87B4-456A-9821-1D502468CF0F}',
} as const;
export type TableStyle = keyof typeof TABLE_STYLES;

/** Gives a table one of the styles PowerPoint keeps for tables, or none; the first row and the rows in turn are set off by the style where there is one. */
export function setTableStyleIn(pkg: DocxPackage, part: string, id: number, style: TableStyle): void {
	const table = tableOf(pkg, part, id);
	const doc = pkg.xml(part)!;
	const props = childIn(table, A, 'tblPr') ?? prependTo(doc, table, 'a', A, 'tblPr');
	const existing = childIn(props, A, 'tableStyleId');
	if (style === 'none') {
		if (existing) props.removeChild(existing);
		props.removeAttribute('firstRow');
		props.removeAttribute('bandRow');
		return;
	}
	const made = existing ?? appendTo(doc, props, 'a', A, 'tableStyleId');
	made.textContent = TABLE_STYLES[style];
	props.setAttribute('firstRow', '1');
	props.setAttribute('bandRow', '1');
}

/**
 * Takes objects away from a slide. A picture, a chart or a workbook that only they led to goes with them, with its own relationships and its
 * content type; what another object, a layout or another slide leads to as well stays, as does the relationship that leads to it. Gives the
 * ids of the objects taken away.
 */
export function removeShapesIn(pkg: DocxPackage, part: string, ids: number[]): number[] {
	const tree = treeOf(pkg, part);
	if (!tree) throw new AppError('unsupported', `${part} 不是幻灯片部件`);
	// Only what is named goes: an object that shares its number with another is not taken away with it by mistake.
	const objects = namedObjects(pkg, part, ids, '要删除的对象不在幻灯片上');
	// What the slide leads to, and no object on it names any more once these are gone.
	const orphaned: string[] = [];
	for (const one of objects) {
		const named = new Set<string>();
		for (const element of everyElement(one)) {
			for (const attribute of Array.from(element.attributes)) {
				if (attribute.namespaceURI === NS.r && PART_ATTRIBUTES.has(attribute.localName ?? '')) named.add(attribute.value);
			}
		}
		tree.removeChild(one);
		for (const relation of named) {
			// The notes and the layout are the slide's own: no object names them, so they are never let go here.
			if (stillNamed(tree, relation)) continue;
			const target = pkg.targetOf(part, relation);
			pkg.removeRelationship(part, relation);
			if (target) orphaned.push(target);
		}
	}
	// A part nothing leads to any more goes, with what it led to that nothing else does.
	const queue = [...orphaned];
	while (queue.length > 0) {
		const target = queue.shift()!;
		if (!OWNED_FOLDERS.some((folder) => target.startsWith(folder)) || !pkg.has(target) || reachedFrom(pkg, target)) continue;
		const own = pkg.relationshipsOfType(target, '').map((one) => pkg.targetOf(target, one.id)).filter((one): one is string => one !== null);
		if (pkg.has(relsOf(target))) pkg.remove(relsOf(target));
		pkg.remove(target);
		pkg.undeclareContentType(target);
		queue.push(...own);
	}
	// What moved the objects gone goes with them: an effect on nothing is no effect.
	removeEffectsOfIn(pkg, part, ids);
	return objects.map((one) => idOf(one) ?? 0);
}

/** Whether anything still on a slide names a relationship of the slide. */
function stillNamed(tree: XmlElement, relation: string): boolean {
	for (const element of everyElement(tree)) {
		for (const attribute of Array.from(element.attributes)) {
			if (attribute.namespaceURI === NS.r && PART_ATTRIBUTES.has(attribute.localName ?? '') && attribute.value === relation) return true;
		}
	}
	return false;
}

/** Where an object goes in the order of a slide's objects: the last of them is drawn over all the others. */
export type Order = 'front' | 'back' | 'forward' | 'backward';

/**
 * Moves objects in the order of a slide's objects: over all the others, under all of them, one place up or one place down — past the
 * objects that are not among them, so that what is moved keeps its own order and moves as a whole.
 */
export function reorderIn(pkg: DocxPackage, part: string, ids: number[], where: Order): void {
	const tree = treeOf(pkg, part);
	if (!tree) throw new AppError('unsupported', `${part} 不是幻灯片部件`);
	// Each number is one object on the slide: what shares a number with another is not moved.
	namedObjects(pkg, part, ids, '要改变层级的对象不在幻灯片上');
	const chosen = new Set(ids);
	const objects = topObjects(tree);
	if (where === 'front') {
		for (const one of objects) if (chosen.has(idOf(one) ?? -1)) tree.appendChild(one);
	} else if (where === 'back') {
		// Under the first of those not chosen, each in its own order; nothing moves when all are chosen.
		const under = objects.find((one) => !chosen.has(idOf(one) ?? -1)) ?? null;
		if (under) for (const one of objects) if (chosen.has(idOf(one) ?? -1)) tree.insertBefore(one, under);
	} else {
		// From the far end towards the near one, each chosen object changes places with the one beyond it that is not chosen.
		const down = where === 'forward';
		for (let at = down ? objects.length - 2 : 1; down ? at >= 0 : at < objects.length; down ? at-- : at++) {
			const one = objects[at]!;
			const other = objects[at + (down ? 1 : -1)]!;
			if (!chosen.has(idOf(one) ?? -1) || chosen.has(idOf(other) ?? -1)) continue;
			tree.insertBefore(down ? other : one, down ? one : other);
			objects[at] = other;
			objects[at + (down ? 1 : -1)] = one;
		}
	}
}

/**
 * Says what an object's text is, in paragraphs: every paragraph is written with the properties of the first one there were and of its first
 * run, so that the size, the colour and the bullet stay. An empty paragraph is left empty.
 */
export function setTextIn(pkg: DocxPackage, part: string, id: number, paragraphs: string[]): void {
	const one = objectWithId(pkg, part, id);
	const doc = pkg.xml(part)!;
	const body = childIn(one, P, 'txBody');
	if (!body) throw new AppError('unsupported', '这个对象没有可以写文字的地方');
	const old = childrenIn(body, A, 'p');
	const first = old[0] ?? null;
	const firstRun = first ? childIn(first, A, 'r') : null;
	const paragraphProps = first ? childIn(first, A, 'pPr')?.cloneNode(true) : null;
	const runProps = (firstRun ? childIn(firstRun, A, 'rPr') : childIn(first, A, 'endParaRPr'))?.cloneNode(true) ?? null;
	const endProps = childIn(first, A, 'endParaRPr')?.cloneNode(true) ?? runProps?.cloneNode(true) ?? null;
	for (const paragraph of old) body.removeChild(paragraph);
	for (const text of paragraphs.length > 0 ? paragraphs : ['']) {
		const paragraph = appendTo(doc, body, 'a', A, 'p');
		if (paragraphProps) paragraph.appendChild(paragraphProps.cloneNode(true));
		if (text !== '') {
			const run = appendTo(doc, paragraph, 'a', A, 'r');
			if (runProps) run.appendChild(runProps.cloneNode(true));
			appendTo(doc, run, 'a', A, 't').textContent = text;
		}
		if (endProps) paragraph.appendChild(endProps.cloneNode(true));
	}
}

/** The size of the slides as the presentation part says it, in EMU; zeros when it says nothing. */
export function slideSizeIn(pkg: DocxPackage): { width: number; height: number } {
	const size = childIn(pkg.xml(presentationPartOf(pkg))?.documentElement ?? null, P, 'sldSz');
	return { width: Number(size?.getAttribute('cx') ?? 0), height: Number(size?.getAttribute('cy') ?? 0) };
}
