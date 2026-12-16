/**
 * The masters of a presentation, the layouts each one has and the theme it leads to: the chain a slide hangs on, what a page inherits from
 * it and what it sets itself. The editor draws all of it — the background of a master, the style of a title, the objects a master keeps —
 * and writes a background, a colour or a size on a page of its own; it offers no way to change a master, a theme or a slide's layout, and
 * no way to take off a page what the page set itself. That is done here, on the package, as a tree — nothing is found by matching the text
 * of a whole part.
 */
import { AppError } from '../../core/contracts';
import { NS, type DocxPackage, type XmlElement, type XmlDocument, appendTo, childIn, childrenIn, elementsIn, joinPart, parseXml, relativePart, relsOf, rootOf } from '../docx/package';
import { LAYOUT_RELATIONSHIP, PPT, attrR, leadingTo, presentationPartOf, reading, relationsReading, slidesIn, targetOf } from './slides';
import { boxOf, writeBox } from './shapes';

const RELATIONSHIP = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const MASTER_RELATIONSHIP = `${RELATIONSHIP}/slideMaster`;
const THEME_RELATIONSHIP = `${RELATIONSHIP}/theme`;
const IMAGE_RELATIONSHIP = `${RELATIONSHIP}/image`;
const P = PPT.p;
const A = PPT.a;
/** The smallest number a master or a layout takes in the presentation's lists; slides take numbers below it. */
const FIRST_NUMBER = 2147483648;
const MASTER_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml';
const LAYOUT_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml';
/** What a picture part is called by what it holds. */
const PICTURE_TYPES: Record<string, string> = { 'image/png': 'png', 'image/jpeg': 'jpeg', 'image/jpg': 'jpeg', 'image/gif': 'gif', 'image/bmp': 'bmp', 'image/svg+xml': 'svg', 'image/tiff': 'tiff', 'image/webp': 'webp', 'image/x-emf': 'emf', 'image/x-wmf': 'wmf' };
const COLOUR = /^[0-9A-Fa-f]{6}$/;
type Kind = 'sldMaster' | 'sldLayout' | 'sld';
const KIND_NAME: Record<Kind, string> = { sldMaster: '母版', sldLayout: '幻灯片布局', sld: '幻灯片' };

/** What makes an object a placeholder: its type — a body when the file does not say — and, among those of one type, which one it is. */
export type Placeholder = { type: string; index: number | null };
/** Where an object stands on a slide, in EMU. */
export type Place = { x: number; y: number; width: number; height: number };
/** A placeholder of a master or a layout, by its id and its name; its place is null when it takes it from above. */
export type Holder = { id: number; name: string; placeholder: Placeholder; box: Place | null };
export type LayoutRecord = {
	part: string;
	/** The number the master's list gives it. */
	id: string;
	/** What the layout is called; null when it is not named. */
	name: string | null;
	/** The kind of layout it is, as its properties say; null when it does not say. */
	type: string | null;
	master: string;
	/** The slides that use it, in the order the presentation lists them. */
	slides: string[];
	holders: Holder[];
};
export type MasterRecord = {
	part: string;
	/** The number the presentation's list gives it. */
	id: string;
	name: string | null;
	theme: string | null;
	/** The colour the master is filled with, when its background is one colour; null when it is not. */
	background: string | null;
	/** The slides that use any of its layouts, in the order the presentation lists them. */
	slides: string[];
	holders: Holder[];
	layouts: LayoutRecord[];
};
/** A theme: its colours, and the fonts it gives titles and bodies, in Latin and for East Asian text. */
export type Theme = {
	part: string;
	name: string | null;
	/** By the names of the scheme — dk1, lt1, accent1 … — as `RRGGBB`. */
	colours: Record<string, string>;
	majorLatin: string | null;
	majorEastAsian: string | null;
	minorLatin: string | null;
	minorEastAsian: string | null;
};
/** A size, a colour and a font of text: the size in hundredths of a point, the colour as `RRGGBB`, the font by the name of its Latin face. */
export type TextStyle = { size: number | null; colour: string | null; font: string | null };
/** Where a value comes from: the page, its layout, its master, or the theme the master leads to. */
export type Source = 'page' | 'layout' | 'master' | 'theme';
export type Inheritance = {
	id: number;
	name: string;
	placeholder: Placeholder;
	text: string;
	/** Where the placeholder stands: what it takes, from wherever it takes it. */
	box: Place | null;
	boxFrom: Source | 'none';
	/** What the page sets itself; null when it sets none of these. */
	own: TextStyle | null;
	/** What it comes to when the page sets nothing, and where each of it comes from. */
	inherited: TextStyle & { sizeFrom: Source; colourFrom: Source; fontFrom: Source };
};
/** How a slide takes to another layout: what finds a placeholder there, and what is kept as an object of the page's own. */
export type LayoutChange = {
	layout: string;
	matched: Array<{ id: number; name: string; from: Placeholder; to: Placeholder }>;
	kept: Array<{ id: number; name: string; placeholder: Placeholder; box: Place | null; reason: string }>;
};
/** A master copied, with the layouts copied for it: each as the one it was copied from and the one made. */
export type MasterCopy = { master: string; id: string; layouts: Array<[string, string]> };

/** Refuses what the file cannot give, as the other changes of a deck are refused. */
function fail(condition: unknown, message: string): asserts condition {
	if (!condition) throw new AppError('unsupported', message);
}

/** The root of a part when it is of a kind — a master, a layout or a slide; null when it is not. */
function rootOfKind(pkg: DocxPackage, part: string, kind: Kind): XmlElement | null {
	const root = reading(pkg, part)?.documentElement ?? null;
	return root && root.namespaceURI === P && root.localName === kind ? root : null;
}
/** The part as a tree to change, refused when it is not of the kind or has no tree of objects. */
function partOfKind(pkg: DocxPackage, part: string, kind: Kind): { doc: XmlDocument; root: XmlElement; tree: XmlElement } {
	const doc = pkg.xml(part);
	const root = doc?.documentElement ?? null;
	fail(root && root.namespaceURI === P && root.localName === kind, `${part} 不是${KIND_NAME[kind]}部件`);
	const tree = childIn(childIn(root, P, 'cSld'), P, 'spTree');
	fail(tree, `${part} 没有对象树`);
	return { doc: doc!, root, tree };
}
const treeIn = (root: XmlElement | null): XmlElement | null => (root ? childIn(childIn(root, P, 'cSld'), P, 'spTree') : null);
/** Every child element of a node, in their order. */
const elementsUnder = (node: XmlElement | null): XmlElement[] => {
	const out: XmlElement[] = [];
	if (!node) return out;
	for (let index = 0; index < node.childNodes.length; index++) {
		const child = node.childNodes.item(index);
		if (child && child.nodeType === 1) out.push(child as XmlElement);
	}
	return out;
};

/** The objects at the top of the tree of a master, a layout or a slide. */
const objectsIn = (tree: XmlElement | null): XmlElement[] => elementsUnder(tree).filter((one) => one.namespaceURI === P && one.localName !== null && ['sp', 'pic', 'graphicFrame', 'grpSp'].includes(one.localName));
const namingOf = (one: XmlElement): XmlElement | null => {
	for (const local of ['nvSpPr', 'nvPicPr', 'nvGraphicFramePr', 'nvGrpSpPr']) {
		const found = childIn(one, P, local);
		if (found) return childIn(found, P, 'cNvPr');
	}
	return null;
};
const idOf = (one: XmlElement): number | null => {
	const id = namingOf(one)?.getAttribute('id');
	return id ? Number(id) : null;
};
const nameOf = (one: XmlElement): string => namingOf(one)?.getAttribute('name') ?? '';
const nvPrOf = (one: XmlElement | null): XmlElement | null => {
	for (const local of ['nvSpPr', 'nvPicPr', 'nvGraphicFramePr', 'nvGrpSpPr']) {
		const holder = childIn(one, P, local);
		const properties = holder ? childIn(holder, P, 'nvPr') : null;
		if (properties) return properties;
	}
	return null;
};
function placeholderOf(one: XmlElement): Placeholder | null {
	const ph = childIn(nvPrOf(one), P, 'ph');
	if (!ph) return null;
	const index = ph.getAttribute('idx');
	return { type: ph.getAttribute('type') || 'obj', index: index ? Number(index) : null };
}
/** Whether an object says where it stands by its own transform. */
const hasPlace = (one: XmlElement | null): one is XmlElement => one !== null && (childIn(childIn(one, P, 'spPr') ?? one, A, 'xfrm') !== null || childIn(one, P, 'xfrm') !== null);
/** Where an object stands by its own transform; null when it has none and takes it from above. */
function placeOf(one: XmlElement | null): Place | null {
	if (!hasPlace(one)) return null;
	const box = boxOf(one);
	return { x: box.x, y: box.y, width: box.width, height: box.height };
}
/** Whether a placeholder is one of the two kinds a title takes. */
const isTitle = (type: string): boolean => type === 'title' || type === 'ctrTitle';
/** Whether two placeholders stand in for each other: the titles do, and nothing else does. */
const ofSameKind = (one: Placeholder, other: Placeholder): boolean => one.type === other.type || (isTitle(one.type) && isTitle(other.type));
/** Whether two placeholders are the same one: of a kind that stands in for each other, and the same among its kind — an index the file does not write is the first. */
const samePlaceholder = (one: Placeholder, other: Placeholder): boolean => ofSameKind(one, other) && (one.index ?? 0) === (other.index ?? 0);
const placeholderName = (one: Placeholder): string => `${one.type} ${one.index ?? 0}`;

/** The placeholders of a tree, in their order. */
const holdersIn = (tree: XmlElement | null): Holder[] =>
	objectsIn(tree).flatMap((one) => {
		const placeholder = placeholderOf(one);
		return placeholder ? [{ id: idOf(one) ?? 0, name: nameOf(one), placeholder, box: placeOf(one) }] : [];
	});

/** The colour a background is filled with, when it is one colour; null when there is no background of its own or it is not one colour. */
const backgroundOf = (root: XmlElement | null): string | null => childIn(childIn(childIn(childIn(childIn(root, P, 'cSld'), P, 'bg'), P, 'bgPr'), A, 'solidFill'), A, 'srgbClr')?.getAttribute('val') ?? null;

/** The masters as the presentation lists them, each with its layouts, the slides that use them and its theme. */
export function mastersIn(pkg: DocxPackage): MasterRecord[] {
	const presentation = presentationPartOf(pkg);
	const relations = relationsReading(pkg, presentation);
	const root = reading(pkg, presentation)?.documentElement ?? null;
	const list = childIn(root, P, 'sldMasterIdLst');
	const slides = slidesIn(pkg);
	const using = new Map<string, string[]>();
	for (const slide of slides) using.set(slide.layout ?? '', [...(using.get(slide.layout ?? '') ?? []), slide.part]);
	const out: MasterRecord[] = [];
	for (const one of list ? childrenIn(list, P, 'sldMasterId') : []) {
		const relation = relations.find((each) => each.id === attrR(one, 'id'));
		const part = relation ? targetOf(presentation, relation) : null;
		if (!part) continue;
		const master = reading(pkg, part)?.documentElement ?? null;
		const masterRelations = relationsReading(pkg, part);
		const layouts: LayoutRecord[] = [];
		const layoutList = childIn(master, P, 'sldLayoutIdLst');
		for (const entry of layoutList ? childrenIn(layoutList, P, 'sldLayoutId') : []) {
			const leading = masterRelations.find((each) => each.id === attrR(entry, 'id'));
			const layoutPart = leading ? targetOf(part, leading) : null;
			if (!layoutPart) continue;
			const properties = childIn(reading(pkg, layoutPart)?.documentElement ?? null, P, 'cSld');
			layouts.push({
				part: layoutPart,
				id: entry.getAttribute('id') ?? '',
				name: properties?.getAttribute('name') ?? null,
				type: properties?.getAttribute('type') ?? null,
				master: part,
				slides: using.get(layoutPart) ?? [],
				holders: holdersIn(treeIn(rootOfKind(pkg, layoutPart, 'sldLayout'))),
			});
		}
		const served = new Set(layouts.map((each) => each.part));
		out.push({
			part,
			id: one.getAttribute('id') ?? '',
			name: childIn(master, P, 'cSld')?.getAttribute('name') ?? null,
			theme: leadingTo(pkg, part, THEME_RELATIONSHIP)[0] ?? null,
			background: backgroundOf(master),
			slides: slides.filter((slide) => served.has(slide.layout ?? '')).map((slide) => slide.part),
			holders: holdersIn(treeIn(rootOfKind(pkg, part, 'sldMaster'))),
			layouts,
		});
	}
	return out;
}

/** The colour of a slot of a colour scheme, as `RRGGBB`; what a system colour was last shown as stands in for it. */
const colourIn = (slot: XmlElement | null): string | null => childIn(slot, A, 'srgbClr')?.getAttribute('val') ?? childIn(slot, A, 'sysClr')?.getAttribute('lastClr') ?? null;
const faceIn = (font: XmlElement | null, local: string): string | null => childIn(font, A, local)?.getAttribute('typeface') || null;

/** The theme a master leads to; null when it leads to none or to what is no theme. */
export function themeIn(pkg: DocxPackage, masterPart: string): Theme | null {
	const part = leadingTo(pkg, masterPart, THEME_RELATIONSHIP)[0] ?? null;
	const root = part ? reading(pkg, part)?.documentElement ?? null : null;
	if (!part || !root || root.namespaceURI !== A || root.localName !== 'theme') return null;
	const elements = childIn(root, A, 'themeElements');
	const colours: Record<string, string> = {};
	for (const slot of elementsUnder(childIn(elements, A, 'clrScheme'))) colours[slot.localName ?? ''] = colourIn(slot) ?? '';
	const fonts = childIn(elements, A, 'fontScheme');
	const major = childIn(fonts, A, 'majorFont');
	const minor = childIn(fonts, A, 'minorFont');
	return {
		part,
		name: root.getAttribute('name') ?? null,
		colours,
		majorLatin: faceIn(major, 'latin'),
		majorEastAsian: faceIn(major, 'ea'),
		minorLatin: faceIn(minor, 'latin'),
		minorEastAsian: faceIn(minor, 'ea'),
	};
}

/** In a master or a layout, the placeholder that is the same as the one named; null when there is none. */
const holderMatching = (tree: XmlElement | null, placeholder: Placeholder): XmlElement | null => objectsIn(tree).find((one) => {
	const found = placeholderOf(one);
	return found !== null && samePlaceholder(found, placeholder);
}) ?? null;
/** The object of a tree by its id; null when there is none such. */
const objectMatching = (tree: XmlElement | null, id: number): XmlElement | null => objectsIn(tree).find((one) => idOf(one) === id) ?? null;

/** The paragraphs of an object's text, in their order; nothing for an object without text. */
const paragraphsOf = (one: XmlElement | null): XmlElement[] => childrenIn(childIn(one, P, 'txBody'), A, 'p');
/** The run properties of the first run of a text: what its first level is written in where nothing nearer says. */
function firstRunProperties(one: XmlElement | null): XmlElement | null {
	for (const paragraph of paragraphsOf(one)) {
		for (const run of elementsUnder(paragraph)) {
			if (run.namespaceURI === A && (run.localName === 'r' || run.localName === 'fld')) return childIn(run, A, 'rPr');
		}
	}
	return null;
}
/** What the list of styles of a text says of its first level. */
const levelStyleIn = (one: XmlElement | null): XmlElement | null => childIn(childIn(childIn(childIn(one, P, 'txBody'), A, 'lstStyle'), A, 'lvl1pPr'), A, 'defRPr');
const sizeOf = (properties: XmlElement | null): number | null => {
	const size = properties?.getAttribute('sz');
	return size ? Number(size) : null;
};
/** What a set of text properties says of a colour: a colour of its own, or one of the theme's by the master's map. */
function colourOf(properties: XmlElement | null, colourMap: Map<string, string>, theme: Theme | null): { colour: string | null; ofTheme: boolean } | null {
	const fill = childIn(properties, A, 'solidFill');
	if (!fill) return null;
	const own = childIn(fill, A, 'srgbClr')?.getAttribute('val') ?? childIn(fill, A, 'sysClr')?.getAttribute('lastClr') ?? null;
	if (own) return { colour: own, ofTheme: false };
	const scheme = childIn(fill, A, 'schemeClr')?.getAttribute('val');
	if (!scheme) return null;
	return { colour: theme?.colours[colourMap.get(scheme) ?? scheme] ?? null, ofTheme: true };
}
/** What a set of text properties says of a font: its own, or the theme's by `+mj-lt` and its like. */
function fontOf(properties: XmlElement | null, theme: Theme | null): { font: string | null; ofTheme: boolean } | null {
	const face = childIn(properties, A, 'latin')?.getAttribute('typeface');
	if (!face) return null;
	const ofTheme: Record<string, string | null | undefined> = { '+mj-lt': theme?.majorLatin, '+mn-lt': theme?.minorLatin, '+mj-ea': theme?.majorEastAsian, '+mn-ea': theme?.minorEastAsian };
	return face in ofTheme ? { font: ofTheme[face] ?? null, ofTheme: true } : { font: face, ofTheme: false };
}

/** What each placeholder of a slide inherits and what the page sets itself, in the order the slide keeps them. */
export function inheritanceIn(pkg: DocxPackage, slidePart: string): Inheritance[] {
	const root = rootOfKind(pkg, slidePart, 'sld');
	if (!root) return [];
	const layoutPart = leadingTo(pkg, slidePart, LAYOUT_RELATIONSHIP)[0] ?? null;
	const masterPart = layoutPart ? leadingTo(pkg, layoutPart, MASTER_RELATIONSHIP)[0] ?? null : null;
	const masterRoot = masterPart ? rootOfKind(pkg, masterPart, 'sldMaster') : null;
	const layoutRoot = layoutPart ? rootOfKind(pkg, layoutPart, 'sldLayout') : null;
	const theme = masterPart ? themeIn(pkg, masterPart) : null;
	// How the master maps the colours a text names onto the theme's: its text colour is the theme's first dark one, and so on.
	const colourMap = new Map<string, string>();
	const mapping = childIn(masterRoot, P, 'clrMap');
	for (let index = 0; index < (mapping?.attributes.length ?? 0); index++) {
		const attribute = mapping!.attributes.item(index);
		if (attribute) colourMap.set(attribute.nodeName, attribute.value);
	}
	const styles = childIn(masterRoot, P, 'txStyles');
	const out: Inheritance[] = [];
	for (const one of objectsIn(treeIn(root))) {
		const placeholder = placeholderOf(one);
		if (!placeholder) continue;
		const layoutHolder = holderMatching(treeIn(layoutRoot), placeholder);
		const masterHolder = holderMatching(treeIn(masterRoot), placeholder);
		const own = placeOf(one);
		const box = own ?? placeOf(layoutHolder) ?? placeOf(masterHolder);
		const boxFrom: Inheritance['boxFrom'] = own ? 'page' : placeOf(layoutHolder) ? 'layout' : placeOf(masterHolder) ? 'master' : 'none';
		// What the text takes, from the nearest to the farthest: what the page writes, then what the layout and the master keep for a placeholder
		// of this kind, then the style the master keeps for the kind — titles one way, bodies another, the rest a third.
		const style = isTitle(placeholder.type) ? 'titleStyle' : ['obj', 'body', 'subTitle'].includes(placeholder.type) ? 'bodyStyle' : 'otherStyle';
		const chain: Array<{ properties: XmlElement | null; from: Source }> = [
			{ properties: firstRunProperties(one), from: 'page' },
			{ properties: levelStyleIn(one), from: 'page' },
			{ properties: layoutHolder ? levelStyleIn(layoutHolder) : null, from: 'layout' },
			{ properties: firstRunProperties(layoutHolder), from: 'layout' },
			{ properties: masterHolder ? levelStyleIn(masterHolder) : null, from: 'master' },
			{ properties: firstRunProperties(masterHolder), from: 'master' },
			{ properties: childIn(childIn(childIn(styles, P, style), A, 'lvl1pPr'), A, 'defRPr'), from: 'master' },
		];
		// What the page sets itself is read from the page alone, and what it inherits from everything above the page.
		const page = chain.filter((link) => link.from === 'page');
		const above = chain.filter((link) => link.from !== 'page');
		const first = <T>(links: Array<{ properties: XmlElement | null; from: Source }>, read: (properties: XmlElement | null) => T | null): { value: T; from: Source } | null => {
			for (const link of links) {
				const value = read(link.properties);
				if (value !== null) return { value, from: link.from };
			}
			return null;
		};
		const size = first(above, sizeOf);
		const colour = first(above, (properties) => colourOf(properties, colourMap, theme));
		const font = first(above, (properties) => fontOf(properties, theme));
		const ownSize = first(page, sizeOf)?.value ?? null;
		const ownColour = first(page, (properties) => colourOf(properties, colourMap, theme))?.value.colour ?? null;
		const ownFont = first(page, (properties) => fontOf(properties, theme))?.value.font ?? null;
		out.push({
			id: idOf(one) ?? 0,
			name: nameOf(one),
			placeholder,
			text: paragraphsOf(one).map((paragraph) => childrenIn(paragraph, A, 'r').map((run) => childIn(run, A, 't')?.textContent ?? '').join('')).join('\n'),
			box,
			boxFrom,
			own: ownSize !== null || ownColour !== null || ownFont !== null ? { size: ownSize, colour: ownColour, font: ownFont } : null,
			inherited: {
				size: size?.value ?? null,
				sizeFrom: size?.from ?? 'theme',
				colour: colour?.value.colour ?? null,
				colourFrom: colour ? (colour.value.ofTheme ? 'theme' : colour.from) : 'theme',
				font: font?.value.font ?? null,
				fontFrom: font ? (font.value.ofTheme ? 'theme' : font.from) : 'theme',
			},
		});
	}
	return out;
}

/** The master's title or body style, as a tree to change: its first level, and the properties its text takes where nothing nearer says. */
function styleProperties(pkg: DocxPackage, masterPart: string, kind: 'title' | 'body'): { doc: XmlDocument; run: XmlElement } {
	const { doc } = partOfKind(pkg, masterPart, 'sldMaster');
	const styles = childIn(rootOf(doc), P, 'txStyles') ?? appendTo(doc, rootOf(doc), 'p', P, 'txStyles');
	const style = childIn(styles, P, `${kind}Style`) ?? appendTo(doc, styles, 'p', P, `${kind}Style`);
	const paragraph = childIn(style, A, 'lvl1pPr') ?? appendTo(doc, style, 'a', A, 'lvl1pPr');
	const run = childIn(paragraph, A, 'defRPr') ?? appendTo(doc, paragraph, 'a', A, 'defRPr');
	return { doc, run };
}

/** Puts a fill of one colour where a text's properties keep theirs — in place of the one they have, or ahead of their fonts when they have none. */
function writeColour(doc: XmlDocument, properties: XmlElement, colour: string): void {
	const old = childIn(properties, A, 'solidFill');
	const fill = doc.createElementNS(A, 'a:solidFill');
	const rgb = doc.createElementNS(A, 'a:srgbClr');
	rgb.setAttribute('val', colour.toUpperCase());
	fill.appendChild(rgb);
	if (old) properties.replaceChild(fill, old);
	else properties.insertBefore(fill, ['ln', 'effectLst', 'highlight', 'uLnTx', 'uLn', 'uFillTx', 'uFill', 'latin', 'ea', 'cs', 'sym', 'hlinkClick', 'hlinkMouseOver', 'rtl', 'extLst'].map((local) => childIn(properties, A, local)).find((one) => one !== null) ?? null);
}

/** Sets the colour and the size of the titles or the bodies of every page that sets none of its own, where the master keeps the style. */
export function setMasterTextIn(pkg: DocxPackage, masterPart: string, kind: 'title' | 'body', style: { colour?: string; size?: number }): void {
	if (style.colour !== undefined) fail(COLOUR.test(style.colour), '颜色要写成六位十六进制');
	if (style.size !== undefined) fail(style.size > 0 && style.size <= 40_000, '字号要在 0 到 400 磅之间');
	const { doc, run } = styleProperties(pkg, masterPart, kind);
	if (style.colour !== undefined) writeColour(doc, run, style.colour);
	if (style.size !== undefined) run.setAttribute('sz', String(Math.round(style.size)));
	pkg.setXml(masterPart, doc);
}

/** Fills the master with one colour, as its own background, ahead of its objects; every page and layout that sets none of its own shows it. */
export function setMasterBackgroundIn(pkg: DocxPackage, masterPart: string, colour: string): void {
	fail(COLOUR.test(colour), '颜色要写成六位十六进制');
	const { doc, root, tree } = partOfKind(pkg, masterPart, 'sldMaster');
	const cSld = childIn(root, P, 'cSld')!;
	// The background is made anew, so that it carries nothing of what it had — not the declarations of a vocabulary it was written with.
	const background = doc.createElementNS(P, 'p:bg');
	const old = childIn(cSld, P, 'bg');
	if (old) cSld.replaceChild(background, old);
	else cSld.insertBefore(background, tree);
	const properties = appendTo(doc, background, 'p', P, 'bgPr');
	writeColour(doc, properties, colour);
	appendTo(doc, properties, 'a', A, 'effectLst');
	pkg.setXml(masterPart, doc);
}

/** Moves and resizes a placeholder of a master or a layout, by its type and index; the pages that take their place from it move with it. */
export function setHolderBoxIn(pkg: DocxPackage, part: string, placeholder: Placeholder, place: Place): void {
	const kind: Kind | null = rootOfKind(pkg, part, 'sldMaster') ? 'sldMaster' : rootOfKind(pkg, part, 'sldLayout') ? 'sldLayout' : null;
	fail(kind !== null, `${part} 不是母版或布局部件`);
	fail(place.width > 0 && place.height > 0, '占位符的宽和高要大于零');
	const { doc, tree } = partOfKind(pkg, part, kind);
	const one = holderMatching(tree, placeholder);
	fail(one, `${KIND_NAME[kind]} ${part} 没有「${placeholderName(placeholder)}」占位符`);
	const before = boxOf(one);
	writeBox(doc, one, { ...place, rotationDeg: before.rotationDeg, flipH: before.flipH, flipV: before.flipV });
	pkg.setXml(part, doc);
}

/** Puts a picture on the master, where every page shows it; the picture is a part of its own, led to by the master. Gives the id of the object. */
export function addMasterPictureIn(pkg: DocxPackage, masterPart: string, image: { bytes: Uint8Array; contentType: string }, place: Place, name: string): number {
	const extension = PICTURE_TYPES[image.contentType];
	fail(extension, `不认识图片类型 ${image.contentType}`);
	fail(place.width > 0 && place.height > 0, '图片的宽和高要大于零');
	const { doc, tree } = partOfKind(pkg, masterPart, 'sldMaster');
	const media = pkg.unusedName('ppt/media', 'image', extension);
	pkg.add(media, image.bytes);
	pkg.declareContentType({ extension, contentType: image.contentType });
	const relation = pkg.addRelationship(masterPart, IMAGE_RELATIONSHIP, relativePart(masterPart, media));
	// The object takes a number no object of the master has.
	const id = Math.max(2, ...objectsIn(tree).map((one) => (idOf(one) ?? 0) + 1));
	const picture = appendTo(doc, tree, 'p', P, 'pic');
	const naming = appendTo(doc, picture, 'p', P, 'nvPicPr');
	const named = appendTo(doc, naming, 'p', P, 'cNvPr');
	named.setAttribute('id', String(id));
	named.setAttribute('name', name);
	appendTo(doc, appendTo(doc, naming, 'p', P, 'cNvPicPr'), 'a', A, 'picLocks').setAttribute('noChangeAspect', '1');
	appendTo(doc, naming, 'p', P, 'nvPr');
	const fill = appendTo(doc, picture, 'p', P, 'blipFill');
	appendTo(doc, fill, 'a', A, 'blip').setAttributeNS(NS.r, 'r:embed', relation);
	appendTo(doc, appendTo(doc, fill, 'a', A, 'stretch'), 'a', A, 'fillRect');
	const properties = appendTo(doc, picture, 'p', P, 'spPr');
	writeBox(doc, picture, { ...place, rotationDeg: 0, flipH: false, flipV: false });
	const geometry = appendTo(doc, properties, 'a', A, 'prstGeom');
	geometry.setAttribute('prst', 'rect');
	appendTo(doc, geometry, 'a', A, 'avLst');
	pkg.setXml(masterPart, doc);
	return id;
}

/** Sets the fonts the theme gives: the ones titles take and the ones bodies take, in Latin and for East Asian text. */
export function setThemeFontsIn(pkg: DocxPackage, themePart: string, fonts: { majorLatin?: string; majorEastAsian?: string; minorLatin?: string; minorEastAsian?: string }): void {
	const doc = pkg.xml(themePart);
	const root = doc?.documentElement ?? null;
	fail(root !== null && root.namespaceURI === A && root.localName === 'theme', `${themePart} 不是主题部件`);
	const tree = doc as XmlDocument;
	const elements = childIn(root, A, 'themeElements') ?? appendTo(tree, root, 'a', A, 'themeElements');
	const scheme = childIn(elements, A, 'fontScheme') ?? appendTo(tree, elements, 'a', A, 'fontScheme');
	const major = childIn(scheme, A, 'majorFont') ?? appendTo(tree, scheme, 'a', A, 'majorFont');
	const minor = childIn(scheme, A, 'minorFont') ?? appendTo(tree, scheme, 'a', A, 'minorFont');
	const write = (font: XmlElement, local: 'latin' | 'ea', face: string | undefined): void => {
		if (face !== undefined) (childIn(font, A, local) ?? appendTo(tree, font, 'a', A, local)).setAttribute('typeface', face);
	};
	write(major, 'latin', fonts.majorLatin);
	write(major, 'ea', fonts.majorEastAsian);
	write(minor, 'latin', fonts.minorLatin);
	write(minor, 'ea', fonts.minorEastAsian);
	pkg.setXml(themePart, tree);
}

/** Takes off a page what it set itself on its placeholders — the place, the size, the colour and the font of their text — so that each takes what its layout and master give. The text stays. */
export function resetSlideIn(pkg: DocxPackage, slidePart: string, ids?: number[]): { reset: number[]; skipped: number[] } {
	const { doc, tree } = partOfKind(pkg, slidePart, 'sld');
	const reset: number[] = [];
	for (const one of objectsIn(tree)) {
		const id = idOf(one);
		if (id === null || !placeholderOf(one) || (ids && !ids.includes(id))) continue;
		const properties = childIn(one, P, 'spPr');
		const transform = childIn(properties, A, 'xfrm');
		if (properties && transform) properties.removeChild(transform);
		const body = childIn(one, P, 'txBody');
		// Every run of every paragraph, and what each paragraph ends with.
		for (const node of [...elementsIn(body, A, 'r'), ...elementsIn(body, A, 'fld'), ...elementsIn(body, A, 'endParaRPr')]) {
			const props = node.localName === 'endParaRPr' ? node : childIn(node, A, 'rPr');
			if (!props) continue;
			props.removeAttribute('sz');
			for (const gone of ['solidFill', 'latin', 'ea', 'cs']) {
				const found = childIn(props, A, gone);
				if (found) props.removeChild(found);
			}
		}
		reset.push(id);
	}
	pkg.setXml(slidePart, doc);
	return { reset, skipped: ids ? ids.filter((id) => !reset.includes(id)) : [] };
}

/** What a layout is called, as the file names it. */
const layoutNamed = (pkg: DocxPackage, layoutPart: string): string => childIn(reading(pkg, layoutPart)?.documentElement ?? null, P, 'cSld')?.getAttribute('name') || layoutPart;

/** Says how a slide takes to another layout, writing nothing: which of its placeholders find one there, and which are kept as objects of the page's own because the layout has none like them. */
export function layoutChangeIn(pkg: DocxPackage, slidePart: string, layoutPart: string): LayoutChange {
	fail(pkg.has(layoutPart), `包里没有布局部件 ${layoutPart}`);
	const layoutRoot = rootOfKind(pkg, layoutPart, 'sldLayout');
	fail(layoutRoot, `${layoutPart} 不是幻灯片布局部件`);
	fail(rootOfKind(pkg, slidePart, 'sld'), `${slidePart} 不是幻灯片部件`);
	const layoutName = layoutNamed(pkg, layoutPart);
	const offered = holdersIn(treeIn(layoutRoot));
	const taken = new Set<number>();
	const matched: LayoutChange['matched'] = [];
	const kept: LayoutChange['kept'] = [];
	for (const one of inheritanceIn(pkg, slidePart)) {
		// The same placeholder first; then one of the kind, among several bodies the first not taken.
		const near = offered.find((each) => !taken.has(each.id) && samePlaceholder(each.placeholder, one.placeholder)) ?? offered.find((each) => !taken.has(each.id) && ofSameKind(each.placeholder, one.placeholder)) ?? null;
		if (near) {
			taken.add(near.id);
			matched.push({ id: one.id, name: one.name, from: one.placeholder, to: near.placeholder });
		} else kept.push({ id: one.id, name: one.name, placeholder: one.placeholder, box: one.box, reason: `布局「${layoutName}」没有「${placeholderName(one.placeholder)}」占位符` });
	}
	return { layout: layoutPart, matched, kept };
}

/** Moves a slide to another layout as `layoutChangeIn` says it would go: what matches a placeholder there stays a placeholder, and what does not is kept as an object of the page's own, standing where it stood. */
export function setLayoutIn(pkg: DocxPackage, slidePart: string, layoutPart: string): LayoutChange {
	const change = layoutChangeIn(pkg, slidePart, layoutPart);
	const { doc, tree } = partOfKind(pkg, slidePart, 'sld');
	// The slide leads to the new layout by the relationship it had, or by one made where it had none.
	const relations = pkg.relationships(slidePart);
	const leading = childrenIn(rootOf(relations), NS.relationship, 'Relationship').find((one) => one.getAttribute('Type') === LAYOUT_RELATIONSHIP);
	if (leading) leading.setAttribute('Target', relativePart(slidePart, layoutPart));
	else {
		const taken = new Set(childrenIn(rootOf(relations), NS.relationship, 'Relationship').map((one) => one.getAttribute('Id') ?? ''));
		let number = 1;
		while (taken.has(`rId${number}`)) number += 1;
		const made = relations.createElementNS(NS.relationship, 'Relationship');
		made.setAttribute('Id', `rId${number}`);
		made.setAttribute('Type', LAYOUT_RELATIONSHIP);
		made.setAttribute('Target', relativePart(slidePart, layoutPart));
		rootOf(relations).appendChild(made);
	}
	pkg.setXml(relsOf(slidePart), relations);
	for (const match of change.matched) {
		const ph = childIn(nvPrOf(objectMatching(tree, match.id)), P, 'ph');
		if (!ph) continue;
		// A placeholder among several of its kind takes the index of the one it matched.
		if (match.to.index !== null) ph.setAttribute('idx', String(match.to.index));
		else ph.removeAttribute('idx');
	}
	for (const kept of change.kept) {
		const one = objectMatching(tree, kept.id);
		const ph = childIn(nvPrOf(one), P, 'ph');
		if (ph) ph.parentNode?.removeChild(ph);
		if (kept.box && one && !placeOf(one)) writeBox(doc, one, { ...kept.box, rotationDeg: 0, flipH: false, flipV: false });
	}
	pkg.setXml(slidePart, doc);
	return change;
}

/** The next number a master or a layout may take in the presentation's lists: one above the greatest any of them has, and never below the first. */
function nextNumberIn(pkg: DocxPackage): number {
	const presentation = presentationPartOf(pkg);
	const root = reading(pkg, presentation)?.documentElement ?? null;
	let greatest = FIRST_NUMBER - 1;
	for (const one of childrenIn(childIn(root, P, 'sldMasterIdLst'), P, 'sldMasterId')) greatest = Math.max(greatest, Number(one.getAttribute('id')) || 0);
	for (const master of mastersIn(pkg)) for (const layout of master.layouts) greatest = Math.max(greatest, Number(layout.id) || 0);
	return greatest + 1;
}

/** Copies a master for the pages named: with the layouts they use, registered in the presentation by a number of its own, and the pages led to the copies. The master copied is not written. */
export function copyMasterIn(pkg: DocxPackage, masterPart: string, layoutParts: string[], slideParts: string[]): MasterCopy {
	fail(rootOfKind(pkg, masterPart, 'sldMaster'), `${masterPart} 不是母版部件`);
	const wanted = new Set(layoutParts);
	for (const slidePart of slideParts) fail(wanted.has(leadingTo(pkg, slidePart, LAYOUT_RELATIONSHIP)[0] ?? ''), `幻灯片 ${slidePart} 不用布局 ${layoutParts.join('、')}`);
	const masterDoc = parseXml(pkg.text(masterPart), masterPart);
	const masterRoot = rootOf(masterDoc);
	const masterId = String(nextNumberIn(pkg));
	const newMaster = pkg.unusedName('ppt/slideMasters', 'slideMaster', 'xml');
	const newLayouts = new Map(layoutParts.map((from): [string, string] => [from, pkg.unusedName('ppt/slideLayouts', 'slideLayout', 'xml')]));
	// The copy says it is one, and lists the layouts copied for it by numbers of their own, in the order the first listed the ones they were copied from.
	const named = childIn(masterRoot, P, 'cSld');
	if (named) named.setAttribute('name', `${named.getAttribute('name') || '母版'} 副本`);
	const list = childIn(masterRoot, P, 'sldLayoutIdLst') ?? appendTo(masterDoc, masterRoot, 'p', P, 'sldLayoutIdLst');
	const masterRelations = relationsReading(pkg, masterPart);	const kept: Array<{ id: string; target: string }> = [];
	let next = Number(masterId) + 1;
	for (const entry of childrenIn(list, P, 'sldLayoutId')) {
		const relation = masterRelations.find((each) => each.id === attrR(entry, 'id'));
		const from = relation ? targetOf(masterPart, relation) : null;
		const to = from ? newLayouts.get(from) : undefined;
		if (!relation || !to) continue;
		entry.setAttribute('id', String(next++));
		kept.push({ id: relation.id, target: to });
	}
	if (kept.length === 0) list.parentNode?.removeChild(list);
	else for (const entry of childrenIn(list, P, 'sldLayoutId')) if (!kept.some((one) => one.id === attrR(entry, 'id'))) list.removeChild(entry);
	const copyRels = (from: string, to: string, rewrite: (relation: { id: string; type: string; target: string; external: boolean }) => string | null): void => {
		const rels = parseXml(`<Relationships xmlns="${NS.relationship}"/>`, relsOf(to));
		for (const relation of relationsReading(pkg, from)) {
			const target = rewrite(relation);
			if (target === null) continue;
			const copy = rels.createElementNS(NS.relationship, 'Relationship');
			copy.setAttribute('Id', relation.id);
			copy.setAttribute('Type', relation.type);
			copy.setAttribute('Target', target);
			if (relation.external) copy.setAttribute('TargetMode', 'External');
			rels.documentElement && rootOf(rels).appendChild(copy);
		}
		pkg.setXml(relsOf(to), rels);
	};
	pkg.setXml(newMaster, masterDoc);
	pkg.declareContentType({ partName: newMaster, contentType: MASTER_CONTENT_TYPE });
	copyRels(masterPart, newMaster, (relation) => {
		const found = kept.find((one) => one.id === relation.id);
		if (relation.type === LAYOUT_RELATIONSHIP) return found ? relativePart(newMaster, found.target) : null;
		return relation.external ? relation.target : relativePart(newMaster, joinSafe(masterPart, relation.target) ?? '');
	});
	for (const [from, to] of newLayouts) {
		pkg.setXml(to, parseXml(pkg.text(from), to));
		pkg.declareContentType({ partName: to, contentType: LAYOUT_CONTENT_TYPE });
		copyRels(from, to, (relation) => {
			if (relation.type === MASTER_RELATIONSHIP) return relativePart(to, newMaster);
			return relation.external ? relation.target : relativePart(to, joinSafe(from, relation.target) ?? '');
		});
	}
	// The presentation lists the new master, by a relationship of its own.
	const presentation = presentationPartOf(pkg);
	const presentationDoc = pkg.xml(presentation)!;
	const masters = childIn(rootOf(presentationDoc), P, 'sldMasterIdLst') ?? appendTo(presentationDoc, rootOf(presentationDoc), 'p', P, 'sldMasterIdLst');
	const entry = presentationDoc.createElementNS(P, 'p:sldMasterId');
	entry.setAttribute('id', masterId);
	entry.setAttributeNS(NS.r, 'r:id', pkg.addRelationship(presentation, MASTER_RELATIONSHIP, relativePart(presentation, newMaster)));
	masters.appendChild(entry);
	pkg.setXml(presentation, presentationDoc);
	// The pages named lead to the layouts copied for them.
	for (const slidePart of slideParts) {
		const from = leadingTo(pkg, slidePart, LAYOUT_RELATIONSHIP)[0] ?? '';
		const relations = pkg.relationships(slidePart);
		for (const relation of childrenIn(rootOf(relations), NS.relationship, 'Relationship')) if (relation.getAttribute('Type') === LAYOUT_RELATIONSHIP) relation.setAttribute('Target', relativePart(slidePart, newLayouts.get(from) ?? from));
		pkg.setXml(relsOf(slidePart), relations);
	}
	return { master: newMaster, id: masterId, layouts: [...newLayouts.entries()] };
}

/** Where a relationship's target leads from the part it is written for; null when it climbs out of the package. */
function joinSafe(part: string, target: string): string | null {
	try {
		return joinPart(part, target);
	} catch {
		return null;
	}
}
