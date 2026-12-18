/**
 * Lightweight read-only PPTX renderer. Shows one slide at a time with text,
 * pictures, basic shapes, tables and layout positions. Animations, media,
 * scripts and editing are deliberately not implemented.
 */
import type { Element as XmlElement } from '@xmldom/xmldom';
import type { Context, Display, Paging, Snapshot } from '../../core/contracts';
import { AppError } from '../../core/contracts';
import { clear, documentOf, element } from '../../core/dom';
import {
	attrOf,
	childElements,
	descendantsOf,
	firstChild,
	OoxmlPackage,
	relIdOf,
	rootOf,
	textContentOf,
	DESKTOP_LIMITS,
	MOBILE_LIMITS,
	type Relationship,
} from './package';
import { createReadonlyChrome, css, showWarnings, SimpleReadonlyDisplay } from './chrome';

type Box = { x: number; y: number; width: number; height: number };

type PptxTheme = {
	colors: Map<string, string>;
	majorFont: string | null;
	minorFont: string | null;
};

type SlideEntry = {
	part: string;
	title: string;
};

type RenderCtx = {
	pkg: OoxmlPackage;
	doc: Document;
	slidePart: string;
	rels: Map<string, Relationship>;
	theme: PptxTheme;
	slideEl: HTMLElement;
};

const DEFAULT_SLIDE = { cx: 12192000, cy: 6858000 };
const EMU_PER_PX = 9525;

function parseXfrm(xfrm: XmlElement | null): {
	box: Box | null;
	rot: number;
	flipH: boolean;
	flipV: boolean;
	chOffX: number;
	chOffY: number;
	chExtW: number;
	chExtH: number;
} {
	if (!xfrm) return { box: null, rot: 0, flipH: false, flipV: false, chOffX: 0, chOffY: 0, chExtW: 0, chExtH: 0 };
	const off = firstChild(xfrm, 'off');
	const ext = firstChild(xfrm, 'ext');
	const chOff = firstChild(xfrm, 'chOff');
	const chExt = firstChild(xfrm, 'chExt');
	const num = (value: string | null): number => {
		if (!value) return 0;
		const parsed = Number(value);
		return Number.isFinite(parsed) ? parsed : 0;
	};
	const x = num(off ? attrOf(off, 'x') : null);
	const y = num(off ? attrOf(off, 'y') : null);
	const width = num(ext ? attrOf(ext, 'cx') : null);
	const height = num(ext ? attrOf(ext, 'cy') : null);
	const rotRaw = attrOf(xfrm, 'rot');
	const rot = rotRaw && /^-?\d+$/.test(rotRaw) ? Number(rotRaw) / 60000 : 0;
	const flipH = ['1', 'true'].includes((attrOf(xfrm, 'flipH') ?? '').toLowerCase());
	const flipV = ['1', 'true'].includes((attrOf(xfrm, 'flipV') ?? '').toLowerCase());
	return {
		box: off && ext ? { x, y, width, height } : null,
		rot,
		flipH,
		flipV,
		chOffX: num(chOff ? attrOf(chOff, 'x') : null),
		chOffY: num(chOff ? attrOf(chOff, 'y') : null),
		chExtW: num(chExt ? attrOf(chExt, 'cx') : null),
		chExtH: num(chExt ? attrOf(chExt, 'cy') : null),
	};
}

function firstDescendant(element: XmlElement, name: string): XmlElement | null {
	return descendantsOf(element, name)[0] ?? null;
}

function parseColorElement(colorEl: XmlElement | null, theme: PptxTheme): string | null {
	if (!colorEl) return null;
	const tag = colorEl.localName || colorEl.nodeName.split(':').pop() || '';
	if (tag === 'srgbClr') {
		const val = attrOf(colorEl, 'val');
		if (val && /^[0-9a-f]{6}$/i.test(val)) return `#${val}`;
	} else if (tag === 'schemeClr') {
		const val = attrOf(colorEl, 'val');
		if (val) {
			const mapped = theme.colors.get(val.toLowerCase()) ?? theme.colors.get(mapSchemeAlias(val.toLowerCase())) ?? null;
			if (mapped) return mapped;
		}
	} else if (tag === 'sysClr') {
		const last = attrOf(colorEl, 'lastClr');
		if (last && /^[0-9a-f]{6}$/i.test(last)) return `#${last}`;
	} else if (tag === 'prstClr') {
		const val = attrOf(colorEl, 'val');
		if (val && /^[a-z]+$/i.test(val)) return val.toLowerCase();
	}
	return null;
}

function mapSchemeAlias(name: string): string {
	switch (name) {
		case 'tx1': return 'dk1';
		case 'bg1': return 'lt1';
		case 'tx2': return 'dk2';
		case 'bg2': return 'lt2';
		case 'phclr': return 'accent1';
		default: return name;
	}
}

function parseFill(parent: XmlElement | null, theme: PptxTheme): string | null {
	if (!parent) return null;
	const solid = firstChild(parent, 'solidFill');
	if (solid) {
		const child = childElements(solid)[0] ?? null;
		return parseColorElement(child, theme);
	}
	const grad = firstChild(parent, 'gradFill');
	if (grad) {
		const stop = descendantsOf(grad, 'gs')[0];
		if (stop) {
			const color = childElements(stop)[0] ?? null;
			return parseColorElement(color, theme);
		}
	}
	const patt = firstChild(parent, 'pattFill');
	if (patt) {
		const fg = firstChild(patt, 'fgClr');
		const colorChild = fg ? childElements(fg)[0] ?? null : null;
		return parseColorElement(colorChild, theme);
	}
	return null;
}

function parseLine(spPr: XmlElement | null, theme: PptxTheme): { color: string; widthPx: number } | null {
	if (!spPr) return null;
	const ln = firstChild(spPr, 'ln');
	if (!ln) return null;
	if (firstChild(ln, 'noFill')) return null;
	const color = parseFill(ln, theme);
	if (!color) return null;
	const widthEmu = Number(attrOf(ln, 'w') ?? '9525');
	const widthPx = Number.isFinite(widthEmu) && widthEmu > 0 ? Math.max(1, widthEmu / EMU_PER_PX) : 1;
	return { color, widthPx };
}

function parseBackground(cSld: XmlElement | null, theme: PptxTheme): string | null {
	if (!cSld) return null;
	const bg = firstChild(cSld, 'bg');
	if (!bg) return null;
	const bgPr = firstChild(bg, 'bgPr');
	if (bgPr) {
		const solid = parseFill(bgPr, theme);
		if (solid) return solid;
	}
	const bgRef = firstChild(bg, 'bgRef');
	if (bgRef) {
		const colorChild = childElements(bgRef)[0] ?? null;
		const color = parseColorElement(colorChild, theme);
		if (color) return color;
	}
	return null;
}

async function loadTheme(pkg: OoxmlPackage, masterPart: string | null): Promise<PptxTheme> {
	const theme: PptxTheme = {
		colors: new Map([
			['dk1', '#000000'], ['lt1', '#ffffff'], ['dk2', '#44546a'], ['lt2', '#e7e6e6'],
			['accent1', '#4472c4'], ['accent2', '#ed7d31'], ['accent3', '#a5a5a5'],
			['accent4', '#ffc000'], ['accent5', '#5b9bd5'], ['accent6', '#70ad47'],
		]),
		majorFont: null,
		minorFont: null,
	};
	let themePart: string | null = null;
	if (masterPart) {
		const rels = await pkg.relationships(masterPart);
		for (const rel of rels.values()) {
			if (rel.type.endsWith('/theme')) {
				themePart = rel.target;
				break;
			}
		}
	}
	if (!themePart) {
		const masterRels = masterPart ? await pkg.relationships(masterPart) : null;
		void masterRels;
		if (pkg.hasPart('ppt/theme/theme1.xml')) themePart = 'ppt/theme/theme1.xml';
	}
	if (!themePart || !pkg.hasPart(themePart)) return theme;
	try {
		const doc = await pkg.readXml(themePart);
		const scheme = firstChild(rootOf(doc), 'themeElements');
		const colors = scheme ? firstChild(scheme, 'clrScheme') : null;
		if (colors) {
			for (const entry of childElements(colors)) {
				const name = entry.localName || entry.nodeName.split(':').pop() || '';
				const colorEl = childElements(entry)[0] ?? null;
				const value = parseColorElement(colorEl, theme);
				if (name && value) theme.colors.set(name.toLowerCase(), value);
			}
		}
		const fonts = scheme ? firstChild(scheme, 'fontScheme') : null;
		if (fonts) {
			const major = firstChild(fonts, 'majorFont');
			const minor = firstChild(fonts, 'minorFont');
			const majorLatin = major ? firstChild(major, 'latin') : null;
			const minorLatin = minor ? firstChild(minor, 'latin') : null;
			const majorExtended = major ? firstChild(major, 'ea') : null;
			const minorExtended = minor ? firstChild(minor, 'ea') : null;
			theme.majorFont = (majorLatin ? attrOf(majorLatin, 'typeface') : null) ?? (majorExtended ? attrOf(majorExtended, 'typeface') : null);
			theme.minorFont = (minorLatin ? attrOf(minorLatin, 'typeface') : null) ?? (minorExtended ? attrOf(minorExtended, 'typeface') : null);
		}
	} catch {
		// A damaged theme leaves the default palette in place; the slide itself still renders.
	}
	return theme;
}

function safeFontFamily(name: string | null): string {
	if (!name) return 'sans-serif';
	const trimmed = name.trim();
	if (!trimmed || trimmed.startsWith('+')) return 'sans-serif';
	if (/[^\w\s\u4e00-\u9fff-]/u.test(trimmed)) return 'sans-serif';
	return `"${trimmed}", sans-serif`;
}

function resolveTypeface(typeface: string | null, theme: PptxTheme): string {
	if (!typeface) return 'sans-serif';
	if (typeface === '+mj-lt' || typeface === '+mj-ea' || typeface === '+mj-cs') return safeFontFamily(theme.majorFont);
	if (typeface === '+mn-lt' || typeface === '+mn-ea' || typeface === '+mn-cs') return safeFontFamily(theme.minorFont);
	return safeFontFamily(typeface);
}

function fontCssSize(pt: number): string {
	const px = Math.max(4, Math.min(400, pt)) * (96 / 72);
	return `calc(var(--anyview-pptx-scale, 1) * ${Math.round(px * 100) / 100}px)`;
}

function scaledPx(px: number): string {
	return `calc(var(--anyview-pptx-scale, 1) * ${Math.round(px * 100) / 100}px)`;
}

type RunStyle = {
	sizeHundredthsPt: number;
	bold: boolean;
	italic: boolean;
	underline: boolean;
	strike: boolean;
	color: string | null;
	family: string;
};

function parseRunProps(rPr: XmlElement | null, theme: PptxTheme, inherited: RunStyle | null): RunStyle {
	const base: RunStyle = inherited ?? {
		sizeHundredthsPt: 1800,
		bold: false,
		italic: false,
		underline: false,
		strike: false,
		color: null,
		family: 'sans-serif',
	};
	if (!rPr) return { ...base };
	const sz = attrOf(rPr, 'sz');
	const bold = attrOf(rPr, 'b');
	const italic = attrOf(rPr, 'i');
	const underline = attrOf(rPr, 'u');
	const strike = attrOf(rPr, 'strike');
	const color = parseFill(rPr, theme);
	const latin = firstChild(rPr, 'latin');
	const ea = firstChild(rPr, 'ea');
	const typeface = (latin ? attrOf(latin, 'typeface') : null) ?? (ea ? attrOf(ea, 'typeface') : null);
	return {
		sizeHundredthsPt: sz && /^\d+$/.test(sz) ? Number(sz) : base.sizeHundredthsPt,
		bold: bold === null ? base.bold : !['0', 'false'].includes(bold.toLowerCase()),
		italic: italic === null ? base.italic : !['0', 'false'].includes(italic.toLowerCase()),
		underline: underline === null ? base.underline : underline !== 'none' && underline !== '0',
		strike: strike === null ? base.strike : strike !== 'noStrike' && strike !== '0',
		color: color ?? base.color,
		family: typeface ? resolveTypeface(typeface, theme) : base.family,
	};
}

function applyRunStyle(span: HTMLElement, style: RunStyle): void {
	const decorations: string[] = [];
	if (style.underline) decorations.push('underline');
	if (style.strike) decorations.push('line-through');
	css(span, {
		'font-size': fontCssSize(style.sizeHundredthsPt / 100),
		'font-weight': style.bold ? '700' : null,
		'font-style': style.italic ? 'italic' : null,
		'text-decoration': decorations.length > 0 ? decorations.join(' ') : null,
		color: style.color,
		'font-family': style.family || null,
	});
}

function renderTextBody(ctx: RenderCtx, txBody: XmlElement, parent: HTMLElement): void {
	const bodyPr = firstChild(txBody, 'bodyPr');
	const anchor = bodyPr ? (attrOf(bodyPr, 'anchor') ?? 't') : 't';
	const inset = (name: string, fallback: number): number => {
		const raw = bodyPr ? attrOf(bodyPr, name) : null;
		if (raw && /^-?\d+$/.test(raw)) return Number(raw) / EMU_PER_PX;
		return fallback / EMU_PER_PX;
	};
	const left = Math.max(0, inset('lIns', 91440));
	const top = Math.max(0, inset('tIns', 45720));
	const right = Math.max(0, inset('rIns', 91440));
	const bottom = Math.max(0, inset('bIns', 45720));
	css(parent, {
		padding: `${scaledPx(top)} ${scaledPx(right)} ${scaledPx(bottom)} ${scaledPx(left)}`,
		display: 'flex',
		'flex-direction': 'column',
		'justify-content': anchor === 'ctr' || anchor === 'middle' ? 'center' : anchor === 'b' ? 'flex-end' : 'flex-start',
		gap: scaledPx(2),
	});

	const paragraphs = childElements(txBody, 'p');
	for (const p of paragraphs) {
		const pPr = firstChild(p, 'pPr');
		const align = pPr ? attrOf(pPr, 'algn') : null;
		const defRPr = pPr ? firstChild(pPr, 'defRPr') : null;
		const base = parseRunProps(defRPr, ctx.theme, null);
		const pNode = element(ctx.doc, 'div', { cls: 'anyview-pptx-p', parent });
		const marL = pPr ? attrOf(pPr, 'marL') : null;
		css(pNode, {
			'text-align': align === 'ctr' ? 'center' : align === 'r' ? 'right' : align === 'just' || align === 'dist' ? 'justify' : 'left',
			'white-space': 'pre-wrap',
			'overflow-wrap': 'anywhere',
			'line-height': '1.2',
			'margin-left': marL && /^\d+$/.test(marL) && Number(marL) > 0 ? scaledPx(Number(marL) / EMU_PER_PX) : null,
		});
		const bulletChar = pPr ? firstChild(pPr, 'buChar') : null;
		const bulletAuto = pPr ? firstChild(pPr, 'buAutoNum') : null;
		const hasBulletNone = pPr ? firstChild(pPr, 'buNone') !== null : false;
		let bullet = '';
		if (!hasBulletNone) {
			if (bulletChar) bullet = attrOf(bulletChar, 'char') ?? '•';
			else if (bulletAuto) bullet = '•';
		}
		if (bullet) {
			const mark = element(ctx.doc, 'span', { cls: 'anyview-pptx-bullet', text: `${bullet} `, parent: pNode });
			css(mark, { 'font-size': fontCssSize(base.sizeHundredthsPt / 100), 'font-family': base.family });
		}
		let hasContent = false;
		for (const child of childElements(p)) {
			const name = child.localName || child.nodeName.split(':').pop() || '';
			if (name === 'r' || name === 'fld') {
				const rPr = firstChild(child, 'rPr');
				const t = firstChild(child, 't');
				if (!t) continue;
				const text = textContentOf(t);
				const style = parseRunProps(rPr, ctx.theme, base);
				const span = element(ctx.doc, 'span', { parent: pNode });
				applyRunStyle(span, style);
				span.textContent = text;
				if (text) hasContent = true;
			} else if (name === 'br') {
				pNode.appendChild(element(ctx.doc, 'br'));
				hasContent = true;
			} else if (name === 'endParaRPr') {
				// Marks paragraph end; nothing visible.
			}
		}
		if (!hasContent && pNode.childNodes.length === 0) pNode.appendChild(element(ctx.doc, 'br'));
	}
}

function placeholderOf(el: XmlElement): { type: string; idx: string } | null {
	const ph = firstDescendant(el, 'ph');
	if (!ph) return null;
	return {
		type: (attrOf(ph, 'type') ?? 'body').toLowerCase(),
		idx: attrOf(ph, 'idx') ?? '0',
	};
}

async function placeholderBoxes(pkg: OoxmlPackage, part: string | null): Promise<Map<string, Box>> {
	const result = new Map<string, Box>();
	if (!part || !pkg.hasPart(part)) return result;
	try {
		const doc = await pkg.readXml(part);
		for (const sp of descendantsOf(rootOf(doc), 'sp')) {
			const ph = placeholderOf(sp);
			if (!ph) continue;
			const spPr = firstChild(sp, 'spPr');
			const xfrm = spPr ? firstChild(spPr, 'xfrm') : null;
			const box = parseXfrm(xfrm).box;
			if (!box) continue;
			if (!result.has(`idx:${ph.idx}`)) result.set(`idx:${ph.idx}`, box);
			if (!result.has(`type:${ph.type}`)) result.set(`type:${ph.type}`, box);
		}
	} catch {
		// A missing or damaged layout simply contributes no inherited geometry.
	}
	return result;
}

function boxStyle(node: HTMLElement, box: Box, slide: { cx: number; cy: number }, rot: number, flipH: boolean, flipV: boolean): void {
	const left = Math.max(0, Math.min(100, (box.x / slide.cx) * 100));
	const top = Math.max(0, Math.min(100, (box.y / slide.cy) * 100));
	const width = Math.max(0, Math.min(100, (box.width / slide.cx) * 100));
	const height = Math.max(0, Math.min(100, (box.height / slide.cy) * 100));
	const transforms: string[] = [];
	if (rot) transforms.push(`rotate(${rot}deg)`);
	if (flipH || flipV) transforms.push(`scale(${flipH ? -1 : 1}, ${flipV ? -1 : 1})`);
	css(node, {
		position: 'absolute',
		left: `${left}%`,
		top: `${top}%`,
		width: `${width}%`,
		height: `${height}%`,
		'box-sizing': 'border-box',
		transform: transforms.length > 0 ? transforms.join(' ') : null,
	});
}

type MapBox = (box: Box) => Box;

async function renderShapeElement(
	ctx: RenderCtx,
	layer: HTMLElement,
	el: XmlElement,
	mapBox: MapBox,
	slide: { cx: number; cy: number },
	inherited: Map<string, Box>,
): Promise<void> {
	const name = el.localName || el.nodeName.split(':').pop() || '';
	if (name === 'grpSp') {
		const grpSpPr = firstChild(el, 'grpSpPr');
		const xfrm = grpSpPr ? firstChild(grpSpPr, 'xfrm') : null;
		const parsed = parseXfrm(xfrm);
		if (parsed.box && parsed.chExtW > 0 && parsed.chExtH > 0) {
			const groupBox = parsed.box;
			const childMap: MapBox = (box) => {
				const x = groupBox.x + ((box.x - parsed.chOffX) * groupBox.width) / parsed.chExtW;
				const y = groupBox.y + ((box.y - parsed.chOffY) * groupBox.height) / parsed.chExtH;
				const width = (box.width * groupBox.width) / parsed.chExtW;
				const height = (box.height * groupBox.height) / parsed.chExtH;
				return mapBox({ x, y, width, height });
			};
			for (const child of childElements(el)) {
				const cname = child.localName || child.nodeName.split(':').pop() || '';
				if (cname === 'nvGrpSpPr' || cname === 'grpSpPr') continue;
				await renderShapeElement(ctx, layer, child, childMap, slide, inherited);
			}
		}
		return;
	}
	if (name === 'sp' || name === 'cxnSp') {
		const spPr = firstChild(el, 'spPr');
		const xfrm = spPr ? firstChild(spPr, 'xfrm') : null;
		let info = parseXfrm(xfrm);
		const ph = placeholderOf(el);
		if (!info.box && ph) {
			const inheritedBox = inherited.get(`idx:${ph.idx}`) ?? inherited.get(`type:${ph.type}`) ?? null;
			if (inheritedBox) info = { ...info, box: inheritedBox };
		}
		if (!info.box) return;
		const box = mapBox(info.box);
		if (box.width <= 0 && box.height <= 0) return;
		const shape = element(ctx.doc, 'div', { cls: 'anyview-pptx-shape', parent: layer });
		boxStyle(shape, box, slide, info.rot, info.flipH, info.flipV);
		const geom = spPr ? firstChild(spPr, 'prstGeom') : null;
		const preset = geom ? (attrOf(geom, 'prst') ?? 'rect') : 'rect';
		const fill = parseFill(spPr, ctx.theme);
		const line = parseLine(spPr, ctx.theme);
		const isLine = preset.startsWith('line') || preset.includes('Connector');
		const shapeRules: Record<string, string | null> = {
			'background-color': fill,
		};
		if (preset === 'ellipse' || preset === 'circle') shapeRules['border-radius'] = '50%';
		else if (preset === 'roundRect') shapeRules['border-radius'] = '10%';
		else if (preset === 'triangle') shapeRules['clip-path'] = 'polygon(50% 0, 100% 100%, 0 100%)';
		else if (preset === 'diamond') shapeRules['clip-path'] = 'polygon(50% 0, 100% 50%, 50% 100%, 0 50%)';
		else if (isLine) {
			const lineColor = line?.color ?? fill ?? '#333333';
			const borderWidth = Math.max(1, line?.widthPx ?? 1);
			shapeRules['background-color'] = 'transparent';
			shapeRules['border-top'] = `${borderWidth}px solid ${lineColor}`;
			shapeRules.height = `${Math.max(1, borderWidth)}px`;
		}
		if (line && !isLine) shapeRules.border = `${line.widthPx}px solid ${line.color}`;
		css(shape, shapeRules);
		const txBody = firstChild(el, 'txBody');
		if (txBody) {
			const textLayer = element(ctx.doc, 'div', { cls: 'anyview-pptx-text', parent: shape });
			css(textLayer, { width: '100%', height: '100%', 'box-sizing': 'border-box', overflow: 'visible' });
			renderTextBody(ctx, txBody, textLayer);
		}
		return;
	}
	if (name === 'pic') {
		const spPr = firstChild(el, 'spPr');
		const xfrm = spPr ? firstChild(spPr, 'xfrm') : null;
		const info = parseXfrm(xfrm);
		if (!info.box) return;
		const blipFill = firstChild(el, 'blipFill');
		const blip = blipFill ? firstChild(blipFill, 'blip') : null;
		const relId = blip ? relIdOf(blip, 'embed') ?? relIdOf(blip, 'link') : null;
		const rel = relId ? ctx.rels.get(relId) : undefined;
		if (!rel || rel.type.toLowerCase().includes('external')) return;
		const url = await ctx.pkg.imageUrl(rel.target);
		if (!url) return;
		const box = mapBox(info.box);
		const img = element(ctx.doc, 'img', { cls: 'anyview-pptx-image', parent: layer });
		boxStyle(img, box, slide, info.rot, info.flipH, info.flipV);
		const nv = firstDescendant(el, 'cNvPr');
		img.alt = (nv ? attrOf(nv, 'descr') ?? attrOf(nv, 'name') : null) ?? '幻灯片图片';
		img.src = url;
		css(img, { 'object-fit': 'fill' });
		return;
	}
	if (name === 'graphicFrame') {
		const xfrm = firstChild(el, 'xfrm');
		const info = parseXfrm(xfrm);
		if (!info.box) return;
		const box = mapBox(info.box);
		const tbl = firstDescendant(el, 'tbl');
		const chart = firstDescendant(el, 'chart');
		if (tbl) {
			await renderTable(ctx, layer, tbl, box, slide);
		} else if (chart) {
			const placeholder = element(ctx.doc, 'div', {
				cls: 'anyview-pptx-chart-placeholder',
				text: '[图表]',
				parent: layer,
			});
			boxStyle(placeholder, box, slide, info.rot, info.flipH, info.flipV);
			css(placeholder, {
				display: 'flex',
				'align-items': 'center',
				'justify-content': 'center',
				color: 'var(--text-muted)',
				border: '1px dashed var(--background-modifier-border)',
				'font-size': scaledPx(14),
			});
		}
		return;
	}
}

async function renderTable(
	ctx: RenderCtx,
	layer: HTMLElement,
	tbl: XmlElement,
	box: Box,
	slide: { cx: number; cy: number },
): Promise<void> {
	const table = element(ctx.doc, 'table', { cls: 'anyview-pptx-table', parent: layer });
	boxStyle(table, box, slide, 0, false, false);
	css(table, { 'border-collapse': 'collapse', 'table-layout': 'fixed' });
	const grid = firstChild(tbl, 'tblGrid');
	const widths = grid ? childElements(grid, 'gridCol').map((col) => Number(attrOf(col, 'w') ?? '0') || 0) : [];
	const totalWidth = widths.reduce((sum, value) => sum + value, 0);
	const colgroup = element(ctx.doc, 'colgroup', { parent: table });
	widths.forEach((value) => {
		const col = element(ctx.doc, 'col', { parent: colgroup });
		if (totalWidth > 0) css(col, { width: `${(value / totalWidth) * 100}%` });
	});
	const tbody = element(ctx.doc, 'tbody', { parent: table });
	for (const trEl of childElements(tbl, 'tr')) {
		const tr = element(ctx.doc, 'tr', { parent: tbody });
		const h = attrOf(trEl, 'h');
		if (h && /^\d+$/.test(h)) css(tr, { height: scaledPx(Number(h) / EMU_PER_PX) });
		for (const tcEl of childElements(trEl, 'tc')) {
			const tcPr = firstChild(tcEl, 'tcPr');
			const hMerge = tcPr ? firstChild(tcPr, 'hMerge') : null;
			const vMerge = tcPr ? firstChild(tcPr, 'vMerge') : null;
			if ((hMerge && ['1', 'true'].includes((attrOf(hMerge, 'val') ?? '1').toLowerCase())) ||
				(vMerge && ['1', 'true'].includes((attrOf(vMerge, 'val') ?? '1').toLowerCase()))) continue;
			const td = element(ctx.doc, 'td', { parent: tr });
			const fill = parseFill(tcPr, ctx.theme);
			css(td, {
				border: '1px solid rgba(127, 127, 127, 0.45)',
				'vertical-align': 'middle',
				'box-sizing': 'border-box',
				'background-color': fill,
			});
			const gridSpan = tcPr ? attrOf(tcPr, 'gridSpan') : null;
			if (gridSpan && /^\d+$/.test(gridSpan) && Number(gridSpan) > 1) {
				td.colSpan = Number(gridSpan);
				td.setAttribute('colspan', gridSpan);
			}
			const rowSpan = tcPr ? attrOf(tcPr, 'rowSpan') : null;
			if (rowSpan && /^\d+$/.test(rowSpan) && Number(rowSpan) > 1) {
				td.rowSpan = Number(rowSpan);
				td.setAttribute('rowspan', rowSpan);
			}
			const txBody = firstChild(tcEl, 'txBody');
			if (txBody) {
				const cellBody = element(ctx.doc, 'div', { cls: 'anyview-pptx-cell', parent: td });
				css(cellBody, { width: '100%', height: '100%' });
				renderTextBody(ctx, txBody, cellBody);
			}
		}
	}
}

async function renderSlide(
	pkg: OoxmlPackage,
	entry: SlideEntry,
	slideEl: HTMLElement,
	doc: Document,
	theme: PptxTheme,
	slideSize: { cx: number; cy: number },
): Promise<void> {
	const slideDoc = await pkg.readXml(entry.part);
	const root = rootOf(slideDoc);
	const rels = await pkg.relationships(entry.part);
	let layoutPart: string | null = null;
	let masterPart: string | null = null;
	for (const rel of rels.values()) {
		if (rel.type.endsWith('/slideLayout')) {
			layoutPart = rel.target;
			break;
		}
	}
	if (layoutPart) {
		const layoutRels = await pkg.relationships(layoutPart);
		for (const rel of layoutRels.values()) {
			if (rel.type.endsWith('/slideMaster')) {
				masterPart = rel.target;
				break;
			}
		}
	}
	const layoutBoxes = await placeholderBoxes(pkg, layoutPart);
	const masterBoxes = await placeholderBoxes(pkg, masterPart);
	const inherited = new Map<string, Box>([...masterBoxes, ...layoutBoxes]);
	const cSld = firstChild(root, 'cSld');
	let background: string | null = parseBackground(cSld, theme);
	if (!background && layoutPart) {
		try {
			const layoutDoc = await pkg.readXml(layoutPart);
			background = parseBackground(firstChild(rootOf(layoutDoc), 'cSld'), theme);
		} catch { /* keep default */ }
	}
	if (!background && masterPart) {
		try {
			const masterDoc = await pkg.readXml(masterPart);
			background = parseBackground(firstChild(rootOf(masterDoc), 'cSld'), theme);
		} catch { /* keep default */ }
	}
	css(slideEl, { 'background-color': background ?? '#ffffff', color: '#000000' });
	const ctx: RenderCtx = { pkg, doc, slidePart: entry.part, rels, theme, slideEl };
	const spTree = cSld ? firstChild(cSld, 'spTree') : null;
	if (!spTree) return;
	const layer = element(doc, 'div', { cls: 'anyview-pptx-shapes', parent: slideEl });
	css(layer, { position: 'absolute', inset: '0' });
	for (const child of childElements(spTree)) {
		const name = child.localName || child.nodeName.split(':').pop() || '';
		if (name === 'nvGrpSpPr' || name === 'grpSpPr') continue;
		await renderShapeElement(ctx, layer, child, (box) => box, slideSize, inherited);
	}
}

export async function renderPptx(snapshot: Snapshot, ctx: Context): Promise<Display> {
	const limits = ctx.resourceHost?.mobile ? MOBILE_LIMITS : DESKTOP_LIMITS;
	const pkg = await OoxmlPackage.open(snapshot.bytes, 'pptx', limits);
	const hostDoc = documentOf(ctx.host);
	const chrome = createReadonlyChrome(ctx.host);
	const abort = new AbortController();
	let scaleObserver: ResizeObserver | null = null;
	try {
		const presDoc = await pkg.readXml(pkg.mainPart);
		const presRoot = rootOf(presDoc);
		const sldSz = firstChild(presRoot, 'sldSz');
		const cx = Number(sldSz ? attrOf(sldSz, 'cx') ?? DEFAULT_SLIDE.cx : DEFAULT_SLIDE.cx) || DEFAULT_SLIDE.cx;
		const cy = Number(sldSz ? attrOf(sldSz, 'cy') ?? DEFAULT_SLIDE.cy : DEFAULT_SLIDE.cy) || DEFAULT_SLIDE.cy;
		const slideSize = { cx, cy };
		const presRels = await pkg.relationships(pkg.mainPart);
		const slides: SlideEntry[] = [];
		const sldIdLst = firstChild(presRoot, 'sldIdLst');
		if (sldIdLst) {
			for (const sldId of childElements(sldIdLst, 'sldId')) {
				const relId = relIdOf(sldId, 'id');
				const rel = relId ? presRels.get(relId) : undefined;
				if (!rel || !pkg.hasPart(rel.target)) continue;
				slides.push({ part: rel.target, title: `第 ${slides.length + 1} 页` });
			}
		}
		if (slides.length === 0) {
			element(hostDoc, 'div', {
				cls: 'anyview-pptx-empty',
				text: '此演示文稿没有可显示的幻灯片。',
				parent: chrome.body,
			});
			return new SimpleReadonlyDisplay(chrome.root, () => pkg.dispose());
		}
		let layoutPart: string | null = null;
		const firstRels = await pkg.relationships(slides[0]!.part);
		for (const rel of firstRels.values()) {
			if (rel.type.endsWith('/slideLayout')) {
				layoutPart = rel.target;
				break;
			}
		}
		let masterPart: string | null = null;
		if (layoutPart) {
			const layoutRels = await pkg.relationships(layoutPart);
			for (const rel of layoutRels.values()) {
				if (rel.type.endsWith('/slideMaster')) {
					masterPart = rel.target;
					break;
				}
			}
		}
		const theme = await loadTheme(pkg, masterPart);

		// The pager floats at the bottom of the preview, appearing on hover or focus; ← → step the pages.
		// It hangs on the shell, not the scrolling stage, so it stays in view whatever page is shown.
		const stage = element(hostDoc, 'div', { cls: 'anyview-pptx-stage', parent: chrome.body });
		const nav = element(hostDoc, 'div', { cls: 'anyview-pptx-nav', parent: chrome.root });
		const prev = element(hostDoc, 'button', { text: '‹', cls: 'anyview-pptx-page-button', attr: { type: 'button' }, parent: nav });
		const pageLabel = element(hostDoc, 'span', { cls: 'anyview-pptx-page-label', parent: nav });
		pageLabel.setAttribute('aria-live', 'polite');
		const next = element(hostDoc, 'button', { text: '›', cls: 'anyview-pptx-page-button', attr: { type: 'button' }, parent: nav });
		const slideEl = element(hostDoc, 'div', { cls: 'anyview-pptx-slide', parent: stage });
		css(slideEl, {
			'aspect-ratio': `${cx} / ${cy}`,
			width: '100%',
			position: 'relative',
			overflow: 'hidden',
			flex: '0 0 auto',
		});
		const baseWidth = cx / EMU_PER_PX;

		const updateScale = (): void => {
			const width = slideEl.clientWidth || ctx.host.clientWidth || baseWidth;
			const scale = width > 0 ? width / baseWidth : 1;
			slideEl.style.setProperty('--anyview-pptx-scale', String(scale));
		};
		updateScale();
		const ResizeObserverCtor = hostDoc.defaultView?.ResizeObserver;
		if (typeof ResizeObserverCtor === 'function') {
			scaleObserver = new ResizeObserverCtor(() => updateScale());
			scaleObserver.observe(slideEl);
		}

		let current = 1;
		let generation = 0;
		const renderPage = async (page: number): Promise<void> => {
			const run = ++generation;
			current = Math.max(1, Math.min(slides.length, Math.round(page)));
			pageLabel.textContent = `${current} / ${slides.length}`;
			prev.disabled = current <= 1;
			next.disabled = current >= slides.length;
			clear(slideEl);
			const entry = slides[current - 1];
			if (!entry) return;
			try {
				await renderSlide(pkg, entry, slideEl, hostDoc, theme, slideSize);
				if (run !== generation || abort.signal.aborted) return;
				updateScale();
			} catch (error) {
				if (run !== generation || abort.signal.aborted) return;
				clear(slideEl);
				const message = error instanceof Error ? error.message : String(error);
				element(hostDoc, 'div', { cls: 'anyview-error', text: `无法显示幻灯片：${message}`, parent: slideEl });
				ctx.warn(`无法显示第 ${current} 页：${message}`);
			}
		};
		prev.addEventListener('click', () => {
			void renderPage(current - 1);
		}, { signal: abort.signal });
		next.addEventListener('click', () => {
			void renderPage(current + 1);
		}, { signal: abort.signal });
		slideEl.addEventListener('keydown', (event) => {
			if (event.key === 'ArrowLeft' || event.key === 'PageUp') {
				event.preventDefault();
				void renderPage(current - 1);
			} else if (event.key === 'ArrowRight' || event.key === 'PageDown' || event.key === ' ') {
				event.preventDefault();
				void renderPage(current + 1);
			}
		}, { signal: abort.signal });
		slideEl.setAttribute('tabindex', '0');
		slideEl.setAttribute('role', 'group');
		const slideLabel = element(hostDoc, 'span', {
			cls: 'anyview-visually-hidden',
			text: '幻灯片只读预览',
			attr: { id: `anyview-pptx-label-${Math.random().toString(36).slice(2, 9)}` },
			parent: chrome.root,
		});
		slideEl.setAttribute('aria-labelledby', slideLabel.id);

		await renderPage(1);
		if (abort.signal.aborted) throw new AppError('cancelled', '显示已取消');
		pkg.warnings.forEach((warning) => ctx.warn(warning));
		showWarnings(chrome.root, pkg.warnings);

		const paging: Paging = {
			get pageCount() {
				return slides.length;
			},
			get page() {
				return current;
			},
			goTo: async (page: number) => {
				await renderPage(page);
			},
		};
		const display: Display = {
			paging,
			statusParts: () => ['只读', `第 ${current} / ${slides.length} 页`],
			resize() {
				updateScale();
			},
			dispose() {
				abort.abort();
				scaleObserver?.disconnect();
				scaleObserver = null;
				pkg.dispose();
				clear(slideEl);
				clear(chrome.root);
				chrome.root.remove();
			},
		};
		return display;
	} catch (error) {
		abort.abort();
		scaleObserver?.disconnect();
		pkg.dispose();
		chrome.root.remove();
		throw error;
	}
}
