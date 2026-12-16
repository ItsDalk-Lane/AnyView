/**
 * Lightweight read-only DOCX renderer. Reads the OOXML package directly and
 * builds safe DOM nodes: paragraphs, headings, lists, tables, embedded
 * pictures, headers and footers. No macros, no remote resources, no scripts.
 */
import type { Element as XmlElement } from '@xmldom/xmldom';
import type { Context, Display, Snapshot } from '../../core/contracts';
import { AppError } from '../../core/contracts';
import { documentOf, element } from '../../core/dom';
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

type RunStyle = {
	bold?: boolean;
	italic?: boolean;
	underline?: boolean;
	strike?: boolean;
	color?: string;
	sizeHalfPoints?: number;
	vertAlign?: string;
};

type ParagraphStyle = {
	id: string;
	name: string;
	basedOn?: string;
	alignment?: string;
	indentLeftTwips?: number;
	spacingBeforeTwips?: number;
	spacingAfterTwips?: number;
	run: RunStyle;
	numbering?: { numId: string; level: number };
};

type HeadingLevel = 0 | 1 | 2 | 3 | 4 | 5 | 6;

type NumberingLevel = {
	start: number;
	format: string;
	text: string;
	indentLeftTwips?: number;
};

type NumberingDef = {
	numId: string;
	levels: Map<number, NumberingLevel>;
};

type RenderContext = {
	pkg: OoxmlPackage;
	rels: Map<string, Relationship>;
	partPath: string;
	doc: Document;
	numbering: Map<string, NumberingDef>;
	counters: Map<string, number[]>;
	styles: Map<string, ParagraphStyle>;
	images: number;
};

function parseBooleanElement(parent: XmlElement | null, name: string): boolean | undefined {
	if (!parent) return undefined;
	const child = firstChild(parent, name);
	if (!child) return undefined;
	const val = attrOf(child, 'val');
	if (val === null) return true;
	return !['0', 'false', 'off', 'none'].includes(val.toLowerCase());
}

function parseRunStyle(rPr: XmlElement | null): RunStyle {
	const style: RunStyle = {};
	if (!rPr) return style;
	const bold = parseBooleanElement(rPr, 'b');
	if (bold !== undefined) style.bold = bold;
	const italic = parseBooleanElement(rPr, 'i');
	if (italic !== undefined) style.italic = italic;
	const underline = parseBooleanElement(rPr, 'u');
	if (underline !== undefined) style.underline = underline;
	const strike = parseBooleanElement(rPr, 'strike');
	if (strike !== undefined) style.strike = strike;
	const color = firstChild(rPr, 'color');
	const colorVal = color ? attrOf(color, 'val') : null;
	if (colorVal && /^[0-9a-f]{6}$/i.test(colorVal) && colorVal.toLowerCase() !== 'auto') style.color = `#${colorVal}`;
	const size = firstChild(rPr, 'sz');
	const sizeVal = size ? attrOf(size, 'val') : null;
	if (sizeVal && /^\d+$/.test(sizeVal)) style.sizeHalfPoints = Number(sizeVal);
	const vertAlign = firstChild(rPr, 'vertAlign');
	const vertVal = vertAlign ? attrOf(vertAlign, 'val') : null;
	if (vertVal) style.vertAlign = vertVal;
	return style;
}

function mergeRunStyle(base: RunStyle, override: RunStyle): RunStyle {
	return { ...base, ...override };
}

function parseParagraphProps(pPr: XmlElement | null): {
	styleId?: string;
	alignment?: string;
	indentLeftTwips?: number;
	spacingBeforeTwips?: number;
	spacingAfterTwips?: number;
	run: RunStyle;
	numbering?: { numId: string; level: number };
} {
	if (!pPr) return { run: {} };
	const pStyle = firstChild(pPr, 'pStyle');
	const styleId = pStyle ? attrOf(pStyle, 'val') ?? undefined : undefined;
	const jc = firstChild(pPr, 'jc');
	const alignment = jc ? attrOf(jc, 'val') ?? undefined : undefined;
	const ind = firstChild(pPr, 'ind');
	let indentLeftTwips: number | undefined;
	if (ind) {
		const left = attrOf(ind, 'left') ?? attrOf(ind, 'start');
		if (left && /^\d+$/.test(left)) indentLeftTwips = Number(left);
	}
	const spacing = firstChild(pPr, 'spacing');
	let spacingBeforeTwips: number | undefined;
	let spacingAfterTwips: number | undefined;
	if (spacing) {
		const before = attrOf(spacing, 'before');
		const after = attrOf(spacing, 'after');
		if (before && /^\d+$/.test(before)) spacingBeforeTwips = Number(before);
		if (after && /^\d+$/.test(after)) spacingAfterTwips = Number(after);
	}
	const numPr = firstChild(pPr, 'numPr');
	let numbering: { numId: string; level: number } | undefined;
	if (numPr) {
		const numIdEl = firstChild(numPr, 'numId');
		const ilvlEl = firstChild(numPr, 'ilvl');
		const numId = numIdEl ? attrOf(numIdEl, 'val') : null;
		const ilvl = ilvlEl ? attrOf(ilvlEl, 'val') : null;
		if (numId && numId !== '0') numbering = { numId, level: ilvl && /^\d+$/.test(ilvl) ? Number(ilvl) : 0 };
	}
	return {
		styleId,
		alignment,
		indentLeftTwips,
		spacingBeforeTwips,
		spacingAfterTwips,
		run: parseRunStyle(firstChild(pPr, 'rPr')),
		numbering,
	};
}

async function loadStyles(pkg: OoxmlPackage, stylesPart: string | null): Promise<Map<string, ParagraphStyle>> {
	const raw = new Map<string, ParagraphStyle & { basedOn?: string }>();
	if (!stylesPart || !pkg.hasPart(stylesPart)) return new Map();
	const doc = await pkg.readXml(stylesPart);
	for (const styleEl of descendantsOf(rootOf(doc), 'style')) {
		const type = attrOf(styleEl, 'type');
		if (type && type !== 'paragraph') continue;
		const id = attrOf(styleEl, 'styleId');
		if (!id) continue;
		const nameEl = firstChild(styleEl, 'name');
		const name = (nameEl ? attrOf(nameEl, 'val') : null) ?? id;
		const basedOnEl = firstChild(styleEl, 'basedOn');
		const basedOn = basedOnEl ? attrOf(basedOnEl, 'val') ?? undefined : undefined;
		const pPr = firstChild(styleEl, 'pPr');
		const direct = parseParagraphProps(pPr);
		raw.set(id, {
			id,
			name,
			basedOn,
			alignment: direct.alignment,
			indentLeftTwips: direct.indentLeftTwips,
			spacingBeforeTwips: direct.spacingBeforeTwips,
			spacingAfterTwips: direct.spacingAfterTwips,
			run: direct.run,
			numbering: direct.numbering,
		});
	}
	const resolved = new Map<string, ParagraphStyle>();
	const resolve = (id: string, seen: Set<string>): ParagraphStyle => {
		const cached = resolved.get(id);
		if (cached) return cached;
		const style = raw.get(id);
		if (!style || seen.has(id)) return { id, name: id, run: {} };
		seen.add(id);
		let base: ParagraphStyle = { id, name: style.name, run: {} };
		if (style.basedOn) {
			const parent = raw.get(style.basedOn);
			if (parent) base = resolve(parent.id, seen);
		}
		const merged: ParagraphStyle = {
			id,
			name: style.name,
			basedOn: style.basedOn,
			alignment: style.alignment ?? base.alignment,
			indentLeftTwips: style.indentLeftTwips ?? base.indentLeftTwips,
			spacingBeforeTwips: style.spacingBeforeTwips ?? base.spacingBeforeTwips,
			spacingAfterTwips: style.spacingAfterTwips ?? base.spacingAfterTwips,
			run: mergeRunStyle(base.run, style.run),
			numbering: style.numbering ?? base.numbering,
		};
		resolved.set(id, merged);
		return merged;
	};
	for (const id of raw.keys()) resolve(id, new Set());
	return resolved;
}

function headingLevelOf(style: ParagraphStyle | null): HeadingLevel {
	if (!style) return 0;
	const name = style.name.toLowerCase();
	const id = style.id.toLowerCase();
	if (name === 'title' || id === 'title' || name === '标题') return 1;
	const match = `${name} ${id}`.match(/heading\s*([1-6])|标题\s*([1-6])/);
	if (match) return Number(match[1] ?? match[2]) as HeadingLevel;
	if (name === 'subtitle' || name === '副标题') return 2;
	return 0;
}

async function loadNumbering(pkg: OoxmlPackage, part: string | null): Promise<Map<string, NumberingDef>> {
	const result = new Map<string, NumberingDef>();
	if (!part || !pkg.hasPart(part)) return result;
	const doc = await pkg.readXml(part);
	const abstracts = new Map<string, Map<number, NumberingLevel>>();
	for (const absEl of descendantsOf(rootOf(doc), 'abstractNum')) {
		const id = attrOf(absEl, 'abstractNumId');
		if (id === null) continue;
		const levels = new Map<number, NumberingLevel>();
		for (const lvlEl of childElements(absEl, 'lvl')) {
			const ilvl = attrOf(lvlEl, 'ilvl');
			if (ilvl === null || !/^\d+$/.test(ilvl)) continue;
			const startEl = firstChild(lvlEl, 'start');
			const fmtEl = firstChild(lvlEl, 'numFmt');
			const textEl = firstChild(lvlEl, 'lvlText');
			const pPr = firstChild(lvlEl, 'pPr');
			const ind = pPr ? firstChild(pPr, 'ind') : null;
			const left = ind ? attrOf(ind, 'left') ?? attrOf(ind, 'start') : null;
			levels.set(Number(ilvl), {
				start: startEl ? Number(attrOf(startEl, 'val') ?? '1') || 1 : 1,
				format: (fmtEl ? attrOf(fmtEl, 'val') : null) ?? 'decimal',
				text: (textEl ? attrOf(textEl, 'val') : null) ?? '',
				indentLeftTwips: left && /^\d+$/.test(left) ? Number(left) : undefined,
			});
		}
		abstracts.set(id, levels);
	}
	for (const numEl of descendantsOf(rootOf(doc), 'num')) {
		const numId = attrOf(numEl, 'numId');
		const absEl = firstChild(numEl, 'abstractNumId');
		const absId = absEl ? attrOf(absEl, 'val') : null;
		if (numId === null || absId === null) continue;
		const levels = new Map(abstracts.get(absId) ?? []);
		for (const override of childElements(numEl, 'lvlOverride')) {
			const ilvl = attrOf(override, 'ilvl');
			const startEl = firstChild(override, 'startOverride');
			if (ilvl !== null && startEl) {
				const existing = levels.get(Number(ilvl)) ?? { start: 1, format: 'decimal', text: '' };
				levels.set(Number(ilvl), { ...existing, start: Number(attrOf(startEl, 'val') ?? '1') || 1 });
			}
		}
		result.set(numId, { numId, levels });
	}
	return result;
}

function toRoman(value: number): string {
	const numerals: Array<[number, string]> = [
		[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'],
		[50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i'],
	];
	let rest = Math.max(1, value);
	let out = '';
	for (const [number, numeral] of numerals) {
		while (rest >= number) {
			out += numeral;
			rest -= number;
		}
	}
	return out;
}

function toLetters(value: number): string {
	let rest = Math.max(1, value);
	let out = '';
	while (rest > 0) {
		rest--;
		out = String.fromCharCode(97 + (rest % 26)) + out;
		rest = Math.floor(rest / 26);
	}
	return out;
}

function formatNumber(value: number, format: string): string {
	switch (format) {
		case 'lowerLetter': return toLetters(value);
		case 'upperLetter': return toLetters(value).toUpperCase();
		case 'lowerRoman': return toRoman(value);
		case 'upperRoman': return toRoman(value).toUpperCase();
		case 'decimalZero': return String(value).padStart(2, '0');
		default: return String(value);
	}
}

function numberingLabel(ctx: RenderContext, numId: string, level: number): { text: string; indentTwips?: number } | null {
	const def = ctx.numbering.get(numId);
	if (!def) return null;
	const levelDef = def.levels.get(level) ?? def.levels.get(0);
	if (!levelDef) return null;
	let counters = ctx.counters.get(numId);
	if (!counters) {
		counters = [];
		ctx.counters.set(numId, counters);
	}
	const current = (counters[level] ?? levelDef.start - 1) + 1;
	counters[level] = current;
	counters.length = level + 1;
	let text: string;
	if (levelDef.format === 'bullet' || levelDef.format === 'none') {
		text = levelDef.format === 'none' ? '' : (levelDef.text || '•');
	} else {
		text = levelDef.text || `%${level + 1}.`;
		text = text.replace(/%([1-9])/g, (_whole, digit: string) => {
			const at = Number(digit) - 1;
			const atDef = def.levels.get(at);
			const atValue = at === level ? current : (counters[at] ?? atDef?.start ?? 1);
			return formatNumber(atValue, atDef?.format ?? 'decimal');
		});
		if (!text.endsWith('.') && !text.endsWith(')') && levelDef.format.startsWith('decimal') && !text.includes(current.toString())) {
			text = `${current}.`;
		}
	}
	return { text, indentTwips: levelDef.indentLeftTwips };
}

function styleCss(style: RunStyle): Record<string, string> {
	const css: Record<string, string> = {};
	if (style.bold) css['font-weight'] = '700';
	if (style.italic) css['font-style'] = 'italic';
	const decorations: string[] = [];
	if (style.underline) decorations.push('underline');
	if (style.strike) decorations.push('line-through');
	if (decorations.length > 0) css['text-decoration'] = decorations.join(' ');
	if (style.color) css.color = style.color;
	if (style.sizeHalfPoints && style.sizeHalfPoints > 0) {
		const pt = style.sizeHalfPoints / 2;
		css['font-size'] = `${Math.max(6, Math.min(96, pt))}pt`;
	}
	if (style.vertAlign === 'superscript') {
		css['vertical-align'] = 'super';
		css['font-size'] = '0.75em';
	} else if (style.vertAlign === 'subscript') {
		css['vertical-align'] = 'sub';
		css['font-size'] = '0.75em';
	}
	return css;
}

function applyCss(node: HTMLElement, css: Record<string, string>): void {
	for (const [property, value] of Object.entries(css)) node.style.setProperty(property, value);
}

function resolveRelationship(ctx: RenderContext, relId: string | null): string | null {
	if (!relId) return null;
	const rel = ctx.rels.get(relId);
	if (!rel) return null;
	if (rel.type.toLowerCase().includes('external')) return null;
	return rel.target;
}

async function renderImageFromRel(
	ctx: RenderContext,
	parent: HTMLElement,
	relId: string | null,
	widthEmu: number | null,
	heightEmu: number | null,
	alt: string,
): Promise<void> {
	if (!relId) return;
	const target = resolveRelationship(ctx, relId);
	if (!target) return;
	const url = await ctx.pkg.imageUrl(target);
	if (!url) return;
	const img = element(ctx.doc, 'img', {
		cls: 'anyview-docx-image',
		attr: { alt: alt || '文档图片', loading: 'lazy' },
		parent,
	});
	img.src = url;
	css(img, {
		width: widthEmu && widthEmu > 0 ? `${Math.round(widthEmu / 9525)}px` : null,
		height: heightEmu && heightEmu > 0 ? `${Math.round(heightEmu / 9525)}px` : 'auto',
		'max-width': '100%',
	});
	ctx.images++;
}

async function renderDrawing(ctx: RenderContext, parent: HTMLElement, drawing: XmlElement): Promise<void> {
	const blip = descendantsOf(drawing, 'blip')[0];
	const relId = blip ? relIdOf(blip, 'embed') ?? relIdOf(blip, 'link') : null;
	if (!relId) {
		const hasChart = descendantsOf(drawing, 'chart').length > 0;
		if (hasChart) element(ctx.doc, 'span', { cls: 'anyview-docx-object', text: '[图表]', parent });
		return;
	}
	const extent = descendantsOf(drawing, 'extent')[0] ?? descendantsOf(drawing, 'ext')[0];
	const cx = extent ? Number(attrOf(extent, 'cx') ?? '0') : 0;
	const cy = extent ? Number(attrOf(extent, 'cy') ?? '0') : 0;
	const docPr = descendantsOf(drawing, 'docPr')[0] ?? descendantsOf(drawing, 'cNvPr')[0];
	const alt = docPr ? attrOf(docPr, 'descr') ?? attrOf(docPr, 'name') ?? '' : '';
	await renderImageFromRel(ctx, parent, relId, cx > 0 ? cx : null, cy > 0 ? cy : null, alt);
}

async function renderPict(ctx: RenderContext, parent: HTMLElement, pict: XmlElement): Promise<void> {
	const imagedata = descendantsOf(pict, 'imagedata')[0];
	if (!imagedata) return;
	const relId = relIdOf(imagedata, 'id') ?? relIdOf(imagedata, 'embed');
	const shape = firstChild(pict, 'shape') ?? firstChild(pict, 'rect');
	const styleAttr = shape ? attrOf(shape, 'style') ?? '' : '';
	const widthMatch = styleAttr.match(/width\s*:\s*([\d.]+)pt/i);
	const heightMatch = styleAttr.match(/height\s*:\s*([\d.]+)pt/i);
	const widthEmu = widthMatch ? Number(widthMatch[1]) * 12700 : null;
	const heightEmu = heightMatch ? Number(heightMatch[1]) * 12700 : null;
	const alt = attrOf(imagedata, 'title') ?? '';
	await renderImageFromRel(ctx, parent, relId, widthEmu, heightEmu, alt);
}

function appendText(parent: HTMLElement, text: string, style: RunStyle, doc: Document): void {
	if (!text) return;
	const css = styleCss(style);
	const hasStyle = Object.keys(css).length > 0;
	if (!hasStyle) {
		parent.appendChild(doc.createTextNode(text));
		return;
	}
	const span = element(doc, 'span', { parent });
	applyCss(span, css);
	span.textContent = text;
}

async function renderRun(ctx: RenderContext, parent: HTMLElement, run: XmlElement, baseStyle: RunStyle): Promise<void> {
	const rPr = firstChild(run, 'rPr');
	const style = mergeRunStyle(baseStyle, parseRunStyle(rPr));
	for (let node = run.firstChild; node; node = node.nextSibling) {
		if (node.nodeType === 3) {
			const text = node.nodeValue ?? '';
			if (text.trim()) appendText(parent, text, style, ctx.doc);
			continue;
		}
		if (node.nodeType !== 1) continue;
		const child = node as XmlElement;
		const name = child.localName || child.nodeName.split(':').pop() || '';
		switch (name) {
			case 't':
				appendText(parent, textContentOf(child), style, ctx.doc);
				break;
			case 'tab':
				appendText(parent, '\t', style, ctx.doc);
				break;
			case 'br':
			case 'cr':
				parent.appendChild(element(ctx.doc, 'br'));
				break;
			case 'noBreakHyphen':
				appendText(parent, '‑', style, ctx.doc);
				break;
			case 'softHyphen':
				appendText(parent, '\u00ad', style, ctx.doc);
				break;
			case 'drawing':
				await renderDrawing(ctx, parent, child);
				break;
			case 'pict':
				await renderPict(ctx, parent, child);
				break;
			case 'object': {
				const image = descendantsOf(child, 'imagedata')[0];
				if (image) {
					const relId = attrOf(image, 'id') ?? attrOf(image, 'embed');
					await renderImageFromRel(ctx, parent, relId, null, null, '');
				} else {
					element(ctx.doc, 'span', { cls: 'anyview-docx-object', text: '[嵌入对象]', parent });
				}
				break;
			}
			case 'instrText':
			case 'delText':
			case 'commentReference':
			case 'footnoteReference':
			case 'endnoteReference':
			case 'annotationRef':
				break;
			default:
				if (firstChild(child, 't')) {
					const text = descendantsOf(child, 't').map((one) => textContentOf(one)).join('');
					appendText(parent, text, style, ctx.doc);
				}
				break;
		}
	}
}

async function renderInlineChildren(ctx: RenderContext, parent: HTMLElement, paragraph: XmlElement, baseStyle: RunStyle): Promise<void> {
	const visit = async (container: XmlElement, target: HTMLElement): Promise<void> => {
		for (const child of childElements(container)) {
			const name = child.localName || child.nodeName.split(':').pop() || '';
			switch (name) {
				case 'r':
					await renderRun(ctx, target, child, baseStyle);
					break;
				case 'hyperlink': {
					const span = element(ctx.doc, 'span', { cls: 'anyview-docx-link', parent: target });
					await visit(child, span);
					break;
				}
				case 'ins':
				case 'moveTo':
				case 'smartTag':
				case 'customXml':
				case 'sdt':
				case 'sdtContent':
				case 'fldSimple':
				case 'dir':
				case 'bdo':
					await visit(child, target);
					break;
				case 'del':
				case 'moveFrom':
				case 'bookmarkStart':
				case 'bookmarkEnd':
				case 'commentRangeStart':
				case 'commentRangeEnd':
				case 'proofErr':
				case 'permStart':
				case 'permEnd':
					break;
				case 'oMath':
				case 'oMathPara': {
					const texts = descendantsOf(child, 't').map((one) => textContentOf(one));
					if (texts.length > 0) appendText(target, texts.join(''), { ...baseStyle, italic: true }, ctx.doc);
					break;
				}
				default:
					if (childElements(child).length > 0) await visit(child, target);
					break;
			}
		}
	};
	await visit(paragraph, parent);
}

async function renderBlocks(ctx: RenderContext, parent: HTMLElement, container: XmlElement): Promise<void> {
	for (const child of childElements(container)) {
		const name = child.localName || child.nodeName.split(':').pop() || '';
		if (name === 'p') {
			await renderParagraph(ctx, parent, child);
		} else if (name === 'tbl') {
			await renderTable(ctx, parent, child);
		} else if (name === 'sdt') {
			const content = firstChild(child, 'sdtContent');
			if (content) await renderBlocks(ctx, parent, content);
		} else if (name === 'alternateContent') {
			const choice = firstChild(child, 'Choice');
			if (choice) await renderBlocks(ctx, parent, choice);
		}
	}
}

async function renderParagraph(ctx: RenderContext, parent: HTMLElement, paragraph: XmlElement): Promise<void> {
	const pPr = firstChild(paragraph, 'pPr');
	const props = parseParagraphProps(pPr);
	const style = props.styleId ? ctx.styles.get(props.styleId) ?? null : null;
	const heading = headingLevelOf(style);
	const tag = heading > 0 ? (`h${heading}` as 'h1' | 'h2' | 'h3' | 'h4' | 'h5' | 'h6') : 'p';
	const node = element(ctx.doc, tag, { cls: 'anyview-docx-p', parent });
	if (heading > 0) node.classList.add('anyview-docx-heading');
	if (style?.name.toLowerCase().includes('title')) node.classList.add('anyview-docx-title');
	const alignment = props.alignment ?? style?.alignment;
	if (alignment) {
		const map: Record<string, string> = {
			center: 'center',
			right: 'right',
			end: 'right',
			both: 'justify',
			distribute: 'justify',
			thaiDistribute: 'justify',
			left: 'left',
			start: 'left',
		};
		css(node, { 'text-align': map[alignment.toLowerCase()] ?? 'left' });
	}
	const spacingBefore = props.spacingBeforeTwips ?? style?.spacingBeforeTwips;
	const spacingAfter = props.spacingAfterTwips ?? style?.spacingAfterTwips;
	css(node, {
		'margin-top': spacingBefore !== undefined ? `${Math.max(0, spacingBefore / 15)}px` : null,
		'margin-bottom': spacingAfter !== undefined ? `${Math.max(0, spacingAfter / 15)}px` : null,
	});
	let indentTwips = props.indentLeftTwips ?? style?.indentLeftTwips ?? 0;
	const numbering = props.numbering ?? style?.numbering;
	if (numbering) {
		const label = numberingLabel(ctx, numbering.numId, numbering.level);
		if (label) {
			const prefix = element(ctx.doc, 'span', {
				cls: 'anyview-docx-numbering',
				text: label.text ? `${label.text} ` : '',
				parent: node,
			});
			css(prefix, { 'margin-right': '0.35em' });
			const levelIndent = label.indentTwips ?? (numbering.level + 1) * 720;
			indentTwips = Math.max(indentTwips, levelIndent);
		}
	}
	if (indentTwips > 0) css(node, { 'padding-left': `${Math.round(indentTwips / 15)}px` });
	const baseRun = mergeRunStyle(style?.run ?? {}, props.run);
	await renderInlineChildren(ctx, node, paragraph, baseRun);
	if (node.childNodes.length === 0) node.appendChild(element(ctx.doc, 'br'));
}

async function renderTable(ctx: RenderContext, parent: HTMLElement, tableEl: XmlElement): Promise<void> {
	const table = element(ctx.doc, 'table', { cls: 'anyview-docx-table', parent });
	const rows = childElements(tableEl, 'tr');
	for (const trEl of rows) {
		const tr = element(ctx.doc, 'tr', { parent: table });
		for (const tcEl of childElements(trEl, 'tc')) {
			const tcPr = firstChild(tcEl, 'tcPr');
			const vMerge = tcPr ? firstChild(tcPr, 'vMerge') : null;
			if (vMerge && (attrOf(vMerge, 'val') ?? 'continue') !== 'restart') continue;
			const tc = element(ctx.doc, 'td', { parent: tr });
			const gridSpan = tcPr ? firstChild(tcPr, 'gridSpan') : null;
			const spanVal = gridSpan ? attrOf(gridSpan, 'val') : null;
			if (spanVal && /^\d+$/.test(spanVal) && Number(spanVal) > 1) {
				tc.colSpan = Number(spanVal);
				tc.setAttribute('colspan', spanVal);
			}
			const tcW = tcPr ? firstChild(tcPr, 'tcW') : null;
			const widthType = tcW ? attrOf(tcW, 'type') : null;
			const widthVal = tcW ? attrOf(tcW, 'w') : null;
			if (widthVal && /^\d+$/.test(widthVal) && (!widthType || widthType === 'dxa')) {
				css(tc, { width: `${Math.max(24, Math.round(Number(widthVal) / 15))}px` });
			}
			await renderBlocks(ctx, tc, tcEl);
			if (tc.childNodes.length === 0) tc.appendChild(element(ctx.doc, 'br'));
		}
	}
}

async function renderStory(
	ctx: RenderContext,
	parent: HTMLElement,
	partPath: string,
	className: string,
): Promise<void> {
	if (!ctx.pkg.hasPart(partPath)) return;
	const doc = await ctx.pkg.readXml(partPath);
	const root = rootOf(doc);
	const body = firstChild(root, 'body') ?? firstChild(root, 'hdr') ?? firstChild(root, 'ftr') ?? root;
	const rels = await ctx.pkg.relationships(partPath);
	const storyCtx: RenderContext = { ...ctx, rels, partPath };
	const container = element(ctx.doc, 'div', { cls: className, parent });
	await renderBlocks(storyCtx, container, body);
}

export async function renderDocx(snapshot: Snapshot, ctx: Context): Promise<Display> {
	const limits = ctx.resourceHost?.mobile ? MOBILE_LIMITS : DESKTOP_LIMITS;
	const pkg = await OoxmlPackage.open(snapshot.bytes, 'docx', limits);
	const hostDoc = documentOf(ctx.host);
	const chrome = createReadonlyChrome(ctx.host, 'Word 文档');
	try {
		const docPart = pkg.mainPart;
		const documentDoc = await pkg.readXml(docPart);
		const documentRoot = rootOf(documentDoc);
		const body = firstChild(documentRoot, 'body');
		if (!body) throw new AppError('format-mismatch', 'Word 文档缺少正文内容');
		const rels = await pkg.relationships(docPart);
		let stylesPath: string | null = null;
		for (const rel of rels.values()) {
			if (rel.type.endsWith('/styles')) {
				stylesPath = rel.target;
				break;
			}
		}
		if (!stylesPath && pkg.hasPart('word/styles.xml')) stylesPath = 'word/styles.xml';
		let numberingPath: string | null = null;
		for (const rel of rels.values()) {
			if (rel.type.endsWith('/numbering')) {
				numberingPath = rel.target;
				break;
			}
		}
		if (!numberingPath && pkg.hasPart('word/numbering.xml')) numberingPath = 'word/numbering.xml';
		const styles = await loadStyles(pkg, stylesPath);
		const numbering = await loadNumbering(pkg, numberingPath);
		const renderCtx: RenderContext = {
			pkg,
			rels,
			partPath: docPart,
			doc: hostDoc,
			numbering,
			counters: new Map(),
			styles,
			images: 0,
		};

		// Sections can be direct children of the body or stored in a paragraph's properties.
		const sectionNodes = [...childElements(body, 'sectPr'), ...descendantsOf(body, 'sectPr')];
		const references: XmlElement[] = [];
		for (const section of sectionNodes) {
			references.push(...childElements(section, 'headerReference'), ...childElements(section, 'footerReference'));
		}
		const pickReference = (kind: 'headerReference' | 'footerReference'): string | null => {
			const matching = references.filter((ref) => (ref.localName || ref.nodeName.split(':').pop()) === kind);
			const preferred = matching.find((ref) => (attrOf(ref, 'type') ?? 'default').toLowerCase() === 'default') ?? matching[0];
			if (!preferred) return null;
			return resolveRelationship(renderCtx, relIdOf(preferred, 'id'));
		};
		const headerPart = pickReference('headerReference');
		const footerPart = pickReference('footerReference');
		if (headerPart) await renderStory(renderCtx, chrome.body, headerPart, 'anyview-docx-header');
		const article = element(hostDoc, 'article', { cls: 'anyview-docx-body', parent: chrome.body });
		await renderBlocks(renderCtx, article, body);
		if (footerPart) await renderStory(renderCtx, chrome.body, footerPart, 'anyview-docx-footer');
		pkg.warnings.forEach((warning) => ctx.warn(warning));
		showWarnings(chrome.footer, pkg.warnings);
		return new SimpleReadonlyDisplay(chrome.root, () => {
			pkg.dispose();
		});
	} catch (error) {
		pkg.dispose();
		chrome.root.remove();
		throw error;
	}
}
