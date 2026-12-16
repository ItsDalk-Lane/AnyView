/**
 * The fonts a Word document asks for and what each is shown as. The engine
 * brings its own fonts and substitutes on its own; what it does not tell is
 * which names it substituted. That is worked out here from the document and
 * the font tables the engine ships, so the reader can be told.
 */
import { resolveLastResortFace, resolveMetricCompatFamily } from '@betteroffice/fonts';
import { AppError } from '../../core/contracts';
import { DocxPackage, NS, REL, attr, childIn, elementsIn, joinPart, mainPartOf } from './package';
import { storyParts } from './normalize';

/** The slots a run's fonts are named in; each is a script, and a theme may stand in for a name. */
const SLOTS = ['ascii', 'hAnsi', 'eastAsia', 'cs'] as const;
const THEME_SLOTS = ['asciiTheme', 'hAnsiTheme', 'eastAsiaTheme', 'cstheme'] as const;

export type FontUse = {
	/** The name the document writes. */
	name: string;
	/** Embedded in the document itself, which the engine loads and uses first. */
	embedded: boolean;
	/** Itself when embedded; else the bundled font that matches its measures, or the font every text falls back to. */
	shown: 'embedded' | 'bundled' | 'fallback';
	/** The family the reader sees, when it is not the document's own. */
	substitute: string | null;
};

/** The fonts a theme names for each place a run can take one from, as "major-ea" → "宋体"; an empty name is left out. */
function themeFonts(pkg: DocxPackage): Map<string, string> {
	const fonts = new Map<string, string>();
	const main = mainPartOf(pkg);
	const themePart = pkg.relationshipsOfType(main, REL.theme)[0];
	if (!themePart) return fonts;
	const doc = pkg.xml(joinPart(main, themePart.target));
	if (!doc) return fonts;
	for (const [scheme, tag] of [['major', 'majorFont'], ['minor', 'minorFont']] as const) {
		const node = elementsIn(doc, NS.a, tag)[0];
		if (!node) continue;
		for (const [place, name] of [['latin', 'latin'], ['ea', 'ea'], ['cs', 'cs']] as const) {
			const typeface = childIn(node, NS.a, name)?.getAttribute('typeface') ?? '';
			if (typeface) fonts.set(`${scheme}-${place}`, typeface);
		}
		// A theme that names no East Asian font names one per script; the one for simplified Chinese is used.
		if (!fonts.has(`${scheme}-ea`)) {
			const face = elementsIn(node, NS.a, 'font').find((one) => one.getAttribute('script') === 'Hans')?.getAttribute('typeface');
			if (face) fonts.set(`${scheme}-ea`, face);
		}
	}
	return fonts;
}

/** The place a run takes a theme font from: "majorEastAsia" is the major font for East Asian text. */
function themePlace(theme: string): string | null {
	const scheme = /^major/i.test(theme) ? 'major' : /^minor/i.test(theme) ? 'minor' : null;
	if (!scheme) return null;
	const place = /eastAsia$/i.test(theme) ? 'ea' : /bidi$/i.test(theme) ? 'cs' : /hAnsi$|ascii$/i.test(theme) ? 'latin' : null;
	return place ? `${scheme}-${place}` : null;
}

/** Every font name the document's text can be shown in, with whether the document embeds it. */
export function requestedFonts(pkg: DocxPackage): { names: string[]; embedded: Set<string> } {
	const main = mainPartOf(pkg);
	const parts = new Set<string>([...storyParts(pkg), main]);
	for (const type of [REL.styles, REL.numbering]) {
		for (const one of pkg.relationshipsOfType(main, type)) parts.add(joinPart(main, one.target));
	}
	const themes = themeFonts(pkg);
	const names = new Set<string>(themes.values());
	for (const part of parts) {
		const doc = pkg.xml(part);
		if (!doc) continue;
		for (const fonts of elementsIn(doc, NS.w, 'rFonts')) {
			for (const slot of SLOTS) {
				const name = attr(fonts, slot);
				if (name) names.add(name);
			}
			for (const slot of THEME_SLOTS) {
				const named = themes.get(themePlace(attr(fonts, slot) ?? '') ?? '');
				if (named) names.add(named);
			}
		}
	}
	const embedded = new Set<string>();
	const table = pkg.relationshipsOfType(main, REL.fontTable)[0];
	if (table) {
		const doc = pkg.xml(joinPart(main, table.target));
		if (doc) {
			for (const font of elementsIn(doc, NS.w, 'font')) {
				const name = attr(font, 'name');
				if (!name) continue;
				// An embedded face is a child of the font entry that points at a font part.
				for (let index = 0; index < font.childNodes.length; index++) {
					const child = font.childNodes.item(index) as Element | null;
					if (child && child.nodeType === 1 && (child.localName ?? '').startsWith('embed') && child.getAttributeNS(NS.r, 'id')) embedded.add(name);
				}
			}
		}
	}
	return { names: [...names].sort((one, other) => one.localeCompare(other)), embedded };
}

/** What each font the document asks for is shown as. */
export function fontUses(pkg: DocxPackage): FontUse[] {
	const { names, embedded } = requestedFonts(pkg);
	return names.map((name) => {
		if (embedded.has(name)) return { name, embedded: true, shown: 'embedded', substitute: null };
		const substitute = resolveMetricCompatFamily(name);
		if (substitute) return { name, embedded: false, shown: 'bundled', substitute };
		// Nothing bundled matches its measures: the engine falls back, and lines may break elsewhere than in Word.
		return { name, embedded: false, shown: 'fallback', substitute: resolveLastResortFace(name, false, false)?.family ?? null };
	});
}

/** Reads the fonts of a package the editor holds; refuses when there is none to read yet. */
export async function fontsOf(bytes: Uint8Array | null): Promise<FontUse[]> {
	if (!bytes) throw new AppError('engine-unavailable', '文档尚未就绪');
	return fontUses(await DocxPackage.open(bytes));
}
