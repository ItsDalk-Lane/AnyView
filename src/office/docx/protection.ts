/**
 * Whether a document is protected from editing, as Word's "Restrict Editing"
 * does, and how.
 *
 * The engine lets a protected document be edited all the same, and what it
 * would then save could not keep the protection's meaning; the host shows
 * such a document as read-only. This reads what the document's settings ask
 * for, before anything is shown.
 */
import { NS, attr, childIn, type DocxPackage } from './package';

/** How a protected document lets itself be changed, as `w:edit` says. */
export type Protection = {
	edit: 'readOnly' | 'comments' | 'forms' | 'trackedComments' | 'other';
	/** Whether taking the protection off asks for a password. */
	password: boolean;
};

/** What a document may be changed by, by what its protection says. */
const EDITS = new Set(['readOnly', 'comments', 'forms', 'trackedComments']);

/** The protection a document's settings ask for; null when the document is not protected. The setting can stay in a file with the protection switched off, which is no protection. */
export function protectionOf(pkg: DocxPackage): Protection | null {
	const settings = pkg.xml('word/settings.xml');
	const one = childIn(settings ? settings.documentElement : null, NS.w, 'documentProtection');
	if (!one) return null;
	if (/^(0|false|off)$/i.test((attr(one, 'enforcement') ?? '').trim())) return null;
	const edit = attr(one, 'edit') ?? 'readOnly';
	return {
		edit: EDITS.has(edit) ? (edit as Protection['edit']) : 'other',
		// Word 2007 writes the hash and the salt, later versions write the algorithm's provider, the hash and the salt.
		password: ['hash', 'salt', 'cryptProviderType', 'hashValue', 'saltValue'].some((name) => (one.getAttributeNS(NS.w, name) ?? '') !== ''),
	};
}

/** What the protection is called in a line to the user. */
export function protectionLabel(protection: Protection): string {
	const edit = { readOnly: '只读', comments: '仅允许批注', forms: '仅允许填写窗体', trackedComments: '仅允许修订', other: '限制编辑' }[protection.edit];
	return edit + (protection.password ? '，需密码解除' : '');
}
