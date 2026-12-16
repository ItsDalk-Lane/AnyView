import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { DocxPackage, NS, appendTo, elementsIn, rootOf, type XmlDocument } from '../../src/office/docx/package';
import { protectionLabel, protectionOf } from '../../src/office/docx/protection';

const sample = (name: string): Uint8Array => new Uint8Array(readFileSync(join(import.meta.dirname, '../fixtures/source', name)));

/** Writes the protection into the settings of a document that has none, with the attributes given. */
async function protectedBy(attributes: Record<string, string>): Promise<DocxPackage> {
	const pkg = await DocxPackage.open(sample('项目.docx'));
	const settings = pkg.xml('word/settings.xml') as XmlDocument;
	const one = appendTo(settings, rootOf(settings), 'w', NS.w, 'documentProtection');
	for (const [name, value] of Object.entries(attributes)) one.setAttributeNS(NS.w, `w:${name}`, value);
	pkg.setXml('word/settings.xml', settings);
	return pkg;
}

describe('document protection: what a document asks for, read before it is shown (chapter 08, exit)', () => {
	it('reads the retention sample as protected from every change, without a password, and the working sample as not protected', async () => {
		const kept = await DocxPackage.open(sample('保留.docx'));
		expect(protectionOf(kept)).toEqual({ edit: 'readOnly', password: false });
		expect(protectionLabel(protectionOf(kept)!)).toBe('只读');
		const settings = kept.xml('word/settings.xml')!;
		expect(elementsIn(settings, NS.w, 'documentProtection').map((one) => [one.getAttributeNS(NS.w, 'edit'), one.getAttributeNS(NS.w, 'enforcement')])).toEqual([['readOnly', '1']]);
		expect(protectionOf(await DocxPackage.open(sample('项目.docx')))).toBeNull();
	});

	it('tells the kinds of limited change apart, whether a password is needed, and a protection that is switched off from one in force', async () => {
		expect(await protectedBy({ edit: 'forms', enforcement: '1' }).then(protectionOf)).toEqual({ edit: 'forms', password: false });
		expect(protectionLabel({ edit: 'forms', password: true })).toBe('仅允许填写窗体，需密码解除');
		// As Word 2010 and later write it: the provider, the hash and the salt.
		expect(await protectedBy({ edit: 'comments', enforcement: 'true', cryptProviderType: 'rsaAES', hashValue: 'ABCD', saltValue: '1234' }).then(protectionOf)).toEqual({ edit: 'comments', password: true });
		// As Word 2007 writes it: the algorithm, the hash and the salt.
		expect(await protectedBy({ edit: 'trackedComments', enforcement: 'on', cryptAlgorithmClass: 'hash', hash: 'ABCD', salt: '1234' }).then(protectionOf)).toEqual({ edit: 'trackedComments', password: true });
		// Without w:edit the document may not be changed at all; with a kind this does not know, it is said as limited.
		expect(await protectedBy({ enforcement: '1' }).then(protectionOf)).toEqual({ edit: 'readOnly', password: false });
		expect(await protectedBy({ edit: 'somethingNew', enforcement: '1' }).then(protectionOf)).toEqual({ edit: 'other', password: false });
		// The setting can stay in a file with the protection switched off: that is no protection.
		expect(await protectedBy({ edit: 'readOnly', enforcement: '0' }).then(protectionOf)).toBeNull();
		expect(await protectedBy({ edit: 'readOnly', enforcement: 'false' }).then(protectionOf)).toBeNull();
		expect(await protectedBy({ edit: 'readOnly', enforcement: 'off' }).then(protectionOf)).toBeNull();
	});
});
