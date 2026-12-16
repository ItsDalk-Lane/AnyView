import { describe, expect, it } from 'vitest';
import {
	detectText,
	encodeText,
	joinDisplay,
	mapLineEndings,
	splitLines,
	looksBinary,
} from '../../src/core/text';
import { sha256Hex } from '../../src/core/bytes';
import { detectFormat, extensionOf, isCodePath, registrableExtensions } from '../../src/core/formats';
import { TextHandler } from '../../src/formats/text/handler';
import type { Candidate, Snapshot } from '../../src/core/contracts';

const utf8 = (text: string) => new TextEncoder().encode(text);

function snapshotOf(path: string, bytes: Uint8Array): Snapshot {
	return { id: 'test', path, format: 'text', bytes, hash: sha256Hex(bytes) };
}

describe('encoding detection', () => {
	it('detects BOM, UTF-16 and refuses UTF-32 before misreading it', () => {
		const bom = detectText(new Uint8Array([0xef, 0xbb, 0xbf, ...utf8('你好')]));
		expect(bom.kind).toBe('ok');
		if (bom.kind === 'ok') {
			expect(bom.decoded.encoding).toBe('utf-8-bom');
			expect(bom.decoded.text).toBe('你好');
			expect(bom.decoded.bom).toHaveLength(3);
		}
		const le = new Uint8Array([0xff, 0xfe, 0x41, 0x00, 0x42, 0x00]);
		const utf16 = detectText(le);
		expect(utf16.kind).toBe('ok');
		if (utf16.kind === 'ok') expect(utf16.decoded.text).toBe('AB');
		const be = new Uint8Array([0xfe, 0xff, 0x00, 0x41, 0x00, 0x42]);
		const utf16be = detectText(be);
		expect(utf16be.kind).toBe('ok');
		if (utf16be.kind === 'ok') expect(utf16be.decoded.text).toBe('AB');

		const utf32 = detectText(new Uint8Array([0xff, 0xfe, 0x00, 0x00, 0x41, 0x00, 0x00, 0x00]));
		expect(utf32.kind).toBe('unsupported');
		if (utf32.kind === 'unsupported') expect(utf32.reason).toContain('UTF-32');
	});

	it('requires an explicit request for BOM-less UTF-16 and marks it ambiguous', () => {
		const le = new Uint8Array([0x41, 0x00, 0x42, 0x00]);
		const strictUtf8 = detectText(le);
		expect(strictUtf8.kind).toBe('ok');
		if (strictUtf8.kind === 'ok') {
			expect(strictUtf8.decoded.text).toBe('A\u0000B\u0000');
			expect(looksBinary(strictUtf8.decoded.text)).toBe(true);
		}
		const requested = detectText(le, 'utf-16le');
		expect(requested.kind).toBe('ok');
		if (requested.kind === 'ok') {
			expect(requested.decoded.text).toBe('AB');
			expect(requested.decoded.ambiguous).toBe(true);
		}
	});

	it('decodes GB18030 but refuses to re-encode it', () => {
		const bytes = new Uint8Array([0xd6, 0xd0, 0xce, 0xc4]);
		const result = detectText(bytes, 'gb18030');
		expect(result.kind).toBe('ok');
		if (result.kind === 'ok') {
			expect(result.decoded.text).toBe('中文');
			expect(result.decoded.canEncode).toBe(false);
		}
		const encoded = encodeText('中文', 'gb18030');
		expect(encoded.ok).toBe(false);
	});

	it('refuses invalid UTF-8 instead of replacing it with question marks', () => {
		const result = detectText(new Uint8Array([0xe4, 0xb8]));
		expect(result.kind).toBe('unknown');
	});

	it('round-trips UTF-16 and rejects lone surrogates', () => {
		const encoded = encodeText('中文😀', 'utf-16le');
		expect(encoded.ok).toBe(true);
		if (encoded.ok) {
			const decoded = detectText(encoded.bytes);
			expect(decoded.kind).toBe('ok');
			if (decoded.kind === 'ok') expect(decoded.decoded.text).toBe('中文😀');
		}
		const lone = encodeText('a\uD800b', 'utf-16le');
		expect(lone.ok).toBe(false);
	});
});

describe('line ending preservation', () => {
	it('T01 replaces only 二 and keeps BOM, tab, emoji, CRLF and trailing newline', () => {
		const source = '\uFEFF第一行\r\n\t第二行 😀\r\n';
		const detected = detectText(utf8(source));
		expect(detected.kind).toBe('ok');
		if (detected.kind !== 'ok') return;
		const display = detected.decoded.text.replace(/\r\n/g, '\n');
		const changed = display.replace('第二行', '第贰行');
		const endings = mapLineEndings(display, detected.decoded.text.match(/\r\n|\r|\n/g) ?? [], changed);
		const fileText = joinDisplay(changed, endings);
		const encoded = encodeText(fileText, detected.decoded.encoding, detected.decoded.bom);
		expect(encoded.ok).toBe(true);
		if (!encoded.ok) return;
		const first = encoded.bytes;
		expect([first[0], first[1], first[2]]).toEqual([0xef, 0xbb, 0xbf]);
		expect(new TextDecoder().decode(first.subarray(3))).toBe('第一行\r\n\t第贰行 😀\r\n');
	});

	it('T02 keeps all three mixed endings when only B changes', () => {
		const split = splitLines('A\r\nB\nC\rD');
		expect(split.endings).toEqual(['\r\n', '\n', '\r']);
		const changed = split.display.replace('B', 'β');
		const endings = mapLineEndings(split.display, split.endings, changed);
		expect(endings).toEqual(['\r\n', '\n', '\r']);
		expect(joinDisplay(changed, endings)).toBe('A\r\nβ\nC\rD');
	});

	it('adds new lines using the nearest ending and preserves the final newline flag', () => {
		const split = splitLines('one\r\ntwo\r\nthree');
		const changed = split.display.replace('two', 'two\ninserted');
		const endings = mapLineEndings(split.display, split.endings, changed);
		expect(endings).toEqual(['\r\n', '\r\n', '\r\n']);
		expect(joinDisplay(changed, endings)).toBe('one\r\ntwo\r\ninserted\r\nthree');

		const noTrailing = splitLines('a\nb');
		const appended = 'a\nb\n';
		expect(mapLineEndings(noTrailing.display, noTrailing.endings, appended)).toEqual(['\n', '\n']);
		expect(joinDisplay(appended, ['\n', '\n'])).toBe('a\nb\n');
	});

	it('handles empty files and a single empty field without trimming', () => {
		const empty = splitLines('');
		expect(empty.lines).toEqual(['']);
		expect(empty.endings).toEqual([]);
		expect(splitLines('x\n').lines).toEqual(['x', '']);
	});
});

describe('format registry and text verification', () => {
	it('lowercases only the final extension and keeps paths', () => {
		expect(extensionOf('资料/A.TXT')).toBe('txt');
		expect(detectFormat('资料/A.TXT')).toBe('text');
		expect(detectFormat('无扩展名')).toBeNull();
		expect(isCodePath('src/示例.py')).toBe(true);
		expect(isCodePath('中文.txt')).toBe(false);
		expect(registrableExtensions(new Set(['text', 'pdf']))).toContain('txt');
		expect(registrableExtensions(new Set(['text', 'pdf']))).not.toContain('pdf');
	});

	it('verifies the exact exported display text and rejects a mismatch', async () => {
		const handler = new TextHandler();
		const base = snapshotOf('a.txt', utf8('abc'));
		const good: Candidate = {
			revision: 1,
			bytes: utf8('abd'),
			changedParts: ['text'],
			intent: [`text-sha256:${sha256Hex(utf8('abd'))}`, 'endings:0'],
		};
		await expect(handler.verify(base, good)).resolves.toEqual({ kind: 'safe' });
		const bad: Candidate = { ...good, intent: [`text-sha256:${sha256Hex(utf8('zzz'))}`, 'endings:0'] };
		const verdict = await handler.verify(base, bad);
		expect(verdict.kind).toBe('invalid');
		const copyOnly: Candidate = { ...good, writeMode: 'copy-only' };
		expect((await handler.verify(base, copyOnly)).kind).toBe('copy-only');
		const binary: Candidate = {
			revision: 2,
			bytes: utf8('\u0000'.repeat(100)),
			changedParts: ['text'],
		};
		expect((await handler.verify(base, binary)).kind).toBe('invalid');
	});
});
