/**
 * A text in an encoding the runtime can only read (Scribe S09). It is read with the encoding the user chose when the one made
 * out of its bytes is wrong; a copy of it is UTF-8 and is checked as what it says it is; and nothing is written back to the original.
 */
import { describe, expect, it } from 'vitest';
import { AppError, isAppError, type Candidate, type Snapshot } from '../../src/core/contracts';
import { sha256Hex } from '../../src/core/bytes';
import { countNewlines, type DecodedText } from '../../src/core/text';
import { decodeOrThrow } from '../../src/formats/shared/decode';
import { TextHandler } from '../../src/formats/text/handler';
import { SaveCoordinator } from '../../src/core/save';
import { DocumentSession, SessionRegistry } from '../../src/core/session';
import { MemoryVault } from './memory-vault';

/** `第一行：简体中文，“引号”。␍␊第二行——破折号、省略号……␊第三行␉结尾␊`, as GB18030. */
const GB_TEXT = '第一行：简体中文，“引号”。\r\n第二行——破折号、省略号……\n第三行\t结尾\n';
const GB_BYTES = Uint8Array.from([181, 218, 210, 187, 208, 208, 163, 186, 188, 242, 204, 229, 214, 208, 206, 196, 163, 172, 161, 176, 210, 253, 186, 197, 161, 177, 161, 163, 13, 10, 181, 218, 182, 254, 208, 208, 161, 170, 161, 170, 198, 198, 213, 219, 186, 197, 161, 162, 202, 161, 194, 212, 186, 197, 161, 173, 161, 173, 10, 181, 218, 200, 253, 208, 208, 9, 189, 225, 206, 178, 10]);
/** `這是繁體中文，測試。␊`, as Big5: read as GB18030 without failing, and as other characters. */
const BIG5_TEXT = '這是繁體中文，測試。\n';
const BIG5_BYTES = Uint8Array.from([179, 111, 172, 79, 193, 99, 197, 233, 164, 164, 164, 229, 161, 65, 180, 250, 184, 213, 161, 67, 10]);

const utf8 = (text: string): Uint8Array => new TextEncoder().encode(text);
const snapshotOf = (path: string, bytes: Uint8Array): Snapshot => ({ id: 'test', path, format: 'text', bytes, hash: sha256Hex(bytes) });

/** What the text editor says of a copy it gives, as `serializeCopy` does. */
function copyOf(text: string, bytes = utf8(text), encoding = 'utf-8'): Candidate {
	const shown = text.replace(/\r\n|\r/g, '\n');
	return {
		revision: 0,
		bytes,
		changedParts: ['text'],
		intent: [`text-sha256:${sha256Hex(utf8(shown))}`, `endings:${countNewlines(shown)}`, `encoding:${encoding}`],
		writeMode: 'copy-only',
	};
}

/** An editor of a text that can only be read: nothing is exported for the file itself, and the copy is UTF-8. */
class ReadOnlyText {
	constructor(
		private readonly shown: DecodedText,
		private readonly revisionOf: () => number,
		/** The copy says of its text something other than what it holds. */
		private readonly untrue = false,
	) {}

	flushInput(): Promise<void> {
		return Promise.resolve();
	}

	revision(): number {
		return this.revisionOf();
	}

	copyOnly(): boolean {
		return !this.shown.canEncode;
	}

	serialize(): Promise<Candidate> {
		return Promise.reject(new AppError('export-failed', '只读会话不能导出'));
	}

	serializeCopy(): Promise<Candidate> {
		const copy = copyOf(this.shown.text);
		return Promise.resolve(this.untrue ? { ...copy, intent: [`text-sha256:${'0'.repeat(64)}`, ...copy.intent!.slice(1)] } : copy);
	}

	undo(): Promise<void> {
		return Promise.resolve();
	}

	redo(): Promise<void> {
		return Promise.resolve();
	}

	resize(): void {}

	dispose(): void {}
}

function sessionOf(vault: MemoryVault, path: string, bytes: Uint8Array, editor: ReadOnlyText): { session: DocumentSession; events: string[] } {
	const registry = new SessionRegistry();
	const token = registry.acquire(`file:${path}`, path);
	if (!token) throw new Error('cannot acquire test token');
	const base = snapshotOf(path, bytes);
	const session = new DocumentSession({
		id: `file:${path}:s09`,
		fileId: `file:${path}`,
		path,
		format: 'text',
		base,
		handler: new TextHandler(),
		vault,
		registry,
		token,
		onChanged: () => undefined,
	});
	const events: string[] = [];
	session.subscribe((event) => events.push(event.kind === 'error' ? `error: ${event.error.message}` : event.kind));
	session.setEditor(editor);
	return { session, events };
}

describe('a text in an encoding that can only be read (S09)', () => {
	it('S09.1 is read with the encoding chosen when the one made out of its bytes shows other characters', () => {
		const madeOut = decodeOrThrow(BIG5_BYTES);
		expect(madeOut.decoded.text).not.toBe(BIG5_TEXT);
		const chosen = decodeOrThrow(BIG5_BYTES, 'big5');
		expect(chosen.decoded.text).toBe(BIG5_TEXT);
		expect(chosen.decoded.encoding).toBe('big5');
		expect(chosen.decoded.canEncode).toBe(false);
		expect(chosen.warning).toContain('当前编码只能读取，可另存 UTF-8 副本');
		// The one the user chose is used as it is: the same bytes as GB18030 are read as GB18030.
		expect(decodeOrThrow(GB_BYTES, 'gb18030').decoded.text).toBe(GB_TEXT);
		// And one the runtime can write back is read with its own name, without the note of a copy.
		const named = decodeOrThrow(utf8('中文'), 'utf-8');
		expect(named.decoded.text).toBe('中文');
		expect(named.decoded.encoding).toBe('utf-8');
		expect(named.decoded.canEncode).toBe(true);
		expect(named.warning).toBeUndefined();
	});

	it('S09.2 an encoding the file cannot be read with is refused as that; nothing is guessed in its place', () => {
		let caught: unknown;
		try {
			decodeOrThrow(Uint8Array.from([0x81, 0x30]), 'big5');
		} catch (error) {
			caught = error;
		}
		expect(isAppError(caught)).toBe(true);
		if (isAppError(caught)) expect(caught.code).toBe('format-mismatch');
		let unknown: unknown;
		try {
			decodeOrThrow(utf8('中文'), 'latin1');
		} catch (error) {
			unknown = error;
		}
		expect(isAppError(unknown)).toBe(true);
	});

	it('S09.3 the verifier takes a UTF-8 copy as a copy, and refuses one that is not what it says it is', async () => {
		const handler = new TextHandler();
		const base = snapshotOf('文本/简体中文GB18030.txt', GB_BYTES);
		const good = await handler.verify(base, copyOf(GB_TEXT));
		expect(good).toEqual({ kind: 'copy-only', reasons: ['当前编码只能读取，可另存 UTF-8 副本'] });
		// The text is not the one the copy says of itself.
		const otherText = await handler.verify(base, copyOf(GB_TEXT, utf8(`${GB_TEXT}多出的一行`)));
		expect(otherText.kind).toBe('invalid');
		// It says UTF-8 and is the file in its old encoding, which can only be read all over again.
		const stillLegacy = await handler.verify(base, copyOf(GB_TEXT, GB_BYTES));
		expect(stillLegacy.kind).toBe('invalid');
		// The copy is read with its endings: it is not taken when it has fewer than it says of itself.
		const fewerEndings = await handler.verify(base, { ...copyOf(GB_TEXT), intent: [`text-sha256:${sha256Hex(utf8(GB_TEXT.replace(/\r\n|\r/g, '\n')))}`, 'endings:9', 'encoding:utf-8'] });
		expect(fewerEndings).toEqual({ kind: 'invalid', reasons: ['候选文件行尾数量与编辑版本不一致'] });
		// A write over the original is still refused when the encoding differs: the copy is the one way, and it is a new file.
		const inPlace: Candidate = { ...copyOf(GB_TEXT), writeMode: 'in-place' };
		delete inPlace.intent;
		const overOriginal = await handler.verify(base, inPlace);
		expect(overOriginal).toEqual({ kind: 'invalid', reasons: ['候选文件编码与原件不一致'] });
	});

	it('S09.4 saving writes nothing to the original and says no error; save-as writes the UTF-8 copy, and the original is as it was', async () => {
		const path = '文本/简体中文GB18030.txt';
		const copy = '文本/简体中文GB18030（UTF-8）.txt';
		const vault = new MemoryVault({ [path]: GB_BYTES });
		const before = vault.hash(path);
		const { session, events } = sessionOf(vault, path, GB_BYTES, new ReadOnlyText(decodeOrThrow(GB_BYTES).decoded, () => 0));
		const coordinator = new SaveCoordinator();
		await coordinator.save(session, { immediate: true, waitRevision: session.revision(), reason: 'manual' });
		expect(events).toEqual([]);
		expect(vault.hash(path)).toBe(before);
		expect(session.dirty()).toBe(false);

		const made = await coordinator.saveAs(session, copy);
		expect(made.path).toBe(copy);
		// Read again from the disk: every character, every punctuation mark and each ending as it was.
		const reopened = decodeOrThrow(await vault.read(copy));
		expect(reopened.decoded.text).toBe(GB_TEXT);
		expect(reopened.decoded.encoding).toBe('utf-8');
		expect(reopened.decoded.canEncode).toBe(true);
		expect(vault.hash(path)).toBe(before);
		// The copy is not made over the original, nor over a file that is already there.
		await expect(coordinator.saveAs(session, path)).rejects.toMatchObject({ code: 'conflict' });
		await expect(coordinator.saveAs(session, copy)).rejects.toMatchObject({ code: 'conflict' });
		expect(vault.hash(path)).toBe(before);
	});

	it('S09.5 a copy whose bytes are not what it says of them is refused, and nothing is created', async () => {
		const path = '文本/简体中文GB18030.txt';
		const copy = '文本/另一份（UTF-8）.txt';
		const vault = new MemoryVault({ [path]: GB_BYTES });
		const { session } = sessionOf(vault, path, GB_BYTES, new ReadOnlyText(decodeOrThrow(GB_BYTES).decoded, () => 0, true));
		const coordinator = new SaveCoordinator();
		await expect(coordinator.saveAs(session, copy)).rejects.toMatchObject({ code: 'verify-failed' });
		expect(await vault.exists(copy)).toBe(false);
	});
});
