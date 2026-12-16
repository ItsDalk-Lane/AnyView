import { AppError } from '../../core/contracts';
import {
	detectText,
	encodingLabel,
	guessLegacyEncoding,
	type DecodedText,
} from '../../core/text';

export type DecodedBytes = { decoded: DecodedText; warning?: string };

/**
 * Decodes a text-based snapshot, guessing a legacy encoding only as a hint. An
 * encoding the user chose is used instead: the bytes are read with it and
 * nothing is made out, so that a wrong guess can be put right.
 */
export function decodeOrThrow(bytes: Uint8Array, requested?: string): DecodedBytes {
	if (requested) {
		const chosen = detectText(bytes, requested);
		if (chosen.kind !== 'ok') {
			throw new AppError(chosen.kind === 'unsupported' ? 'unsupported' : 'format-mismatch', chosen.reason);
		}
		const { decoded } = chosen;
		return {
			decoded,
			warning: !decoded.canEncode
				? `已按所选的 ${encodingLabel(decoded.encoding)} 读取；当前编码只能读取，可另存 UTF-8 副本`
				: decoded.ambiguous
					? '编码无标记，请确认内容是否正确'
					: undefined,
		};
	}
	const result = detectText(bytes);
	if (result.kind === 'ok') {
		return {
			decoded: result.decoded,
			warning: result.decoded.ambiguous ? '编码无标记，请确认内容是否正确' : undefined,
		};
	}
	if (result.kind === 'unsupported') throw new AppError('unsupported', result.reason);
	const guess = guessLegacyEncoding(bytes);
	if (guess) {
		const legacy = detectText(bytes, guess);
		if (legacy.kind === 'ok') {
			return {
				decoded: legacy.decoded,
				warning: `已按 ${encodingLabel(guess)} 读取，当前编码只能读取，可另存 UTF-8 副本`,
			};
		}
	}
	throw new AppError('format-mismatch', result.reason);
}

export function formatSize(bytes: number): string {
	if (bytes < 1024) return `${bytes} B`;
	if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KiB`;
	return `${(bytes / 1024 / 1024).toFixed(1)} MiB`;
}
