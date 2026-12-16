/**
 * The `anyview` code block, an explicit way to ask for an embedding where
 * the embed syntax does not fit: its text is one line with a path in the
 * vault, and the block shows that file through the same read-only embedding.
 * What cannot be shown is said in the block, in words: a file the note did
 * not name is never drawn.
 */
import { splitLinktext, type EmbedRequest, type EmbedResolution, type EmbedTarget } from './links';

/** What the block comes to: a file to show, or words. */
export type CodeBlockOutcome = { kind: 'show'; target: EmbedTarget } | { kind: 'say'; message: string };

/**
 * Reads the text of the block. What comes back as a string is what the block
 * says instead of an embedding.
 */
export function codeBlockRequest(
	source: string,
	split: (text: string) => { path: string; subpath: string } = splitLinktext,
): EmbedRequest | string {
	const lines = source.split('\n').map((line) => line.trim()).filter((line) => line !== '');
	if (lines.length !== 1) return 'AnyView：代码块里只能写一行库内文件的路径。';
	const { path, subpath } = split(lines[0]!);
	return { syntax: 'wiki', link: path.trim(), subpath };
}

/**
 * What the block does with what following the path came to. A file that is
 * missing is shown by its embedding, which waits for it in its place.
 */
export function codeBlockOutcome(resolution: EmbedResolution): CodeBlockOutcome {
	switch (resolution.kind) {
		case 'show':
		case 'missing':
			return { kind: 'show', target: resolution.target };
		case 'native':
			return { kind: 'say', message: 'AnyView：这种文件由 Obsidian 自己显示，请用普通的嵌入语法。' };
		case 'unsupported':
			return { kind: 'say', message: 'AnyView：没有能显示这种文件的本地引擎，或该格式已在设置中关闭。' };
		default:
			return { kind: 'say', message: `AnyView：有多个同名文件，请写明所在文件夹：${resolution.candidates.join('、')}` };
	}
}
