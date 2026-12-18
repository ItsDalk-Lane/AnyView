import { AppError } from './contracts';

/**
 * Host-facing file port. Implementations compare raw bytes before every write
 * so a stale session can never overwrite an external change.
 */
export interface VaultPort {
	exists(path: string): Promise<boolean>;
	read(path: string): Promise<Uint8Array>;
	write(path: string, bytes: Uint8Array): Promise<void>;
	create(path: string, bytes: Uint8Array): Promise<void>;
	/**
	 * Checks `current` bytes against `base` and writes `next` only when equal.
	 * Optional hosts may implement a true conditional write; the default
	 * implementation is a read-compare-write guarded by the coordinator queue.
	 */
	conditionalWrite?(path: string, base: Uint8Array, next: Uint8Array): Promise<boolean>;
}

/** One file whose name carries its extension twice or more, and the name with the duplicates taken away. */
export type ExtensionFix = { from: string; to: string };

/**
 * `a.txt.txt.txt` → `a.txt`: the same extension repeated at the end of a name, as an older build's
 * rename produced. A name without an extension, or with only one, is left alone.
 */
export function duplicateExtensionFix(path: string): ExtensionFix | null {
	const slash = path.lastIndexOf('/');
	const folder = slash >= 0 ? path.slice(0, slash + 1) : '';
	const name = path.slice(slash + 1);
	const dot = name.lastIndexOf('.');
	if (dot <= 0) return null;
	const extension = name.slice(dot);
	const stem = name.slice(0, dot);
	if (!stem.endsWith(extension)) return null;
	let fixed = stem;
	while (fixed.endsWith(extension) && fixed.length > extension.length) {
		fixed = fixed.slice(0, fixed.length - extension.length);
	}
	if (fixed.length === 0) return null;
	const to = `${folder}${fixed}${extension}`;
	return to === path ? null : { from: path, to };
}

export function normalizeVaultPath(input: string): string {
	const trimmed = input.trim();
	if (trimmed.length === 0) throw new AppError('format-mismatch', '目标路径为空');
	if (trimmed.startsWith('/') || /^[A-Za-z]:[\\/]/.test(trimmed) || trimmed.startsWith('\\')) {
		throw new AppError('permission', '不支持绝对路径');
	}
	const parts = trimmed.split('/').filter((part) => part.length > 0);
	if (parts.some((part) => part === '..' || part === '.')) {
		throw new AppError('permission', '路径不能包含 . 或 ..');
	}
	if (parts.some((part) => part.startsWith('.'))) {
		throw new AppError('permission', '不能写入隐藏目录或配置文件');
	}
	return parts.join('/');
}
