import { Notice, TFile, type App } from 'obsidian';
import { AppError } from '../core/contracts';
import { equalBytes, sha256Hex } from '../core/bytes';
import type { VaultPort } from '../core/vault';

const TEXT_EXTENSIONS = new Set([
	'txt', 'log', 'csv', 'html', 'htm',
	'js', 'jsx', 'mjs', 'cjs', 'ts', 'tsx', 'py', 'pyw', 'java', 'c', 'h', 'cpp', 'hpp',
	'cc', 'cs', 'go', 'rs', 'rb', 'php', 'swift', 'kt', 'kts', 'scala', 'lua', 'r',
	'dart', 'sh', 'bash', 'zsh', 'fish', 'ps1', 'bat', 'cmd', 'sql', 'css', 'scss',
	'less', 'vue', 'svelte', 'json', 'jsonc', 'xml', 'yaml', 'yml', 'toml', 'ini', 'conf',
]);

function fail(error: unknown, fallback: 'not-found' | 'permission' | 'write-failed'): AppError {
	if (error instanceof AppError) return error;
	return new AppError(fallback, error instanceof Error ? error.message : String(error), error);
}

/**
 * A vault port bound to one TFile identity. Every operation re-checks that the
 * vault still maps the path to the same object, so a deleted or replaced file
 * is never written through a stale reference.
 */
export class ObsidianVaultPort implements VaultPort {
	constructor(
		private readonly app: App,
		private readonly file: TFile,
	) {}

	bind(file: TFile): ObsidianVaultPort {
		return new ObsidianVaultPort(this.app, file);
	}

	private ensure(): TFile {
		const current = this.app.vault.getFileByPath(this.file.path);
		if (!current || current !== this.file) {
			throw new AppError('not-found', '文件身份已变化，本次操作已停止');
		}
		return this.file;
	}

	async exists(path: string): Promise<boolean> {
		return this.app.vault.getAbstractFileByPath(path) !== null;
	}

	async read(path: string): Promise<Uint8Array> {
		try {
			const current = this.app.vault.getFileByPath(path);
			if (!current) throw new AppError('not-found', '文件不存在');
			const target = current === this.file ? this.file : current;
			if (path === this.file.path && target !== this.file) {
				throw new AppError('not-found', '同名文件已替换，拒绝继续读取');
			}
			return new Uint8Array(await this.app.vault.readBinary(target));
		} catch (error) {
			throw fail(error, 'not-found');
		}
	}

	async write(path: string, bytes: Uint8Array): Promise<void> {
		const file = this.ensure();
		if (path !== file.path) throw new AppError('not-found', '写入路径与文件身份不一致');
		try {
			await this.app.vault.modifyBinary(file, new Uint8Array(bytes).buffer);
		} catch (error) {
			throw fail(error, 'write-failed');
		}
	}

	async create(path: string, bytes: Uint8Array): Promise<void> {
		try {
			await this.app.vault.createBinary(path, new Uint8Array(bytes).buffer);
		} catch (error) {
			throw fail(error, 'write-failed');
		}
	}

	/**
	 * Text files in UTF-8 without a BOM use the host's atomic read-modify-write.
	 * Everything else falls back to a fresh byte comparison and binary write.
	 */
	async conditionalWrite(path: string, base: Uint8Array, next: Uint8Array): Promise<boolean> {
		const file = this.ensure();
		const extension = file.extension.toLowerCase();
		const textSafe =
			TEXT_EXTENSIONS.has(extension) &&
			!(base[0] === 0xff && base[1] === 0xfe) &&
			!(base[0] === 0xfe && base[1] === 0xff) &&
			!(base[0] === 0xef && base[1] === 0xbb && base[2] === 0xbf);
		if (textSafe) {
			let decoder: TextDecoder;
			let baseText: string;
			let nextText: string;
			try {
				decoder = new TextDecoder('utf-8', { fatal: true });
				baseText = decoder.decode(base);
				nextText = decoder.decode(next);
			} catch {
				return false;
			}
			try {
				await this.app.vault.process(file, (current) => {
					if (current !== baseText) throw new AppError('conflict', '原子写入时检测到外部修改');
					return nextText;
				});
				return true;
			} catch (error) {
				if (error instanceof AppError && error.code === 'conflict') return false;
				throw fail(error, 'write-failed');
			}
		}
		const current = await this.read(path);
		if (!equalBytes(current, base)) return false;
		await this.write(path, next);
		return true;
	}
}

export function identityMap(app: App) {
	const identities = new WeakMap<TFile, string>();
	let counter = 0;
	return {
		of(file: TFile): string {
			let id = identities.get(file);
			if (!id) {
				id = `file-${++counter}:${file.path}`;
				identities.set(file, id);
			}
			return id;
		},
	};
}

export function noticeError(error: unknown): void {
	const message = error instanceof AppError
		? error.message
		: error instanceof Error
			? error.message
			: String(error);
	new Notice(`AnyView：${message}`, 6000);
}

export function hashBytes(bytes: Uint8Array): string {
	return sha256Hex(bytes);
}
