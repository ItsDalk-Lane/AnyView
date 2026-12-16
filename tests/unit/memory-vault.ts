import { AppError } from '../../src/core/contracts';
import { equalBytes, sha256Hex } from '../../src/core/bytes';
import type { VaultPort } from '../../src/core/vault';

export type WriteFault = 'permission' | 'corrupt-readback' | null;

/** Deterministic in-memory vault with injectable read/write/readback faults. */
export class MemoryVault implements VaultPort {
	readonly files = new Map<string, Uint8Array>();
	reads = 0;
	writes = 0;
	creates = 0;
	conditionalWrites = 0;
	readDelayMs = 0;
	writeFault: WriteFault = null;
	activeWrites = 0;
	maxConcurrentWrites = 0;
	onWrite: ((path: string, bytes: Uint8Array) => void) | null = null;
	/** When set, a write waits for it before touching the files: a write under way. */
	writeGate: Promise<void> | null = null;
	writeStarted: (() => void) | null = null;

	constructor(files: Record<string, Uint8Array | string> = {}) {
		for (const [path, bytes] of Object.entries(files)) {
			this.files.set(path, typeof bytes === 'string' ? new TextEncoder().encode(bytes) : Uint8Array.from(bytes));
		}
	}

	async exists(path: string): Promise<boolean> {
		return this.files.has(path);
	}

	async read(path: string): Promise<Uint8Array> {
		this.reads++;
		if (this.readDelayMs > 0) await new Promise((resolve) => setTimeout(resolve, this.readDelayMs));
		const bytes = this.files.get(path);
		if (!bytes) throw new AppError('not-found', `missing ${path}`);
		return Uint8Array.from(bytes);
	}

	async write(path: string, bytes: Uint8Array): Promise<void> {
		this.activeWrites++;
		this.maxConcurrentWrites = Math.max(this.maxConcurrentWrites, this.activeWrites);
		try {
			if (this.writeFault === 'permission') throw new AppError('permission', 'write denied');
			await Promise.resolve();
			if (this.writeGate) {
				this.writeStarted?.();
				await this.writeGate;
			}
			const stored = Uint8Array.from(bytes);
			if (this.writeFault === 'corrupt-readback') stored[0] = (stored[0] ?? 0) ^ 0xff;
			this.files.set(path, stored);
			this.writes++;
			this.onWrite?.(path, stored);
		} finally {
			this.activeWrites--;
		}
	}

	async create(path: string, bytes: Uint8Array): Promise<void> {
		if (this.files.has(path)) throw new AppError('conflict', 'already exists');
		this.files.set(path, Uint8Array.from(bytes));
		this.creates++;
	}

	async conditionalWrite(path: string, base: Uint8Array, next: Uint8Array): Promise<boolean> {
		this.conditionalWrites++;
		const current = this.files.get(path);
		if (!current || !equalBytes(current, base)) return false;
		await this.write(path, next);
		return true;
	}

	text(path: string): string {
		return new TextDecoder().decode(this.files.get(path) ?? new Uint8Array(0));
	}

	hash(path: string): string {
		return sha256Hex(this.files.get(path) ?? new Uint8Array(0));
	}
}
