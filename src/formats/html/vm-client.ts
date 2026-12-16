import workerSource from 'virtual:html-worker';
import { AppError } from '../../core/contracts';
import type { EventBinding, ScriptSource, SafeNode } from './sanitizer';

/** An event of the display page, as the legacy script runtime was told of it. */
export type PageEvent = {
	id: number;
	type: string;
	key?: string;
	code?: string;
	shiftKey?: boolean;
	ctrlKey?: boolean;
	altKey?: boolean;
	metaKey?: boolean;
	value?: string;
	checked?: boolean;
	selectedIndex?: number;
};

export type VmState = {
	tree: { nodes: unknown[]; title?: string } | null;
	diagnostics: string[];
	stopped: boolean;
};

export type VmInit = {
	doc: { nodes: SafeNode[] };
	scripts: ScriptSource[];
	handlers: EventBinding[];
	memoryBytes: number;
	stackBytes: number;
	execMs: number;
	meta: { path: string };
};

type Pending = {
	requestId: number;
	resolve: (state: VmState) => void;
	reject: (error: Error) => void;
	timer: number;
};

/**
 * Host-owned worker handle. A single request is outstanding at a time; a timer
 * state update arriving in between does not resolve the request.
 */
export class HtmlVm {
	private worker: Worker | null = null;
	private blobUrl: string | null = null;
	private pending: Pending | null = null;
	private nextRequest = 1;
	private disposed = false;

	constructor(
		private readonly onState: (state: VmState) => void,
		private readonly onStop: (reason: string) => void,
	) {}

	private ensureWorker(): Worker {
		if (this.worker) return this.worker;
		if (typeof Worker === 'undefined' || typeof Blob === 'undefined' || typeof URL.createObjectURL !== 'function') {
			throw new AppError('engine-unavailable', '当前设备不支持 HTML 脚本运行时所需的后台线程');
		}
		try {
			this.blobUrl = URL.createObjectURL(new Blob([workerSource], { type: 'text/javascript' }));
			this.worker = new Worker(this.blobUrl);
		} catch (error) {
			throw new AppError('engine-unavailable', '无法启动 HTML 脚本线程', error);
		}
		this.worker.onmessage = (event: MessageEvent<{ type: string; requestId?: number; message?: string } & VmState>) => {
			if (this.disposed) return;
			const data = event.data;
			if (data.type === 'state') {
				const state: VmState = {
					tree: data.tree,
					diagnostics: data.diagnostics ?? [],
					stopped: data.stopped ?? false,
				};
				if (data.requestId && this.pending?.requestId === data.requestId) {
					const pending = this.pending;
					this.pending = null;
					window.clearTimeout(pending.timer);
					pending.resolve(state);
				} else {
					this.onState(state);
				}
				return;
			}
			if (data.type === 'stopped') {
				this.onStop('脚本超过运行预算，已停止');
				return;
			}
			if (data.type === 'error') {
				const message = data.message ?? '脚本运行时出错';
				if (data.requestId && this.pending?.requestId === data.requestId) {
					const pending = this.pending;
					this.pending = null;
					window.clearTimeout(pending.timer);
					pending.reject(new AppError('engine-unavailable', message));
				} else {
					this.onStop(message);
				}
			}
		};
		this.worker.onerror = (event) => {
			if (this.disposed) return;
			const error = new AppError('engine-unavailable', event.message || 'HTML 脚本线程异常');
			if (this.pending) {
				const pending = this.pending;
				this.pending = null;
				window.clearTimeout(pending.timer);
				pending.reject(error);
			} else {
				this.onStop(error.message);
			}
			this.terminate();
		};
		return this.worker;
	}

	private request(message: Record<string, unknown>, timeoutMs: number): Promise<VmState> {
		const worker = this.ensureWorker();
		if (this.pending) throw new AppError('engine-unavailable', '脚本请求尚未完成');
		const requestId = this.nextRequest++;
		return new Promise<VmState>((resolve, reject) => {
			const timer = window.setTimeout(() => {
				if (this.pending?.requestId !== requestId) return;
				this.pending = null;
				reject(new AppError('engine-unavailable', '脚本线程无响应，已终止'));
				this.onStop('脚本线程无响应，已终止');
				this.terminate();
			}, timeoutMs);
			this.pending = { requestId, resolve, reject, timer };
			worker.postMessage({ ...message, requestId });
		});
	}

	init(payload: VmInit): Promise<VmState> {
		return this.request({ type: 'init', ...payload }, 5000);
	}

	event(event: PageEvent): Promise<VmState> {
		return this.request({ type: 'event', event }, 1000);
	}

	terminate(): void {
		if (this.worker) {
			this.worker.terminate();
			this.worker = null;
		}
		if (this.blobUrl) {
			URL.revokeObjectURL(this.blobUrl);
			this.blobUrl = null;
		}
		if (this.pending) {
			window.clearTimeout(this.pending.timer);
			this.pending = null;
		}
	}

	dispose(): void {
		if (this.disposed) return;
		this.disposed = true;
		this.terminate();
	}
}
