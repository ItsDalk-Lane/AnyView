/**
 * Recalculates a workbook whole in a thread apart from the editor, and ends
 * the thread with its work, which lets the workbook go with it. The thread is
 * given the core's WebAssembly and the file, and gives back the file and plain
 * descriptions of what it could not compute; it is made for each recalculation
 * and takes nothing from the editor.
 *
 * One at a time: a recalculation holds the core's memory, and a second waits
 * for the first.
 */
import { AppError } from '../../core/contracts';
import { coreWasm, recalcWorkerUrl } from '../assets';
import type { Recalculation } from './recalc';

/** How long a recalculation may take before it is given up; the workbook is not changed then. */
const TIMEOUT_MS = 120_000;

type Answer =
	| { id: number; ok: true; bytes: ArrayBuffer }
	& {
			limited: string[];
			budgetExhausted: boolean;
			unevaluated: Recalculation['unevaluated'];
			warnings: Recalculation['warnings'];
		}
	| { id: number; ok: false; message: string };

let queue: Promise<unknown> = Promise.resolve();

/** Recalculates every formula of the file apart from the editor; what is given is left as it is. */
export function recalculateApart(bytes: Uint8Array): Promise<Recalculation> {
	const run = queue.then(() => inThread(bytes), () => inThread(bytes));
	queue = run;
	return run;
}

async function inThread(bytes: Uint8Array): Promise<Recalculation> {
	const url = recalcWorkerUrl();
	if (!url) throw new AppError('engine-unavailable', '缺少重算用的后台线程脚本，不能全部重算');
	// Read for this thread alone, that its buffer can be handed over.
	const wasm = (await coreWasm()).buffer as ArrayBuffer;
	return new Promise<Recalculation>((resolve, reject) => {
		const worker = new Worker(url);
		const timer = window.setTimeout(() => {
			worker.terminate();
			reject(new AppError('engine-unavailable', '全部重算超时，工作簿没有改变'));
		}, TIMEOUT_MS);
		const done = (): void => {
			window.clearTimeout(timer);
			worker.terminate();
		};
		worker.onmessage = (event: MessageEvent<Answer>) => {
			done();
			const answer = event.data;
			if (!answer.ok) {
				reject(new AppError('engine-unavailable', `全部重算没有完成：${answer.message}`));
				return;
			}
			resolve({ bytes: new Uint8Array(answer.bytes), limited: answer.limited, budgetExhausted: answer.budgetExhausted, unevaluated: answer.unevaluated, warnings: answer.warnings });
		};
		worker.onerror = (event) => {
			done();
			reject(new AppError('engine-unavailable', `重算线程出错：${event.message}`));
		};
		// A copy, as handing a buffer over empties it where it came from.
		const file = new Uint8Array(bytes);
		worker.postMessage({ id: 1, wasm, bytes: file.buffer }, [wasm, file.buffer]);
	});
}
