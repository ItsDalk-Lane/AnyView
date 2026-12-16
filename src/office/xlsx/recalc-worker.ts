/**
 * The thread a whole workbook is recalculated in, apart from the editor. It is
 * given the core's WebAssembly once, then a file, and gives back the file with
 * every formula's result. Nothing of the editor crosses to it: the bytes of a
 * file and plain descriptions come back. The thread is ended by the editor's
 * side once it has answered, which lets the workbook go with it.
 *
 * Messages both ways, matched by `id`; see recalc.ts for what a recalculation says.
 */
import { recalculateWorkbook, startCore, type Recalculation } from './recalc';

type Request = { id: number; wasm?: ArrayBuffer; bytes: ArrayBuffer };
type Response = { id: number; ok: true; bytes: ArrayBuffer } & Omit<Recalculation, 'bytes'> | { id: number; ok: false; message: string };

const scope = globalThis as unknown as {
	onmessage: ((event: MessageEvent<Request>) => void) | null;
	postMessage(message: Response, transfer?: Transferable[]): void;
};

scope.onmessage = (event: MessageEvent<Request>) => {
	const request = event.data;
	void (async () => {
		try {
			if (request.wasm) await startCore(request.wasm);
			const result = recalculateWorkbook(new Uint8Array(request.bytes));
			const bytes = result.bytes.buffer as ArrayBuffer;
			scope.postMessage(
				{ id: request.id, ok: true, bytes, limited: result.limited, budgetExhausted: result.budgetExhausted, unevaluated: result.unevaluated, warnings: result.warnings },
				[bytes],
			);
		} catch (error) {
			scope.postMessage({ id: request.id, ok: false, message: error instanceof Error ? error.message : String(error) });
		}
	})();
};
