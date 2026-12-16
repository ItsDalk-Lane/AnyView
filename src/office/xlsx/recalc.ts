/**
 * Recalculation of every formula outside the editor. The editor recalculates
 * what an edit reaches, and has no way to recalculate a whole workbook; the
 * core it is made of has. A copy of the file is opened in a thread of its own,
 * with the core started from its local WebAssembly, recalculated, saved, and
 * let go: nothing of the editor's is touched, and the thread goes with the
 * workbook when it is done.
 *
 * What the core cannot compute it leaves as the file had it — external data
 * and script functions are never run — and says which cells those are.
 */
import { initWasm, openWorkbook, type SaveWarning, type UnevaluatedCellStatus } from '@betteroffice/xlsx';

/** What becomes of a workbook recalculated whole. */
export type Recalculation = {
	/** The file with every formula's result as the core computed it; the formulas are where they were. */
	bytes: Uint8Array;
	/** The cells the core stopped at its limit, which keep what they showed: their results may be stale. */
	limited: string[];
	/** Whether the recalculation ran out of its budget, leaving cells beyond the limit as they were. */
	budgetExhausted: boolean;
	/** The formulas the core cannot compute — external data, script functions, names it does not know — which keep what the file stored. */
	unevaluated: UnevaluatedCellStatus[];
	/** The parts the save wrote differently from what the workbook holds. */
	warnings: SaveWarning[];
};

/** Starts the core once, from the WebAssembly it is made of as the device has it locally; starting it again is nothing. */
export async function startCore(wasm: ArrayBuffer): Promise<void> {
	await initWasm(wasm);
}

/** Recalculates every formula of a workbook and saves it; the workbook is let go with what is returned. */
export function recalculateWorkbook(bytes: Uint8Array): Recalculation {
	const handle = openWorkbook(bytes);
	const status = handle.recalculate();
	const saved = handle.saveWithWarnings();
	// A copy of its own, so that what is returned does not hold the core's memory: it can be handed to another thread whole.
	const out = new Uint8Array(saved.bytes);
	return { bytes: out, limited: status.limitedCells, budgetExhausted: status.budgetExhausted === true, unevaluated: status.unevaluatedCells ?? [], warnings: saved.warnings };
}
