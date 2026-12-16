/**
 * What the editor tells a plugin about where the user is, and the one way it
 * gives to move them. The engine's public API has neither: it edits cells and
 * answers what they hold, but says nothing of the selection. A plugin is told
 * of every change of the selection, and may select cells itself — but only
 * from inside its own commands, each of which is given a fresh context. So
 * the document keeps what it wants done, and has one command that does it.
 */
import { defineXlsxPlugin, type XlsxPlugin, type XlsxPluginCellCommit, type XlsxPluginCommitDecision, type XlsxPluginContext, type XlsxPluginSelection, type XlsxPluginSnapshot } from '@betteroffice/xlsx-react';
import { AppError } from '../../core/contracts';

export const WORKBOOK_PLUGIN = 'anyview-workbook';

type Context = XlsxPluginContext<null>;
/** What is done with a fresh context of the plugin. */
export type PluginAction = (context: Context) => void | Promise<void>;
/** The engine's selection of cells: the cell it started at, the one it ends at, and the rectangle when it is more than a line of cells. */
export type EngineCells = NonNullable<XlsxPluginSelection>['cells'];
type Runner = { commands: { execute(id: 'plugin:anyview-workbook/act', args: null): Promise<{ ok: true } | { ok: false; failure: { message?: string } }> } };

/** The editor's view of a workbook as a plugin sees it: where the selection is, and how to move it. */
export class WorkbookView {
	/** The active sheet and what is selected on it; null while nothing is. */
	selection: XlsxPluginSelection = null;
	/** The last the plugin was told of the editor. */
	snapshot: XlsxPluginSnapshot | null = null;
	/** Told when the selection, the focus or the document changed. */
	watch: (() => void) | null = null;
	/** Says whether a cell may be written by typing, clearing, pasting or cutting; null when every cell may. */
	editable: ((cell: { sheetId: string; row: number; col: number }) => boolean) | null = null;
	/** Says of what is about to be written into a cell — with what it would get — whether it is taken as it is, replaced or refused, and why; null when every write is taken. */
	commit: ((commit: XlsxPluginCellCommit) => XlsxPluginCommitDecision) | null = null;
	/** What was selected on each sheet when the user was last on it, by the engine's id of the sheet. */
	private readonly lastOn = new Map<string, NonNullable<XlsxPluginSelection>['cells']>();
	/** Told when a frame of a workbook other than the one showing at the time is painted. */
	private paintedAfter: (() => void) | null = null;
	/** How many times the editor has told of its selection since the plugin was made. */
	changes = 0;
	private definition: XlsxPlugin | null = null;
	private action: PluginAction | null = null;

	/** The plugin the editor is given, made once: the editor keeps a plugin's state by its definition. */
	plugin(): XlsxPlugin {
		if (!this.definition) {
			this.definition = defineXlsxPlugin<null>({
				id: WORKBOOK_PLUGIN,
				createState: () => null,
				initialize: (context) => this.see(context),
				// Asked of every cell a gesture of the user's would write, before the gesture is taken in: a cell that may not be
				// written is refused here, where the refusal costs nothing, rather than by the engine after it took the gesture in,
				// which leaves every later call of the editor's API refused as well.
				cellEditable: (_context, cell) => (this.editable ? this.editable(cell) : true),
				// Asked of each cell a gesture of the user's would write, with what it would get, before it is written: a refusal refuses the whole gesture.
				beforeCellCommit: (_context, commit): XlsxPluginCommitDecision => (this.commit ? this.commit(commit) : { action: 'accept' }),
				onEvent: (context, event) => {
					this.see(context);
					// How the grid was painted is not a change the controls show.
					if (event.type === 'layout-change') this.paintedAfter?.();
					else this.watch?.();
					if (event.type === 'selection-change' || event.type === 'selection-settle') this.changes += 1;
				},
				commands: [
					{
						id: 'act',
						label: '执行',
						mutatesDocument: false,
						execute: async (context) => {
							const action = this.action;
							this.action = null;
							if (!action) return { ok: true, status: 'noop' as const };
							await action(context);
							return { ok: true, status: 'executed' as const };
						},
					},
				],
			});
		}
		return this.definition;
	}

	private see(context: Context): void {
		this.snapshot = context.snapshot;
		this.selection = context.snapshot.selection;
		// Where the user was on a sheet is kept, to be put back when they come to it.
		if (this.selection?.cells) this.lastOn.set(this.selection.sheetId, this.selection.cells);
	}

	/** What was selected on a sheet when the user was last on it: the engine's cells, or null when nothing is known of it. */
	remembered(sheetId: string): EngineCells | null {
		return this.lastOn.get(sheetId) ?? null;
	}

	/**
	 * Resolves once the editor has painted a frame of a workbook other than the one it shows now — what follows a click or a keystroke needs a grid that is there
	 * to take it — or, after a while, whatever was painted.
	 */
	painted(timeout = 1500): Promise<void> {
		const before = this.snapshot?.generation ?? null;
		return new Promise((resolve) => {
			const finish = (): void => {
				this.paintedAfter = null;
				window.clearTimeout(timer);
				resolve();
			};
			const timer = window.setTimeout(finish, timeout);
			this.paintedAfter = () => {
				if (this.snapshot?.generation !== before) finish();
			};
		});
	}

	/** Does something with a fresh context of the plugin, which is the only way to reach the editor's navigation. */
	async act(runner: Runner, action: PluginAction): Promise<void> {
		if (this.action) throw new AppError('conflict', '上一个操作还没有结束');
		const run = runner.commands.execute.bind(runner.commands, 'plugin:anyview-workbook/act', null);
		for (let attempt = 0; ; attempt++) {
			this.action = action;
			try {
				const result = await run();
				if (result.ok) return;
				const code = 'code' in result.failure ? String(result.failure.code) : '';
				// Right after a gesture of the user's the editor refused, it can still be finishing that gesture; a refusal that says so is tried again.
				// So is one that says the plugin's command is not there: for a moment after a workbook replaces the one shown, the plugin is not loaded again yet.
				const brief = code === 'input-failed' || code === 'unsupported-command' || code === 'plugin-unavailable';
				if (brief && attempt < 24) {
					await new Promise((resolve) => window.setTimeout(resolve, 60));
					continue;
				}
				throw new AppError(code === 'read-only' || code === 'permission-denied' ? 'permission' : 'engine-unavailable', `编辑器没有运行这个操作：${result.failure.message ?? ''}`, { code, message: result.failure.message });
			} finally {
				this.action = null;
			}
		}
	}
}
