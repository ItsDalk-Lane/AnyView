/**
 * The flow around a window that asks the user for a file of the vault: the
 * window is opened before anything waits on it, only one is open at a time,
 * and it always comes to an end — with a file, or with nothing — when the
 * user decides, when the view that asked closes, or when the plugin unloads.
 */

/** What such a window does; the host's own window is one of these. */
export type Picker<T> = {
	open(): void;
	close(): void;
	/** What was chosen; null when the window was closed without a choice. */
	readonly result: Promise<T | null>;
};

/** What a choice comes to: the file's path in the vault and its bytes. */
export type PickedFile = { path: string; bytes: Uint8Array };

/**
 * How a picker window ends, settled once. The host's own window says a choice
 * in two ways: by the choice, and by closing. On a choice it closes first and
 * tells the choice right after, in the same moment; on a cancel it only closes.
 * So closing settles nothing at once, only once the moment has passed, and a
 * choice settles at once, whatever comes after it.
 */
export class Outcome<T> {
	readonly promise: Promise<T | null>;
	private settle!: (value: T | null) => void;

	constructor() {
		this.promise = new Promise<T | null>((resolve) => {
			this.settle = resolve;
		});
	}

	/** Something was chosen: that is how the window ended. */
	chosen(item: T): void {
		this.settle(item);
	}

	/** The window closed: nothing was chosen, unless a choice is told in this same moment. */
	closed(): void {
		queueMicrotask(() => this.settle(null));
	}
}

export class VaultPicker<T> {
	private current: Picker<T> | null = null;

	constructor(
		private readonly read: (chosen: T) => Promise<PickedFile>,
		/** Says why a chosen file could not be read. */
		private readonly say: (message: string) => void,
	) {}

	/**
	 * Opens a window and waits for it to end. Null when nothing was chosen,
	 * or when the file that was chosen could not be read; the reason is said
	 * then.
	 */
	async pick(make: () => Picker<T>): Promise<PickedFile | null> {
		// One window at a time: a request that comes while one is open ends that one, as nothing chosen.
		this.current?.close();
		const picker = make();
		this.current = picker;
		let chosen: T | null;
		try {
			picker.open();
			chosen = await picker.result;
		} finally {
			if (this.current === picker) this.current = null;
		}
		if (chosen === null) return null;
		try {
			return await this.read(chosen);
		} catch (error) {
			this.say(error instanceof Error ? error.message : String(error));
			return null;
		}
	}

	/** Ends the window that is open, as when the view that asked for it closes: it comes back as nothing chosen. */
	close(): void {
		this.current?.close();
	}

	/** Whether a window is open. */
	get open(): boolean {
		return this.current !== null;
	}
}
