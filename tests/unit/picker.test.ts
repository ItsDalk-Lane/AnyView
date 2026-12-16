import { describe, expect, it } from 'vitest';
import { Outcome, VaultPicker, type Picker } from '../../src/host/picker';

/** A window as the host has one: it is shown by `open`, and ends with a choice or with nothing. */
function window<T>(): Picker<T> & { shown: () => boolean; choose(item: T): void; end(): void } {
	let resolve!: (value: T | null) => void;
	let shown = false;
	const picker: Picker<T> = {
		open: () => {
			shown = true;
		},
		close: () => {
			if (!shown) return;
			shown = false;
			resolve(null);
		},
		result: new Promise<T | null>((done) => {
			resolve = done;
		}),
	};
	return {
		...picker,
		shown: () => shown,
		choose: (item) => {
			shown = false;
			resolve(item);
		},
		end: () => {
			shown = false;
			resolve(null);
		},
	};
}

describe('asking the user for a vault file (S08)', () => {
	const bytes = new Uint8Array([137, 80, 78, 71]);
	const read = async (path: string) => ({ path, bytes });

	it('shows the window before it waits, and gives the file that was chosen', async () => {
		const one = window<string>();
		const picker = new VaultPicker(read, () => undefined);
		let settled = false;
		const asking = picker.pick(() => one).then((file) => {
			settled = true;
			return file;
		});
		// The window is up by the time the request returns to its caller, and nothing comes of it until the user decides.
		expect(one.shown()).toBe(true);
		expect(picker.open).toBe(true);
		await Promise.resolve();
		expect(settled).toBe(false);
		one.choose('图片/风景.png');
		expect(await asking).toEqual({ path: '图片/风景.png', bytes });
		expect(picker.open).toBe(false);
	});

	it('gives nothing when the window is cancelled, and reads no file', async () => {
		const one = window<string>();
		let reads = 0;
		const picker = new VaultPicker(async (path: string) => {
			reads++;
			return read(path);
		}, () => undefined);
		const asking = picker.pick(() => one);
		one.end();
		expect(await asking).toBeNull();
		expect(reads).toBe(0);
	});

	it('ends as nothing chosen when the view that asked closes while the window is up', async () => {
		const one = window<string>();
		const picker = new VaultPicker(read, () => undefined);
		const asking = picker.pick(() => one);
		picker.close();
		expect(await asking).toBeNull();
		expect(one.shown()).toBe(false);
		// Closing again, with no window up, is nothing.
		expect(() => picker.close()).not.toThrow();
	});

	it('keeps one window at a time: a request that comes while one is up ends that one', async () => {
		const one = window<string>();
		const two = window<string>();
		const picker = new VaultPicker(read, () => undefined);
		const first = picker.pick(() => one);
		const second = picker.pick(() => two);
		expect(one.shown()).toBe(false);
		expect(await first).toBeNull();
		two.choose('图片/第二张.png');
		expect(await second).toEqual({ path: '图片/第二张.png', bytes });
	});

	it('says why a chosen file could not be read, and gives nothing', async () => {
		const said: string[] = [];
		const picker = new VaultPicker(async () => {
			throw new Error('文件已不存在');
		}, (message) => said.push(message));
		const one = window<string>();
		const asking = picker.pick(() => one);
		one.choose('图片/已删.png');
		expect(await asking).toBeNull();
		expect(said).toEqual(['文件已不存在']);
		expect(picker.open).toBe(false);
	});

	it('gives nothing, and leaves no window, when the window fails to be shown', async () => {
		const one = window<string>();
		const broken: Picker<string> = { ...one, open: () => {
			throw new Error('无法显示窗口');
		} };
		const picker = new VaultPicker(read, () => undefined);
		await expect(picker.pick(() => broken)).rejects.toThrow('无法显示窗口');
		expect(picker.open).toBe(false);
	});
});

describe('how a picker window ends (S08)', () => {
	it('gives the choice when the host closes the window first and tells the choice right after', async () => {
		const outcome = new Outcome<string>();
		// The order of the host's own window on a choice: close, then the choice, in the same moment.
		outcome.closed();
		outcome.chosen('图片/风景.png');
		expect(await outcome.promise).toBe('图片/风景.png');
	});

	it('gives the choice when it is told before the window closes', async () => {
		const outcome = new Outcome<string>();
		outcome.chosen('图片/风景.png');
		outcome.closed();
		expect(await outcome.promise).toBe('图片/风景.png');
	});

	it('gives nothing when the window is closed without a choice, once the moment has passed', async () => {
		const outcome = new Outcome<string>();
		outcome.closed();
		expect(await outcome.promise).toBeNull();
	});

	it('is settled once: a choice told long after the window closed is not the outcome', async () => {
		const outcome = new Outcome<string>();
		outcome.closed();
		expect(await outcome.promise).toBeNull();
		outcome.chosen('图片/迟到的.png');
		expect(await outcome.promise).toBeNull();
	});
});
