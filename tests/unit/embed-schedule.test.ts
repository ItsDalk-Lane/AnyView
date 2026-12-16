import { describe, expect, it } from 'vitest';
import { Limiter } from '../../src/embeds/manager';
import { displaySize, EMBED_HEIGHT, EMBED_PARALLEL, isHeavy } from '../../src/embeds/container';

describe('embed scheduling (E05)', () => {
	it('runs only the allowed number of heavy tasks at once and keeps the order', async () => {
		const limiter = new Limiter(2);
		const events: string[] = [];
		let release!: () => void;
		const gate = new Promise<void>((resolve) => {
			release = resolve;
		});
		const task = (name: string, waits: boolean) => async (): Promise<string> => {
			events.push(`start ${name}`);
			if (waits) await gate;
			events.push(`end ${name}`);
			return name;
		};
		const all = Promise.all([
			limiter.run(task('a', true)), limiter.run(task('b', true)), limiter.run(task('c', false)), limiter.run(task('d', false)),
		]);
		await new Promise((resolve) => setTimeout(resolve, 0));
		expect(events).toEqual(['start a', 'start b']);
		expect(limiter.load).toEqual({ active: 2, queued: 2 });
		release();
		expect(await all).toEqual(['a', 'b', 'c', 'd']);
		expect(events.slice(2)).toEqual(['end a', 'end b', 'start c', 'end c', 'start d', 'end d']);
		expect(limiter.load).toEqual({ active: 0, queued: 0 });
	});

	it('passes a failure to its caller and still serves the tasks waiting behind it', async () => {
		const limiter = new Limiter(1);
		const failing = limiter.run(async () => {
			throw new Error('engine failed');
		});
		const after = limiter.run(async () => 'next');
		await expect(failing).rejects.toThrow('engine failed');
		expect(await after).toBe('next');
		expect(limiter.load.active).toBe(0);
	});

	it('keeps working after a task that throws before returning a promise', async () => {
		const limiter = new Limiter(1);
		const sudden = (): Promise<string> => {
			throw new Error('sudden');
		};
		await expect(limiter.run(sudden)).rejects.toThrow('sudden');
		expect(await limiter.run(async () => 'ok')).toBe('ok');
		expect(limiter.load).toEqual({ active: 0, queued: 0 });
	});

	it('keeps a requested size inside what a note can show, with the default height where none is asked', () => {
		expect(displaySize(undefined, false)).toEqual({ width: undefined, height: EMBED_HEIGHT.desktop });
		expect(displaySize(undefined, true)).toEqual({ width: undefined, height: EMBED_HEIGHT.mobile });
		expect(EMBED_HEIGHT).toEqual({ desktop: 420, mobile: 300 });
		// The user's setting replaces the desktop default; the phone keeps its own, smaller one.
		expect(displaySize(undefined, false, { height: 600 })).toEqual({ width: undefined, height: 600 });
		expect(displaySize(undefined, true, { height: 600 })).toEqual({ width: undefined, height: 300 });
		// The setting is held to the same range as a size a note asks for.
		expect(displaySize(undefined, false, { height: 5000 })).toEqual({ width: undefined, height: 1200 });
		expect(displaySize({ width: 640, height: 360 }, false)).toEqual({ width: 640, height: 360 });
		// A size far outside the ranges is brought to their edges.
		expect(displaySize({ width: 99999, height: 2 }, false)).toEqual({ width: 1600, height: 120 });
		expect(displaySize({ width: 10 }, true)).toEqual({ width: 240, height: 300 });
	});

	it('counts every engine that has to decode a file as heavy work', () => {
		// Plain text and CSV tables are drawn straight from the bytes; the rest open an engine first.
		expect((['text', 'html', 'csv', 'docx', 'xlsx', 'pptx', 'pdf'] as const).filter((format) => isHeavy(format))).toEqual([
			'html', 'docx', 'xlsx', 'pptx', 'pdf',
		]);
		expect(EMBED_PARALLEL).toEqual({ desktop: 2, mobile: 1 });
	});
});
