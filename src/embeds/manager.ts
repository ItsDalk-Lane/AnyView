/**
 * The embeddings of one note, and the limits they share. Heavy files are
 * opened a few at a time, an embedding that scrolls out of view releases what
 * it holds, and a changed file reloads only the embeddings that show it.
 */
import { EmbedContainer, type EmbedServices, type EmbedScheduler } from './container';
import type { EmbedTarget } from './links';

/** Runs heavy work a few at a time, in the order asked. */
export class Limiter implements EmbedScheduler {
	private active = 0;
	private readonly waiting: Array<() => void> = [];

	constructor(readonly parallel: number) {}

	/** How many tasks run now, and how many wait. */
	get load(): { active: number; queued: number } {
		return { active: this.active, queued: this.waiting.length };
	}

	run<T>(task: () => Promise<T>): Promise<T> {
		return new Promise<T>((resolve, reject) => {
			const start = (): void => {
				this.active++;
				Promise.resolve().then(task).then(
					(value: T) => {
						// The turn is given up before the caller continues, so the load it reads is current.
						this.done();
						resolve(value);
					},
					(error: unknown) => {
						this.done();
						reject(error instanceof Error ? error : new Error(String(error)));
					},
				);
			};
			if (this.active < this.parallel) start();
			else this.waiting.push(start);
		});
	}

	private done(): void {
		this.active--;
		this.waiting.shift()?.();
	}
}

/** Tells whether an embedding is near the viewport; returns what stops watching it. */
export type Watcher = (el: HTMLElement, listener: (near: boolean) => void) => () => void;

/** One observer per window, so every embedding shown there shares it. */
export function viewportWatcher(margin = '600px 0px'): Watcher {
	const windows = new Map<Document, { observer: IntersectionObserver; listeners: Map<Element, (near: boolean) => void> }>();
	return (el, listener) => {
		const view = el.ownerDocument.defaultView;
		// Without an observer everything counts as near: it is shown, only never released early.
		if (!view || typeof view.IntersectionObserver === 'undefined') {
			listener(true);
			return () => undefined;
		}
		let shared = windows.get(el.ownerDocument);
		if (!shared) {
			const listeners = new Map<Element, (near: boolean) => void>();
			const observer = new view.IntersectionObserver((entries) => {
				for (const entry of entries) listeners.get(entry.target)?.(entry.isIntersecting);
			}, { rootMargin: margin });
			shared = { observer, listeners };
			windows.set(el.ownerDocument, shared);
		}
		shared.listeners.set(el, listener);
		shared.observer.observe(el);
		return () => {
			shared?.listeners.delete(el);
			shared?.observer.unobserve(el);
		};
	};
}

/** Where an embedding stands in its note: what shows the note, the note, the lines it takes, and its place on the line. */
export type EmbedPlace = {
	/** The surface that shows the note: an editor's content, or the host's name for one rendering in reading mode. */
	surface: object | string;
	source: string;
	fromLine: number;
	toLine: number;
	column: number;
};

/**
 * How long an embedding that went out of view keeps what it shows. A widget
 * that is only redrawn (the cursor came onto its line and left again) comes
 * back within this time and finds its page still open.
 */
export const EMBED_RELEASE_DELAY_MS = 1200;

export class EmbedManager {
	private readonly limiter: Limiter;
	private readonly watch: Watcher;
	private readonly live = new Set<EmbedContainer>();
	/** The places showing an embedding, per surface, so no place gets two. */
	private readonly claimed = new Map<object | string, Map<string, EmbedContainer>>();
	/** Where each living embedding is registered, so it can be let go or moved. */
	private readonly placed = new WeakMap<EmbedContainer, { key: string; registry: Map<string, EmbedContainer>; surface: object | string }>();

	constructor(private readonly options: {
		services: EmbedServices;
		parallel: number;
		watch?: Watcher;
	}) {
		this.limiter = new Limiter(Math.max(1, options.parallel));
		this.watch = options.watch ?? viewportWatcher();
	}

	get load(): { active: number; queued: number } {
		return this.limiter.load;
	}

	/** How many embeddings exist now. */
	get count(): number {
		return this.live.size;
	}

	/** The embeddings that exist now. */
	get all(): readonly EmbedContainer[] {
		return [...this.live];
	}

	/** Registers an embedding under the key of its place. */
	private claim(container: EmbedContainer, place: EmbedPlace): { key: string; registry: Map<string, EmbedContainer> } {
		let registry = this.claimed.get(place.surface);
		if (!registry) {
			registry = new Map();
			this.claimed.set(place.surface, registry);
		}
		const { source, fromLine, toLine, column } = place;
		const at = { key: `${source}|${fromLine}|${toLine}|${column}`, registry, surface: place.surface };
		this.placed.set(container, at);
		return at;
	}

	/** Takes an embedding's registration away, as when it ends. */
	private unclaim(container: EmbedContainer): void {
		const at = this.placed.get(container);
		if (!at) return;
		this.placed.delete(container);
		if (at.registry.get(at.key) === container) {
			at.registry.delete(at.key);
			if (at.registry.size === 0) this.claimed.delete(at.surface);
		}
	}

	/**
	 * Makes the embedding for one place in a note. The place is the note, the
	 * surface that shows it, the line and the column: a file shown twice in a
	 * note gets an embedding of its own at each place, and two surfaces (two
	 * panes, or reading mode and an editor) never share one. A newer request
	 * for a place that already shows one replaces it, because the older
	 * embedding belongs to a rendering on its way out.
	 */
	create(options: { target: EmbedTarget; place?: EmbedPlace; doc: Document; lifetime: AbortSignal }): EmbedContainer {
		const container = new EmbedContainer({
			target: options.target,
			services: this.options.services,
			scheduler: this.limiter,
			doc: options.doc,
			lifetime: options.lifetime,
		});
		let release: number | null = null;
		if (options.place) {
			const { key, registry } = this.claim(container, options.place);
			registry.get(key)?.dispose();
			registry.set(key, container);
		}
		this.live.add(container);
		options.lifetime.addEventListener('abort', () => {
			this.live.delete(container);
			if (release !== null) options.doc.defaultView?.clearTimeout(release);
			this.unclaim(container);
		}, { once: true });
		const watch = this.watch(container.el, (near) => {
			if (near) {
				if (release !== null) options.doc.defaultView?.clearTimeout(release);
				release = null;
				void container.enter();
				return;
			}
			// Out of view is certain only once it lasted a moment; until then the display is kept.
			if (release === null) {
				release = options.doc.defaultView?.setTimeout(() => {
					release = null;
					container.leave();
				}, EMBED_RELEASE_DELAY_MS) ?? null;
				if (release === null) container.leave();
			}
		});
		options.lifetime.addEventListener('abort', watch, { once: true });
		return container;
	}

	/**
	 * An embedding of the live preview went with its line to another line: its
	 * registration follows, or the next embedding to land on its old line
	 * would take it for a leftover and end it. What is registered at the line
	 * it comes to is left alone: that is an embedding on its way elsewhere too.
	 */
	move(container: EmbedContainer, place: EmbedPlace): void {
		if (!this.placed.has(container)) return;
		this.unclaim(container);
		const { key, registry } = this.claim(container, place);
		registry.set(key, container);
	}

	/** A file was saved or changed: the embeddings that show it, and only those, look again. */
	fileChanged(path: string): number {
		let reloaded = 0;
		for (const container of this.live) {
			if (container.path !== path) continue;
			void container.refresh();
			reloaded++;
		}
		return reloaded;
	}

	/** A file was renamed: its embeddings follow it to the new path. */
	fileRenamed(from: string, to: string): number {
		let moved = 0;
		for (const container of this.live) {
			if (container.path !== from) continue;
			container.relocate(to);
			moved++;
		}
		return moved;
	}

	/** A file was deleted: its embeddings say so and keep their place. */
	fileDeleted(path: string): number {
		let released = 0;
		for (const container of this.live) {
			if (container.path !== path) continue;
			container.gone(`文件已不存在：${path}`);
			released++;
		}
		return released;
	}

	dispose(): void {
		for (const container of this.live) container.dispose();
		this.live.clear();
		this.claimed.clear();
	}
}
