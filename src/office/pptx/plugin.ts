/**
 * What the presentation editor tells a plugin of where the user is: which slide is shown, what is
 * selected on it, and when either or the deck changed. The engine's public API edits slides and
 * answers what they hold, but says nothing of the slide in view; a plugin is told of it with every
 * change. So the deck keeps its list of slides current from what the editor says here.
 */
import { definePptxPlugin, type PptxPlugin, type PptxPluginContext, type PptxPluginSelection, type PptxPluginSnapshot } from '@betteroffice/pptx-react';

export const DECK_PLUGIN = 'anyview-deck';

type Context = PptxPluginContext<null>;

/** The editor's view of a deck as a plugin sees it: the slide in view and what is selected on it. */
export class DeckView {
	/** The slide in view and its selection; null while nothing is. */
	selection: PptxPluginSelection = null;
	/** The last the plugin was told of the editor. */
	snapshot: PptxPluginSnapshot | null = null;
	/** The last context the plugin was given: what it may ask of the editor's geometry and navigation for the deck it shows. */
	context: Context | null = null;
	/** Told when the slide in view, the selection or the deck changed. */
	watch: (() => void) | null = null;
	private readonly listeners = new Set<() => void>();
	private definition: PptxPlugin | null = null;

	/** Told, as `watch` is, when the slide in view, the selection or the deck changed. Gives what stops it. */
	listen(listener: () => void): () => void {
		this.listeners.add(listener);
		return () => {
			this.listeners.delete(listener);
		};
	}

	/** Tells whoever listens — `watch` first — that the slide in view, the selection or the deck changed. */
	announce(): void {
		this.watch?.();
		for (const one of this.listeners) one();
	}

	/** The plugin the editor is given, made once: the editor keeps a plugin's state by its definition. */
	plugin(): PptxPlugin {
		if (!this.definition) {
			this.definition = definePptxPlugin<null>({
				id: DECK_PLUGIN,
				createState: () => null,
				initialize: (context) => this.see(context),
				onEvent: (context, event) => {
					this.see(context);
					// How a slide was painted is no change for the list of slides to show.
					if (event.type !== 'layout-change') this.announce();
				},
			});
		}
		return this.definition;
	}

	private see(context: Context): void {
		this.snapshot = context.snapshot;
		this.selection = context.snapshot.selection;
		this.context = context;
	}

	/** The engine's id of the slide in view; null while none is. The slide selected, or else the one the editor shows — before the user has chosen any. */
	get current(): string | null {
		return this.selection?.slideId ?? this.snapshot?.layout?.slideId ?? null;
	}

	/** Where the user counts the slide in view, from 1; 1 while the editor has not said. */
	get number(): number {
		return this.selection?.slide ?? this.snapshot?.layout?.slide ?? 1;
	}
}
