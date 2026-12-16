/**
 * Connects the read-only embeddings to the host: reading mode, live preview,
 * the `anyview` code block, and the vault events that keep an embedding up to
 * date with the saved file. The selectors for what the host draws in a note
 * stay with the reading adapter; everything else that knows the host's
 * interfaces is here.
 */
import {
	MarkdownRenderChild,
	Platform,
	TFile,
	editorInfoField,
	editorLivePreviewField,
	parseLinktext,
	type MarkdownPostProcessorContext,
} from 'obsidian';
import type { Extension } from '@codemirror/state';
import type { EditorView } from '@codemirror/view';
import type AnyViewPlugin from '../main';
import { AppError } from '../core/contracts';
import { sha256Hex } from '../core/bytes';
import { clear, element } from '../core/dom';
import { detectFormat, isReadOnlyFormat } from '../core/formats';
import { EMBED_PARALLEL, type EmbedServices } from '../embeds/container';
import { resolveEmbed, type EmbedRequest, type EmbedResolution, type LinkLookup } from '../embeds/links';
import { EmbedManager } from '../embeds/manager';
import { codeBlockOutcome, codeBlockRequest } from '../embeds/code-block';
import { filesNamed, indexNames, type NameIndex } from '../embeds/name-index';
import { embedExtension, refreshEmbeds, type EmbedHost, type EmbedMount } from '../embeds/live-preview';
import { takeSection, type SectionHandle } from '../embeds/reading';
import { openFileInAnyView } from './open';

/** What lives and ends with the host's renderer caring for one part of the note. */
class EmbedChild extends MarkdownRenderChild {
	private end: (() => void) | null = null;

	constructor(
		containerEl: HTMLElement,
		private readonly start: () => () => void,
	) {
		super(containerEl);
	}

	// The watching of the embedding starts only once the host loads this part.
	override onload(): void {
		this.end = this.start();
	}

	// Going out of the note cancels what the embedding still has in flight, and gives the host its nodes back.
	override onunload(): void {
		const end = this.end;
		this.end = null;
		end?.();
	}
}

export class AnyViewEmbeds {
	private readonly manager: EmbedManager;
	private readonly extension: Extension;
	private readonly views = new Set<EditorView>();
	/** The parts of notes that show embeddings, so their links can be followed again and their nodes restored on unload. */
	private readonly sections = new Map<SectionHandle, EmbedChild>();
	/** Vault files by lower-cased name; rebuilt whenever the vault changes. */
	private names: NameIndex | null = null;

	constructor(private readonly plugin: AnyViewPlugin) {
		this.manager = new EmbedManager({
			services: this.services(),
			parallel: Platform.isMobile ? EMBED_PARALLEL.mobile : EMBED_PARALLEL.desktop,
		});
		this.extension = embedExtension(this.editorHost(), {
			attach: (view) => this.views.add(view),
			detach: (view) => this.views.delete(view),
		});
	}

	register(): void {
		const { plugin } = this;
		const { vault } = plugin.app;
		plugin.registerMarkdownPostProcessor(this.section);
		plugin.registerMarkdownCodeBlockProcessor('anyview', this.block);
		plugin.registerEditorExtension(this.extension);
		plugin.registerEvent(vault.on('create', (file) => {
			if (!(file instanceof TFile)) return;
			this.names = null;
			// A file that appeared answers every embedding that was waiting for it, and may settle a name that was not unique.
			this.manager.fileChanged(file.path);
			this.follow();
		}));
		plugin.registerEvent(vault.on('modify', (file) => {
			// Only the embeddings showing this file look again; an unchanged saved version is left as it is.
			if (file instanceof TFile) this.manager.fileChanged(file.path);
		}));
		plugin.registerEvent(vault.on('rename', (file, oldPath) => {
			if (!(file instanceof TFile)) return;
			this.names = null;
			this.manager.fileRenamed(oldPath, file.path);
			this.manager.fileChanged(file.path);
			this.follow();
		}));
		plugin.registerEvent(vault.on('delete', (file) => {
			if (!(file instanceof TFile)) return;
			this.names = null;
			this.manager.fileDeleted(file.path);
			this.follow();
		}));
		// A save from one of this plugin's own tabs reaches the embeddings through the same door as any other change.
		plugin.register(plugin.onSaved((path) => this.manager.fileChanged(path)));
		plugin.register(() => this.dispose());
	}

	/** What the embeddings may do. None of it writes a file. */
	private services(): EmbedServices {
		const app = this.plugin.app;
		return {
			read: async (path) => {
				const file = app.vault.getAbstractFileByPath(path);
				if (!(file instanceof TFile)) return null;
				const bytes = new Uint8Array(await app.vault.readBinary(file));
				return { path: file.path, bytes, hash: sha256Hex(bytes) };
			},
			handler: (format) => this.plugin.handlerFor(format),
			open: (path, page) => void this.open(path, page),
			resourceHost: this.plugin.resourceHost(),
			mobile: Platform.isMobile,
			defaultHeight: this.plugin.settings.defaultEmbedHeight,
		};
	}

	/** The only way out of an embedding: the file opens in a tab of its own, editable or read-only as its format allows. */
	private async open(path: string, page?: number): Promise<void> {
		const file = this.plugin.app.vault.getFileByPath(path);
		if (!file) return;
		const format = detectFormat(file.path);
		const options = format && isReadOnlyFormat(format) ? { mode: 'preview' as const } : { mode: 'edit' as const };
		void page;
		try {
			await openFileInAnyView(this.plugin.app, file, options);
		} catch (error) {
			// Opening a tab failed; the embedding stays as it is and the reason goes to the console without any file content.
			console.warn('AnyView: could not open the embedded file in a tab', error instanceof AppError ? error.code : 'unknown');
		}
	}

	/** Follows an embed's link from the note it is in. */
	private resolve(request: EmbedRequest, sourcePath: string): EmbedResolution {
		// PDF always stays with Obsidian's own reader and embed.
		const format = detectFormat(request.link);
		if (format === 'pdf') return { kind: 'unsupported' };
		// A format the user switched off is left to the host, as one without an engine is.
		if (format && !this.plugin.isFormatEnabled(format)) return { kind: 'unsupported' };
		return resolveEmbed(request, sourcePath, this.lookup());
	}

	private lookup(): LinkLookup {
		const { app } = this.plugin;
		return {
			byPath: (path) => (app.vault.getFileByPath(path) ? { path } : null),
			// The host's own resolution, seen from the note that contains the link.
			firstLinkDest: (link, sourcePath) => {
				const file = app.metadataCache.getFirstLinkpathDest(link, sourcePath);
				return file ? { path: file.path } : null;
			},
			filesNamed: (name) => this.filesNamed(name),
		};
	}

	/** Every vault file carrying this name, with or without its extension. */
	private filesNamed(name: string): string[] {
		if (!this.names) this.names = indexNames(this.plugin.app.vault.getFiles().map((file) => ({ path: file.path, name: file.name })));
		return filesNamed(this.names, name);
	}

	/** Reading mode, and the same path for an embed the host draws inside an editor widget. */
	private section = (el: HTMLElement, ctx: MarkdownPostProcessorContext): void => {
		const sourcePath = ctx.sourcePath;
		const surface = this.surfaceFor(el, ctx);
		const handle = takeSection(el, {
			sourcePath,
			resolve: (request) => this.resolve(request, sourcePath),
			section: (node) => ctx.getSectionInfo(node),
			pathOf: (link) => this.plugin.app.metadataCache.getFirstLinkpathDest(link, sourcePath)?.path ?? null,
			split: parseLinktext,
			create: ({ target, place, signal, doc }) =>
				this.manager.create({ target, place: place ?? undefined, doc, lifetime: signal }).el,
			surface,
			// The note stays as the host drew it; the reason is logged without any of the note's text.
			problem: (reason, line) => console.debug(`AnyView: embed not taken (${reason}), line ${line}`),
		});
		if (handle.embeds === 0) return;
		const child = new EmbedChild(el, () => () => {
			handle.dispose();
			this.sections.delete(handle);
		});
		this.sections.set(handle, child);
		ctx.addChild(child);
	};

	/** The `anyview` code block: one line with a vault path, shown through the same read-only container. */
	private block = async (source: string, el: HTMLElement, ctx: MarkdownPostProcessorContext): Promise<void> => {
		clear(el);
		const doc = el.ownerDocument;
		const say = (message: string): void => {
			element(doc, 'p', { cls: 'anyview-embed-note', text: message, parent: el });
		};
		const request = codeBlockRequest(source, parseLinktext);
		if (typeof request === 'string') {
			say(request);
			return;
		}
		const resolution = this.resolve(request, ctx.sourcePath);
		const outcome = codeBlockOutcome(resolution);
		if (outcome.kind === 'say') {
			say(outcome.message);
			return;
		}
		const section = ctx.getSectionInfo(el);
		const place = section
			? { surface: this.surfaceFor(el, ctx), source: ctx.sourcePath, fromLine: section.lineStart + 1, toLine: section.lineEnd + 1, column: 0 }
			: null;
		const lifetime = new AbortController();
		const container = this.manager.create({ target: outcome.target, place: place ?? undefined, doc, lifetime: lifetime.signal });
		container.setLabel(outcome.target.title);
		el.appendChild(container.el);
		const child = new EmbedChild(el, () => () => {
			lifetime.abort();
			container.el.remove();
		});
		ctx.addChild(child);
	};

	/** What shows the note: an editor's content when the node is inside one, otherwise the host's name for this rendering. */
	private surfaceFor(el: HTMLElement, ctx: MarkdownPostProcessorContext): object | string {
		for (const view of this.views) {
			if (view.contentDOM.contains(el)) return view.contentDOM;
		}
		return `reading:${ctx.docId}`;
	}

	private editorHost(): EmbedHost {
		return {
			resolve: (request, sourcePath) => this.resolve(request, sourcePath),
			mount: ({ host, target, place }) => {
				const lifetime = new AbortController();
				const container = this.manager.create({ target, place, doc: host.ownerDocument, lifetime: lifetime.signal });
				host.appendChild(container.el);
				return { el: container.el, end: () => lifetime.abort(), move: (place) => this.manager.move(container, place) };
			},
			// The host's card for a line that is one embed is taken the way a node of reading mode is, with the editor's content as the surface.
			take: ({ target, place, sourcePath, line, node, keep }) => {
				let again: EmbedMount | undefined;
				const handle = takeSection(node, {
					sourcePath,
					resolve: (request) => this.resolve(request, sourcePath),
					section: () => ({ text: line.text, lineStart: line.number - 1, lineEnd: line.number - 1 }),
					pathOf: (link) => this.plugin.app.metadataCache.getFirstLinkpathDest(link, sourcePath)?.path ?? null,
					split: parseLinktext,
					create: ({ target: wanted, place: at, signal, doc }) => {
						// What stood for the embed before is stood again as it was; the signal of this pass does not end it.
						if (keep) {
							again = keep;
							return keep.el;
						}
						return this.manager.create({ target: wanted, place: at ?? undefined, doc, lifetime: signal }).el;
					},
					surface: place.surface,
					problem: (reason, at) => console.debug(`AnyView: embed not taken in the editor's card (${reason}), line ${at}`),
				});
				if (handle.shown === 0) {
					handle.dispose();
					return null;
				}
				return {
					el: handle.container!,
					end: () => {
						again?.end();
						handle.dispose();
					},
				};
			},
			// An editor that is not a note has no file; it shows no embeds.
			sourcePath: (state) => state.field(editorInfoField, false)?.file?.path ?? '',
			livePreview: (state) => state.field(editorLivePreviewField, false) ?? false,
		};
	}

	/** Follows every embed's link again, as after a file appeared, was renamed or deleted. */
	private follow(): void {
		for (const view of this.views) view.dispatch({ effects: refreshEmbeds.of(null) });
		for (const handle of this.sections.keys()) handle.refresh();
	}

	dispose(): void {
		for (const [handle, child] of this.sections) {
			handle.dispose();
			child.unload();
		}
		this.sections.clear();
		this.views.clear();
		this.manager.dispose();
	}
}