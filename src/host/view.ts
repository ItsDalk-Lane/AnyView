import {
	EditableFileView,
	FuzzySuggestModal,
	Menu,
	Modal,
	Notice,
	TExternalFile,
	TFile,
	type App,
	type WorkspaceLeaf,
	type ViewStateResult,
} from 'obsidian';
import type AnyViewPlugin from '../main';
import { AppError, type Context, type Display, type EditSession, type Format, type Handler, type Mode, type Snapshot } from '../core/contracts';
import { element, documentOf, clear, setText } from '../core/dom';
import { acceptsExtension, detectFormat, extensionOf, formatLabel, isReadOnlyFormat } from '../core/formats';
import { candidateOf, closingNotice, compactRecovery, recoveryClass, recoveryNotice, settledBySave, sortRecovery, type RecoveryEntry, type RecoveryStatus } from '../core/draft';
import { DocumentSession, type SessionEvent, type WritableToken } from '../core/session';
import { sha256Hex } from '../core/bytes';
import { normalizeVaultPath } from '../core/vault';
import { Outcome, VaultPicker, type PickedFile, type Picker } from './picker';
import { VIEW_TYPE, ConfirmModal, EncodingModal, PromptModal, defaultCopyPath, openFileInAnyView } from './open';
import { noticeError } from './vault-adapter';
import { CHOOSABLE_ENCODINGS } from '../core/text';
import { decodeOrThrow } from '../formats/shared/decode';

const SAVE_DEBOUNCE_TEXT = 800;
/** The formats whose file is text, and so is read in an encoding the user may choose. */
const TEXT_LIKE: ReadonlySet<Format> = new Set<Format>(['text', 'csv', 'html']);
const READ_ONLY_NOTE = '只读：这个编码只能读取，不能写回。可“另存 UTF-8 副本”后编辑';

/**
 * A search-as-you-type list of the vault's files with one of the given extensions. It is one window of
 * the host: shown by `open`, and it ends with the file that was chosen or with nothing.
 */
class VaultFilePickModal extends FuzzySuggestModal<TFile> implements Picker<TFile> {
	readonly result: Promise<TFile | null>;
	private readonly extensions: string[];
	private readonly outcome = new Outcome<TFile>();

	constructor(app: App, extensions: string[], title: string) {
		super(app);
		this.extensions = extensions.map((extension) => extension.toLowerCase());
		this.setPlaceholder(title);
		// With nothing to choose from — the vault holds no such file, or nothing matches what was typed — the window says what can be chosen.
		this.emptyStateText = `没有匹配的文件；可选的是库里的 ${this.extensions.join('、')} 文件。`;
		this.result = this.outcome.promise;
	}

	override getItems(): TFile[] {
		return this.app.vault.getFiles().filter((file) => this.extensions.includes(file.extension.toLowerCase()));
	}

	override getItemText(file: TFile): string {
		return file.path;
	}

	override onChooseItem(file: TFile): void {
		this.outcome.chosen(file);
	}

	override onClose(): void {
		super.onClose();
		// The host closes the window before it tells the choice, so what was chosen is not known to be nothing yet.
		this.outcome.closed();
	}
}

export class AnyViewFileView extends EditableFileView {
	private readonly plugin: AnyViewPlugin;
	private epoch = 0;
	private root!: HTMLElement;
	private toolbar!: HTMLElement;
	private titleEl!: HTMLElement;
	private statusEl!: HTMLElement;
	private contentHost!: HTMLElement;
	private editHost!: HTMLElement;
	private previewHost!: HTMLElement;
	private actions!: HTMLElement;
	private modeButton!: HTMLButtonElement;
	private undoButton!: HTMLButtonElement;
	private redoButton!: HTMLButtonElement;
	private saveButton!: HTMLButtonElement;
	private moreButton!: HTMLButtonElement;
	private abort: AbortController | null = null;
	private uiAbort: AbortController | null = null;
	private draftBytes: Uint8Array | null = null;
	private session: DocumentSession | null = null;
	private editor: EditSession | null = null;
	private display: Display | null = null;
	private handler: Handler | null = null;
	private snapshot: Snapshot | null = null;
	private fileId: string | null = null;
	private token: WritableToken | null = null;
	private viewMode: Mode = 'edit';
	/** True while this tab shows a read-only Office file: no session, no saving, no recovery. */
	private readOnlyFormat = false;
	private page: number | undefined;
	/** The encoding the user chose for this file, when they chose one; kept with the tab, as the page is. */
	private encoding: string | null = null;
	private pendingMode: Mode | null = null;
	private unsubscribe: (() => void) | null = null;
	private dirty = false;
	private conflict = false;
	private closed = false;
	private lastExternalHash = '';
	private recoveryBanner: HTMLElement | null = null;
	private statusTimer: number | null = null;
	/** The window that asks for a file of the vault, while one is open. */
	private readonly picker: VaultPicker<TFile>;

	constructor(leaf: WorkspaceLeaf, plugin: AnyViewPlugin, mode: Mode = 'edit') {
		super(leaf);
		this.plugin = plugin;
		this.viewMode = mode;
		this.picker = new VaultPicker(
			async (file) => ({ path: file.path, bytes: new Uint8Array(await this.app.vault.readBinary(file)) }),
			(message) => new Notice(`AnyView：读取所选的文件失败。${message}`, 6000),
		);
	}

	override getViewType(): string {
		return VIEW_TYPE;
	}

	override getDisplayText(): string {
		return this.file?.name ?? 'AnyView';
	}

	override canAcceptExtension(extension: string): boolean {
		// A file opened onto this tab: never a PDF, which the host's own reader keeps unless the plugin is asked for by name.
		return acceptsExtension(extension, this.plugin.enabledFormats());
	}

	override async onOpen(): Promise<void> {
		await super.onOpen();
		this.closed = false;
		const doc = documentOf(this.contentEl);
		this.contentEl.empty();
		this.root = element(doc, 'div', { cls: 'anyview-view', parent: this.contentEl });
		this.toolbar = element(doc, 'div', { cls: 'anyview-toolbar', parent: this.root });
		this.titleEl = element(doc, 'div', { cls: 'anyview-title', parent: this.toolbar });
		setText(this.titleEl, 'AnyView');
		const statusWrap = element(doc, 'div', { cls: 'anyview-status-wrap', parent: this.toolbar });
		this.statusEl = element(doc, 'div', { cls: 'anyview-status-text', parent: statusWrap });
		this.statusEl.setAttribute('aria-live', 'polite');
		this.actions = element(doc, 'div', { cls: 'anyview-actions', parent: this.toolbar });

		this.modeButton = element(doc, 'button', {
			text: '预览',
			cls: 'anyview-button anyview-primary-action',
			parent: this.actions,
		});
		this.modeButton.addEventListener('click', () => {
			void this.toggleMode();
		}, { signal: this.registerAbort() });

		this.undoButton = element(doc, 'button', {
			text: '撤销',
			cls: 'anyview-button anyview-secondary-action',
			parent: this.actions,
		});
		this.undoButton.addEventListener('click', () => {
			void this.runHistory('undo');
		}, { signal: this.registerAbort() });
		this.redoButton = element(doc, 'button', {
			text: '重做',
			cls: 'anyview-button anyview-secondary-action',
			parent: this.actions,
		});
		this.redoButton.addEventListener('click', () => {
			void this.runHistory('redo');
		}, { signal: this.registerAbort() });

		this.saveButton = element(doc, 'button', {
			text: '保存',
			cls: 'anyview-button mod-cta',
			parent: this.actions,
		});
		this.saveButton.addEventListener('click', () => {
			void this.saveNow();
		}, { signal: this.registerAbort() });

		this.moreButton = element(doc, 'button', {
			text: '更多',
			cls: 'anyview-button anyview-secondary-action',
			parent: this.actions,
		});
		this.moreButton.addEventListener('click', (event) => this.showMenu(event), { signal: this.registerAbort() });

		this.contentHost = element(doc, 'div', { cls: 'anyview-content', parent: this.root });

		this.updateToolbarForState();
		this.setStatus('未打开文件', 'muted');
		this.registerDomEvent(window, 'resize', () => this.resize());
		this.registerDomEvent(window, 'pagehide', () => {
			if (this.session?.dirty()) void this.plugin.coordinator.checkpoint(this.session);
		});
		this.registerDomEvent(doc, 'visibilitychange', () => {
			if (doc.visibilityState === 'hidden' && this.session?.dirty()) {
				void this.plugin.coordinator.checkpoint(this.session);
			}
		});
	}

	private registerAbort(): AbortSignal {
		this.uiAbort ??= new AbortController();
		return this.uiAbort.signal;
	}

	private ensureAbort(): AbortSignal {
		if (this.abort) this.abort.abort();
		this.abort = new AbortController();
		return this.abort.signal;
	}

	override async setState(state: Record<string, unknown>, result: ViewStateResult): Promise<void> {
		const candidate = state.mode;
		if (candidate === 'edit' || candidate === 'preview') this.pendingMode = candidate;
		if (typeof state.page === 'number' && Number.isFinite(state.page)) this.page = state.page;
		if (typeof state.encoding === 'string') this.encoding = state.encoding || null;
		await super.setState(state, result);
		if (this.pendingMode) {
			this.viewMode = this.pendingMode;
			this.pendingMode = null;
			if (this.snapshot) await this.mountCurrentSnapshot();
		}
	}

	override getState(): Record<string, unknown> {
		return {
			...super.getState(),
			mode: this.viewMode,
			page: this.page,
			encoding: this.encoding,
		};
	}

	override async onLoadFile(file: TFile): Promise<void> {
		const run = ++this.epoch;
		this.closed = false;
		await super.onLoadFile(file);
		this.teardownSession();
		this.readOnlyFormat = false;
		this.conflict = false;
		this.dirty = false;
		this.recoveryBanner?.remove();
		this.recoveryBanner = null;
		this.file = file;
		this.fileId = this.plugin.identity.of(file);
		this.lastExternalHash = '';
		setText(this.titleEl, file.name);
		this.statusEl.removeAttribute('data-tone');
		this.updateToolbarForState();

		if (
			!(file instanceof TFile) ||
			file instanceof TExternalFile ||
			this.app.vault.getFileByPath(file.path) !== file
		) {
			this.showError('仅支持当前库内的文件');
			return;
		}
		const format = detectFormat(file.path);
		if (!format || !this.plugin.isFormatEnabled(format)) {
			this.showError(`未启用或不支持的格式：${extensionOf(file.path) || '无扩展名'}`);
			return;
		}
		this.readOnlyFormat = isReadOnlyFormat(format);
		if (this.readOnlyFormat) this.viewMode = 'preview';
		this.updateToolbarForState();
		this.setStatus('正在读取…', 'busy');
		let bytes: Uint8Array;
		try {
			bytes = new Uint8Array(await this.app.vault.readBinary(file));
		} catch (error) {
			if (run !== this.epoch) return;
			this.showError(`读取失败：${error instanceof Error ? error.message : String(error)}`);
			return;
		}
		if (run !== this.epoch || this.file !== file) return;
		const hash = sha256Hex(bytes);
		this.snapshot = {
			id: `${this.fileId}:${hash.slice(0, 12)}`,
			path: file.path,
			format,
			bytes,
			hash,
		};
		this.lastExternalHash = hash;
		let handler: Handler;
		try {
			handler = this.plugin.handlerFor(format);
		} catch (error) {
			this.showError(error instanceof Error ? error.message : '该格式的引擎不可用');
			return;
		}
		this.handler = handler;
		if (this.pendingMode) {
			this.viewMode = this.pendingMode;
			this.pendingMode = null;
		}
		await this.mountCurrentSnapshot();
		if (run !== this.epoch) return;
		void this.showRecoveryBanner();
	}

	private async mountCurrentSnapshot(): Promise<void> {
		if (!this.snapshot || !this.handler || !this.file) return;
		const signal = this.ensureAbort();
		this.clearMount();
		clear(this.contentHost);
		this.editHost = element(documentOf(this.contentHost), 'div', {
			cls: 'anyview-edit-host',
			parent: this.contentHost,
		});
		this.previewHost = element(documentOf(this.contentHost), 'div', {
			cls: 'anyview-preview-host anyview-hidden',
			parent: this.contentHost,
		});
		const snapshot = this.snapshot;
		try {
			if (this.readOnlyFormat) {
				this.viewMode = 'preview';
				await this.mountPreview(snapshot, signal);
			} else if (this.viewMode === 'preview') {
				await this.mountPreview(snapshot, signal);
			} else {
				await this.mountEditor(snapshot, signal);
			}
		} catch (error) {
			if (!this.readOnlyFormat && error instanceof AppError && error.code === 'resource-limit') {
				this.setStatus(error.message, 'warning');
				this.viewMode = 'preview';
				await this.mountPreview(snapshot, signal);
				return;
			}
			noticeError(error);
			this.showError(error instanceof Error ? error.message : String(error));
			return;
		}
		if (this.readOnlyFormat) {
			this.editHost.classList.add('anyview-hidden');
			this.previewHost.classList.remove('anyview-hidden');
			this.setStatus('只读预览', 'muted');
		} else if (this.viewMode === 'edit') {
			this.editHost.classList.remove('anyview-hidden');
			this.previewHost.classList.add('anyview-hidden');
			this.updateStatusFromSession();
			void this.followEditorReady();
		} else {
			this.editHost.classList.add('anyview-hidden');
			this.previewHost.classList.remove('anyview-hidden');
		}
		this.updateToolbarForState();
	}

	private async mountEditor(snapshot: Snapshot, signal: AbortSignal, base: Snapshot = snapshot): Promise<void> {
		if (!this.handler || !this.file || !this.fileId) return;
		if (!this.session) {
			this.token = this.plugin.registry.acquire(this.fileId, this.file.path);
			if (!this.token) {
				this.viewMode = 'preview';
				this.setStatus('该文件已在另一个标签中编辑，当前标签为只读预览', 'warning');
				await this.mountPreview(snapshot, signal);
				return;
			}
		}
		const editor = await this.handler.edit(snapshot, this.editorContext(signal), () => {
			if (this.closed) return;
			if (this.session) {
				this.dirty = true;
				this.session.markChanged();
				this.updateStatusFromSession();
			}
		});
		if (signal.aborted) {
			editor.dispose();
			return;
		}
		this.editor = editor;
		if (!this.session) {
			const fileId = this.fileId;
			const path = this.file.path;
			const session = new DocumentSession({
				id: `${fileId}:${Math.random().toString(36).slice(2)}`,
				fileId,
				path,
				format: snapshot.format,
				// What is on the disk, which for a restored draft is what the draft was made from.
				base,
				handler: this.handler,
				vault: this.plugin.portFor(this.file),
				registry: this.plugin.registry,
				token: this.token,
				onChanged: () => {
					if (this.session) {
						this.plugin.coordinator.changed(this.session, {
							autoSave: this.plugin.settings.autoSave,
						});
					}
				},
			});
			session.setEditor(editor);
			this.session = session;
			this.unsubscribe = session.subscribe((event) => this.handleSessionEvent(event));
		} else {
			this.session.setEditor(editor);
		}
		if ('setSaveRequested' in editor && typeof editor.setSaveRequested === 'function') {
			(editor as EditSession & { setSaveRequested(fn: () => void): void }).setSaveRequested(() => {
				void this.saveNow();
			});
		}
		// The editor's own way to a copy, where it has one, asks for it as the tab's “保存” does.
		if ('setCopyRequested' in editor && typeof (editor as EditSession & { setCopyRequested?: unknown }).setCopyRequested === 'function') {
			(editor as EditSession & { setCopyRequested(fn: () => void): void }).setCopyRequested(() => this.promptSaveAs());
		}
		await this.reportMissingRecovery();
	}

	private async mountPreview(snapshot: Snapshot, signal: AbortSignal): Promise<void> {
		if (!this.handler) return;
		const ctx = {
			host: this.previewHost,
			signal,
			warn: (message: string) => this.setStatus(message, 'warning'),
			resourceHost: this.plugin.resourceHost(),
			pickFile: (options: { extensions: string[]; title: string }) => this.pickVaultFile(options),
			createFile: async (path: string, bytes: Uint8Array) => {
				const file = await this.plugin.createVaultFile(path, bytes);
				return file.path;
			},
			encoding: this.encoding ?? undefined,
		};
		const display = await this.handler.preview(snapshot, ctx, 'preview');
		if (signal.aborted) {
			display.dispose();
			return;
		}
		this.display = display;
	}

	private clearMount(): void {
		this.editor?.dispose();
		this.editor = null;
		this.display?.dispose();
		this.display = null;
	}

	/** Lets the user pick an existing vault file of one of the given extensions; null when nothing was chosen or it could not be read. */
	private async pickVaultFile(options: { extensions: string[]; title: string }): Promise<PickedFile | null> {
		return this.picker.pick(() => {
			const modal = new VaultFilePickModal(this.app, options.extensions, options.title);
			// The plugin going away ends the window, which comes back as nothing chosen.
			this.plugin.register(() => modal.close());
			return modal;
		});
	}

	private teardownSession(): void {
		// A window asking for a file belongs to what this view was showing: it ends with the session.
		this.picker.close();
		this.unsubscribe?.();
		this.unsubscribe = null;
		this.clearMount();
		if (this.session) {
			this.plugin.coordinator.disposeSession(this.session);
			this.session.close();
			this.session = null;
		}
		this.handler = null;
		this.snapshot = null;
		this.fileId = null;
		this.token = null;
		this.abort?.abort();
		this.abort = null;
	}

	private updateToolbarForState(): void {
		if (!this.modeButton) return;
		if (this.readOnlyFormat) {
			// Read-only previews have no mode switch, undo, redo or save controls in the toolbar at all.
			for (const button of [this.modeButton, this.undoButton, this.redoButton, this.saveButton]) {
				button.disabled = true;
				button.remove();
			}
			return;
		}
		for (const button of [this.modeButton, this.undoButton, this.redoButton, this.saveButton]) {
			if (button.parentElement !== this.actions) this.actions.insertBefore(button, this.moreButton);
		}
		const editing = this.viewMode === 'edit';
		// What cannot be written back to its file has no step to take back and nothing to save there: its one way is the copy.
		const copyOnly = this.editor?.copyOnly?.() === true;
		const editable = editing && !!this.session?.writable() && !copyOnly;
		this.modeButton.classList.remove('anyview-hidden');
		this.modeButton.disabled = this.closed;
		setText(this.modeButton, editing ? '预览' : '编辑');
		this.undoButton.classList.toggle('anyview-hidden', !editable);
		this.redoButton.classList.toggle('anyview-hidden', !editable);
		this.saveButton.classList.toggle('anyview-hidden', !this.session?.writable());
		setText(this.saveButton, copyOnly ? '另存 UTF-8 副本' : '保存');
		this.modeButton.disabled = this.closed;
		this.undoButton.disabled = false;
		this.redoButton.disabled = false;
		this.saveButton.disabled = !this.session?.writable() || this.closed;
	}

	private setStatus(text: string, tone: 'muted' | 'busy' | 'warning' | 'error' | 'success' = 'muted'): void {
		if (!this.statusEl) return;
		setText(this.statusEl, text);
		if (tone === 'muted') this.statusEl.removeAttribute('data-tone');
		else this.statusEl.setAttribute('data-tone', tone);
		if (this.statusTimer) window.clearTimeout(this.statusTimer);
		if (tone === 'success' || tone === 'busy') {
			this.statusTimer = window.setTimeout(() => {
				if (this.statusEl) this.statusEl.removeAttribute('data-tone');
			}, 4000);
		}
	}

	/**
	 * An editor whose engine is still coming up, or failed to, says so where "saved" would stand: a document
	 * that is not on screen is not a document that was saved. Once it is up, the session's own state is shown.
	 */
	private async followEditorReady(): Promise<void> {
		const editor = this.editor;
		if (!editor?.whenReady || !editor.problem) return;
		if (!this.session?.dirty()) this.setStatus('正在装载文档引擎…', 'busy');
		try {
			await editor.whenReady();
		} catch {
			// What went wrong is read from the editor below.
		}
		if (this.editor !== editor || this.closed) return;
		const problem = editor.problem();
		if (problem) this.setStatus(problem, 'error');
		// A warning said while the engine was coming up — a signed file, one under permissions — is not spoken over.
		else if (!['warning', 'error'].includes(this.statusEl?.getAttribute('data-tone') ?? '')) this.updateStatusFromSession();
	}

	private updateStatusFromSession(): void {
		if (this.readOnlyFormat) {
			this.setStatus('只读预览', 'muted');
			return;
		}
		if (this.conflict) {
			this.setStatus('版本冲突：原件已被其他程序修改，本地改动仍保留', 'error');
			return;
		}
		if (!this.session) {
			this.setStatus('只读预览', 'muted');
			return;
		}
		if (this.editor?.copyOnly?.()) {
			this.setStatus(READ_ONLY_NOTE, 'muted');
			return;
		}
		if (this.session.dirty()) this.setStatus('有未保存的改动', 'warning');
		else this.setStatus('已保存', 'success');
	}

	private handleSessionEvent(event: SessionEvent): void {
		switch (event.kind) {
			case 'changed':
				this.dirty = true;
				this.updateStatusFromSession();
				break;
			case 'saving':
				this.setStatus('正在保存…', 'busy');
				break;
			case 'saved':
				this.dirty = this.session?.dirty() ?? false;
				this.conflict = false;
				// Let the vault modify event settle before comparing hashes.
				window.setTimeout(() => {
					this.lastExternalHash = event.hash;
				}, 100);
				if (this.session?.dirty()) this.setStatus('尚有未保存的改动', 'warning');
				else this.setStatus('已保存', 'success');
			this.plugin.broadcastSaved(this.file?.path ?? '', event.hash);
			// What was written is no longer a draft waiting for the user.
			void this.settleRecovery(event.hash);
			break;
		case 'conflict':
			// Said once for one conflict, whichever of the session's guards found the file moved first.
			if (!this.conflict) new Notice('AnyView：原件已被外部修改，本地改动没有写入。可从“更多”另存。', 8000);
			this.conflict = true;
			this.setStatus(`版本冲突：${event.reason}`, 'error');
			// What a record may do to its file has changed with the file: the banner says what is true now.
			void this.showRecoveryBanner();
			break;
			case 'copy-only':
				this.setStatus(`仅可另存：${event.reasons.join('；')}`, 'warning');
				break;
			case 'error':
				this.setStatus(`${event.error.message}`, 'error');
				break;
			case 'recovery':
				this.setStatus(`已保存恢复稿：${event.reasons.join('；')}`, 'warning');
				break;
		}
		this.updateToolbarForState();
	}

	private async saveNow(): Promise<void> {
		if (!this.session) return;
		if (!this.session.writable()) {
			new Notice('当前标签不是文件的可写入者');
			return;
		}
		// Nothing can be written back to a file in an encoding that can only be read: what is asked for is the copy, and it is asked for as that.
		if (this.editor?.copyOnly?.()) {
			this.promptSaveAs();
			return;
		}
		try {
			await this.plugin.coordinator.save(this.session, {
				immediate: true,
				waitRevision: this.session.revision(),
				reason: 'manual',
			});
		} catch (error) {
			noticeError(error);
		}
	}

	private async runHistory(direction: 'undo' | 'redo'): Promise<void> {
		if (!this.editor) return;
		try {
			if (direction === 'undo') await this.editor.undo();
			else await this.editor.redo();
			this.updateStatusFromSession();
		} catch (error) {
			noticeError(error);
		}
	}

	private async toggleMode(): Promise<void> {
		if (!this.handler || !this.snapshot || this.readOnlyFormat) return;
			if (this.viewMode === 'edit') {
				// Leaving the editing is asked for: what was being typed belongs in what is shown.
				if (this.session?.dirty()) await this.session.flushInput(true);
			const candidate = await this.editor?.serialize().catch(() => null);
			const bytes = candidate?.bytes ?? this.snapshot.bytes;
			this.draftBytes = bytes;
			const draft: Snapshot = {
				...this.snapshot,
				id: `${this.snapshot.id}:draft`,
				bytes,
				hash: sha256Hex(bytes),
			};
			this.viewMode = 'preview';
			this.display?.dispose();
			this.display = null;
			this.previewHost.remove();
			const doc = documentOf(this.contentHost);
			this.previewHost = element(doc, 'div', {
				cls: 'anyview-preview-host', parent: this.contentHost,
			});
			// The editor stays mounted and hidden so undo history survives.
			this.editHost.classList.add('anyview-hidden');
			try {
				await this.mountPreview(draft, this.ensureAbort());
			} catch (error) {
				noticeError(error);
			}
		} else {
			this.viewMode = 'edit';
			this.display?.dispose();
			this.display = null;
			this.previewHost.remove();
			if (this.editor) {
				this.editHost.classList.remove('anyview-hidden');
			} else {
				if (this.draftBytes) {
					this.snapshot = { ...this.snapshot, bytes: this.draftBytes, hash: sha256Hex(this.draftBytes) };
					this.draftBytes = null;
				}
				await this.mountCurrentSnapshot();
			}
			this.updateStatusFromSession();
		}
		this.updateToolbarForState();
	}

	private showMenu(event: MouseEvent | KeyboardEvent): void {
		const menu = new Menu();
		if (!this.readOnlyFormat) {
			menu.addItem((item) => item.setTitle(this.editor?.copyOnly?.() ? '另存为 UTF-8 副本…' : '另存为…').setIcon('save').onClick(() => this.promptSaveAs()));
			menu.addItem((item) => item.setTitle('恢复记录…').setIcon('history').onClick(() => void this.openRecovery()));
		}
		menu.addItem((item) => item.setTitle('重新加载').setIcon('refresh-cw').onClick(() => this.promptReload()));
		menu.addItem((item) => item.setTitle('兼容性说明').setIcon('info').onClick(() => this.showCompatibility()));
		// A file that is text may show as it should not when its encoding was made out wrongly: the user says which one it is in.
		if (!this.readOnlyFormat && this.snapshot && TEXT_LIKE.has(this.snapshot.format)) {
			menu.addItem((item) => item.setTitle('编码…').setIcon('file-code').onClick(() => this.chooseEncoding()));
		}
		menu.addSeparator();
		menu.addItem((item) => item.setTitle('关闭标签').setIcon('x').onClick(() => {
			void this.leaf.detach();
		}));
		const mouse = 'clientX' in event ? event : undefined;
		if (mouse) menu.showAtMouseEvent(mouse);
		else menu.showAtPosition({ x: 20, y: 20 });
	}

	private promptSaveAs(): void {
		if (!this.session || !this.file) {
			new Notice('当前没有可另存的编辑会话');
			return;
		}
		// A file in an encoding that can only be read is not copied as it is: the copy is UTF-8, said so before it is made.
		const asUtf8 = this.editor?.copyOnly?.() === true;
		const initial = defaultCopyPath(this.file.path, asUtf8 ? 'UTF-8' : '副本');
		new PromptModal(
			this.app,
			asUtf8 ? '另存为 UTF-8 副本' : '另存为',
			asUtf8
				? '这个文件的编码只能读取，不能写回。新文件以 UTF-8 保存，文字、标点与换行与原件相同，之后可以编辑；原件不会被修改。路径不能包含绝对路径、.. 或隐藏目录。'
				: '创建一个新文件，原件不会被修改。路径不能包含绝对路径、.. 或隐藏目录。',
			initial,
			(value) => {
				void (async () => {
					try {
						const path = normalizeVaultPath(value);
						if (this.app.vault.getAbstractFileByPath(path)) {
							new Notice('目标文件已存在，请换一个名称', 6000);
							return;
						}
						await this.session?.flushInput();
						const result = await this.plugin.coordinator.saveAs(this.session!, path);
						new Notice(asUtf8 ? `已另存为 UTF-8 副本 ${result.path}` : `已另存为 ${result.path}`, 5000);
						const copy = this.app.vault.getFileByPath(result.path);
						if (copy) await openFileInAnyView(this.app, copy, { mode: this.viewMode });
					} catch (error) {
						noticeError(error);
					}
				})();
			},
			(value) => {
				try {
					normalizeVaultPath(value);
					return null;
				} catch (error) {
					return error instanceof Error ? error.message : '路径无效';
				}
			},
		).open();
	}

	private promptReload(): void {
		if (!this.file) return;
		if (this.session?.dirty()) {
			new ConfirmModal(
				this.app,
				'重新加载',
				'当前有未保存的改动。重新加载会丢弃编辑器中的改动（恢复稿仍会保留）。',
				'丢弃改动并重新加载',
				() => void this.reloadFromDisk(),
			).open();
			return;
		}
		void this.reloadFromDisk();
	}

	/** Asks which encoding the file is read with, and reads it again with the one chosen; one it cannot be read with is refused, and the one in use stays. */
	private chooseEncoding(): void {
		if (!this.snapshot) return;
		new EncodingModal(this.app, CHOOSABLE_ENCODINGS, this.encoding ?? '', (encoding) => {
			void this.applyEncoding(encoding);
		}).open();
	}

	private async applyEncoding(encoding: string): Promise<void> {
		if (!this.snapshot || !this.file) return;
		if (encoding !== (this.encoding ?? '')) {
			// Said before anything is read again: an encoding the file cannot be read with leaves the tab as it is.
			try {
				decodeOrThrow(this.snapshot.bytes, encoding || undefined);
			} catch (error) {
				new Notice(`按${encoding ? ` ${CHOOSABLE_ENCODINGS.find(([one]) => one === encoding)?.[1] ?? encoding} ` : '自动检测'}无法读取这个文件：${error instanceof Error ? error.message : String(error)}`, 8000);
				return;
			}
		}
		const read = () => {
			this.encoding = encoding || null;
			void this.reloadFromDisk();
		};
		if (this.session?.dirty()) {
			// What is in the editor and not on the disk is kept as a draft before it makes way.
			new ConfirmModal(
				this.app,
				'更换编码',
				'当前有未保存的改动。更换编码会按新编码重新读取文件；编辑器中的改动会先存为恢复稿，可在“恢复记录”里找回。',
				'存为恢复稿并更换编码',
				() => void (async () => {
					await this.plugin.coordinator.checkpoint(this.session!).catch(() => undefined);
					read();
				})(),
			).open();
			return;
		}
		read();
	}

	private async reloadFromDisk(): Promise<void> {
		if (!this.file) return;
		const run = ++this.epoch;
		try {
			const bytes = new Uint8Array(await this.app.vault.readBinary(this.file));
			if (run !== this.epoch || !this.file) return;
			const hash = sha256Hex(bytes);
			// The identity the application gave the file: said again after the session's going took it, as the tab is the file's still —
			// without it nothing was mounted, and the tab was left as an empty preview.
			const fileId = this.plugin.identity.of(this.file);
			this.teardownSession();
			this.fileId = fileId;
			this.snapshot = {
				id: `${fileId}:${hash.slice(0, 12)}`,
				path: this.file.path,
				format: detectFormat(this.file.path) ?? 'text',
				bytes,
				hash,
			};
			this.lastExternalHash = hash;
			this.conflict = false;
			this.dirty = false;
			this.handler = this.plugin.handlerFor(this.snapshot.format);
			await this.mountCurrentSnapshot();
			await this.showRecoveryBanner();
		} catch (error) {
			noticeError(error);
		}
	}

	private showCompatibility(): void {
		if (!this.snapshot) return;
		new CompatibilityModal(this.app, this.snapshot.format, this.session?.writable() ?? false).open();
	}

	/**
	 * The records of this file as they are to be shown: those kept twice, as one draft was before an engine's
	 * stamps were known to be no edit, are kept once first.
	 */
	private async recoveryList(): Promise<RecoveryEntry[]> {
		if (!this.file) return [];
		const entries = await this.plugin.coordinator.recoveryEntries(this.file.path);
		const store = this.plugin.recoveryStore;
		const same = this.handler?.sameDraft?.bind(this.handler);
		if (!store || !same || entries.filter((entry) => entry.status !== 'saved').length < 2) return entries;
		const { keep, drop } = await compactRecovery(entries, (a, b) => same(a.bytes, b.bytes)).catch(() => ({ keep: entries, drop: [] }));
		for (const entry of keep) {
			if (entries.find((one) => one.id === entry.id)?.status !== entry.status) await store.mark(entry.id, entry.status).catch(() => undefined);
		}
		for (const entry of drop) await store.remove(entry.id).catch(() => undefined);
		return drop.length === 0 ? entries : entries.filter((entry) => !drop.some((one) => one.id === entry.id)).map((entry) => keep.find((one) => one.id === entry.id) ?? entry);
	}

	private async openRecovery(): Promise<void> {
		if (!this.file) return;
		const entries = await this.recoveryList();
		if (entries.length === 0) {
			new Notice('这个文件没有本地恢复记录');
			return;
		}
		new RecoveryModal(this.app, entries, await this.diskHash(), {
			restore: (entry) => void this.restoreEntry(entry),
			saveAs: (entry, path) => this.saveEntryAs(entry, path),
			discard: async (entry) => {
				await this.plugin.recoveryStore?.remove(entry.id);
				new Notice('已删除这条恢复记录');
				await this.showRecoveryBanner();
			},
		}).open();
	}

	/** The editor's context: what it is shown in, and what the host can do for it. The same for an opened file and for a restored draft. */
	private editorContext(signal: AbortSignal): Context {
		return {
			host: this.editHost,
			signal,
			warn: (message: string) => this.setStatus(message, 'warning'),
			resourceHost: this.plugin.resourceHost(),
			pickFile: (options: { extensions: string[]; title: string }) => this.pickVaultFile(options),
			createFile: async (path: string, bytes: Uint8Array) => {
				const file = await this.plugin.createVaultFile(path, bytes);
				return file.path;
			},
			encoding: this.encoding ?? undefined,
		};
	}

	private async restoreEntry(entry: RecoveryEntry): Promise<void> {
		if (!this.file || !this.fileId || !this.handler) return;
		const disk = new Uint8Array(await this.app.vault.readBinary(this.file));
		const diskHash = sha256Hex(disk);
		if (diskHash === entry.candidateHash) {
			new Notice('磁盘已经等于这份恢复稿，无需恢复');
			return;
		}
		if (diskHash !== entry.baseHash) {
			new Notice('磁盘内容已与恢复稿的基线不同，禁止直接恢复。请改用另存。', 8000);
			return;
		}
		// What is in the editor now and not on the disk is kept as a draft of its own before it makes way.
		if (this.session?.dirty()) await this.plugin.coordinator.checkpoint(this.session).catch(() => undefined);
		this.viewMode = 'edit';
		const base: Snapshot = {
			id: `${this.fileId}:base`,
			path: this.file.path,
			format: entry.format,
			bytes: entry.baseBytes ?? disk,
			hash: entry.baseHash,
		};
		const restored: Snapshot = {
			id: `${this.fileId}:recovery`,
			path: this.file.path,
			format: entry.format,
			bytes: entry.bytes,
			hash: entry.candidateHash,
		};
		this.clearMount();
		clear(this.contentHost);
		const doc = documentOf(this.contentHost);
		this.editHost = element(doc, 'div', { cls: 'anyview-edit-host', parent: this.contentHost });
		this.previewHost = element(doc, 'div', { cls: 'anyview-preview-host anyview-hidden', parent: this.contentHost });
		// The same editor a file is opened in, on the draft, over the file's own base: the same controls, the same
		// way of picking a picture, the same author.
		try {
			await this.mountEditor(restored, this.ensureAbort(), base);
		} catch (error) {
			noticeError(error);
			return;
		}
		if (!this.session || !this.editor) {
			new Notice('另一个标签正在编辑此文件，这份恢复稿只能另存');
			return;
		}
		this.editHost.classList.remove('anyview-hidden');
		this.previewHost.classList.add('anyview-hidden');
		// The draft is the session's one change since what is on the disk; a save asked for now writes it, and ends.
		this.session.restoreEditor(this.editor);
		// What is saved of the session — the draft or what is typed after it — makes the record history.
		this.plugin.coordinator.restoredFrom(this.session, entry.id);
		this.dirty = true;
		this.updateToolbarForState();
		this.setStatus('已恢复到编辑器，保存后才会更新原件', 'warning');
	}

	private async saveEntryAs(entry: RecoveryEntry, path: string): Promise<void> {
		try {
			const normalized = normalizeVaultPath(path);
			if (this.app.vault.getAbstractFileByPath(normalized)) {
				new Notice('目标文件已存在，请换一个名称');
				return;
			}
			if (!this.handler || !this.snapshot) return;
			const base: Snapshot = {
				id: this.snapshot.id,
				path: this.snapshot.path,
				format: entry.format,
				bytes: entry.baseBytes ?? this.snapshot.bytes,
				hash: entry.baseHash,
			};
			// The draft is verified as the export it was: with what its editor said of its changes at the time.
			const verdict = await this.handler.verify(base, candidateOf(entry));
			if (verdict.kind === 'invalid') {
				new Notice(`恢复稿无法复读：${verdict.reasons.join('；')}`, 8000);
				return;
			}
			await this.plugin.createVaultFile(normalized, entry.bytes);
			const created = this.app.vault.getFileByPath(normalized);
			if (created) await openFileInAnyView(this.app, created, { mode: 'edit' });
		} catch (error) {
			noticeError(error);
		}
	}

	/** What is on the disk now, read for it; the session's own base when the file cannot be read. */
	private async diskHash(): Promise<string> {
		if (this.file) {
			try {
				return sha256Hex(new Uint8Array(await this.app.vault.readBinary(this.file)));
			} catch {
				// A delete event handles the missing-file case.
			}
		}
		return this.session?.base.hash ?? this.snapshot?.hash ?? '';
	}

	private async showRecoveryBanner(): Promise<void> {
		this.recoveryBanner?.remove();
		this.recoveryBanner = null;
		if (!this.file || !this.root) return;
		let entries: RecoveryEntry[] = [];
		let diskHash: string;
		try {
			[entries, diskHash] = [await this.recoveryList(), await this.diskHash()];
		} catch {
			return;
		}
		// Only what waits for the user is announced. What was saved is history, and is found under “恢复记录…”.
		const said = recoveryNotice(sortRecovery(entries, diskHash).attention, diskHash);
		if (!said) return;
		const doc = documentOf(this.root);
		const banner = element(doc, 'div', { cls: 'anyview-banner', parent: this.root });
		element(doc, 'span', {
			text: said,
			parent: banner,
		});
		const open = element(doc, 'button', {
			text: '查看', cls: 'anyview-button', parent: banner,
		});
		open.addEventListener('click', () => void this.openRecovery(), { signal: this.registerAbort() });
		this.recoveryBanner = banner;
	}

	/**
	 * Marks as saved the records of this file whose content is what was written, so that nothing is asked of the
	 * user about them; a conflict record is left as it is, for what it says of the disk at the time. The draft
	 * the editor was restored from is settled by the coordinator with its save.
	 */
	private async settleRecovery(hash: string): Promise<void> {
		if (!this.file) return;
		const entries = await this.plugin.coordinator.recoveryEntries(this.file.path).catch(() => []);
		for (const entry of settledBySave(entries, hash, null)) {
			await this.plugin.recoveryStore?.mark(entry.id, 'saved').catch(() => undefined);
		}
		if (this.recoveryBanner) void this.showRecoveryBanner();
	}

	/** A file opened again: a record whose content is already the file's was written, and is history from now on. */
	private async reportMissingRecovery(): Promise<void> {
		if (!this.fileId || !this.snapshot) return;
		await this.settleRecovery(this.snapshot.hash);
	}

	private showError(message: string): void {
		if (!this.contentHost) return;
		this.clearMount();
		clear(this.contentHost);
		const doc = documentOf(this.contentHost);
		const box = element(doc, 'div', { cls: 'anyview-error', parent: this.contentHost });
		element(doc, 'p', { text: message, parent: box });
		const retry = element(doc, 'button', {
			text: '重试', cls: 'anyview-button', parent: box,
		});
		retry.addEventListener('click', () => {
			if (this.file) void this.reloadFromDisk();
		}, { signal: this.registerAbort() });
		this.setStatus(message, 'error');
	}

	/** Called by the plugin for vault events that target this file identity. */
	handleVaultModify(file: TFile): void {
		if (!this.file || this.file !== file || this.closed) return;
		void this.checkExternalChange(file);
	}

	private async checkExternalChange(file: TFile): Promise<void> {
		try {
			if (this.session && this.plugin.coordinator.isSaving(this.session)) {
				// Own write echo; the saved event updates the baseline.
				return;
			}
			const bytes = new Uint8Array(await this.app.vault.readBinary(file));
			const hash = sha256Hex(bytes);
			if (hash === this.lastExternalHash) return;
			if (this.session && hash === this.session.base.hash) {
				this.lastExternalHash = hash;
				return;
			}
			this.lastExternalHash = hash;
			if (!this.session || !this.session.dirty()) {
				await this.reloadFromDisk();
				// Keep the current page position for formats that support it.
				return;
			}
			this.conflict = true;
			this.session.emit({ kind: 'conflict', reason: '文件在磁盘上发生变化' });
		} catch {
			// A delete event handles the missing-file case.
		}
	}

	/** Keeps descendant views pointed at their renamed file after a folder move. */
	handleVaultRename(file: TFile, oldPath: string): void {
		if (!this.file) return;
		const currentPath = this.file.path;
		const directlyRenamed = oldPath === currentPath || this.file === file;
		// A folder was renamed: the file is in it still, under the folder's new name.
		const insideRenamedFolder = oldPath.length > 0 && this.file !== file && currentPath.startsWith(`${file.path}/`);
		if (!directlyRenamed && !insideRenamedFolder) return;
		if (this.session) this.session.rename(currentPath);
		if (this.file === file) setText(this.titleEl, file.name);
		this.setStatus(this.readOnlyFormat ? '文件路径已更新' : '文件路径已更新，编辑身份保持不变', 'success');
	}

	handleVaultDelete(file: TFile): void {
		if (!this.file || this.file !== file) return;
		this.session?.invalidate();
		this.conflict = false;
		this.clearMount();
		if (this.contentHost) {
			clear(this.contentHost);
			const doc = documentOf(this.contentHost);
			element(doc, 'div', {
				cls: 'anyview-error',
				text: '文件已从库中删除。AnyView 不会在关闭时重建它。',
				parent: this.contentHost,
			});
		}
		this.setStatus('文件已删除', 'error');
		this.updateToolbarForState();
	}

	override async onRename(file: TFile): Promise<void> {
		await super.onRename(file);
		if (!this.file || this.file !== file) return;
		this.session?.rename(file.path);
		setText(this.titleEl, file.name);
		this.setStatus(this.readOnlyFormat ? '文件已改名' : '文件已改名，编辑身份保持不变', 'success');
	}

	override async onUnloadFile(file: TFile): Promise<void> {
		if (this.session?.dirty() && !this.session.isClosed) {
			try {
			if (this.plugin.settings.autoSave) {
				await this.plugin.coordinator.save(this.session, {
					immediate: true,
					waitRevision: this.session.revision(),
					reason: 'close',
				});
				// A save that could not write keeps its draft and ends without an error: said here, by what is waiting for the file.
				const said = closingNotice(this.session.dirty(), sortRecovery(await this.recoveryList().catch(() => []), await this.diskHash()).attention);
				if (said) new Notice(said, 8000);
			} else {
					await this.plugin.coordinator.checkpoint(this.session);
				}
			} catch (error) {
				new Notice(`AnyView：关闭前保存失败，恢复稿已保留。${error instanceof Error ? error.message : ''}`, 8000);
			}
		}
		this.epoch++;
		this.teardownSession();
		await super.onUnloadFile(file);
		this.file = null;
		this.readOnlyFormat = false;
	}

	protected override async onClose(): Promise<void> {
		this.closed = true;
		this.epoch++;
		if (this.file) await this.onUnloadFile(this.file).catch(() => undefined);
		this.teardownSession();
		if (this.statusTimer) window.clearTimeout(this.statusTimer);
		this.uiAbort?.abort();
		this.uiAbort = null;
		await super.onClose();
	}

	resize(): void {
		this.editor?.resize();
		this.display?.resize();
	}
}

class CompatibilityModal extends Modal {
	constructor(
		app: App,
		private readonly format: Format,
		private readonly writable: boolean,
	) {
		super(app);
	}

	override onOpen(): void {
		this.titleEl.setText(`${formatLabel(this.format)} 兼容性`);
		const notes: Record<Format, string[]> = {
			text: ['保留原始编码、BOM 与每处换行。', '代码文件只显示文本，不执行也不预览运行结果。'],
			csv: ['按字段保留原始引号与未修改区间。', '排序、筛选先只改变显示，只有明确写入才改变数据顺序。'],
			html: ['预览为静态沙箱页面：内联脚本与外部脚本均不执行，事件处理属性会被移除。', '页面声明的本地静态资源从库内读取；远程静态资源仅在设置中开启后加载。网页内容不会写回源码。'],
			docx: ['只读预览：支持段落、标题、列表、表格、图片与页眉页脚的基础显示。', '不渲染宏、不执行嵌入对象脚本、不访问远程字体或远程图片。'],
			xlsx: ['只读预览：支持工作表切换、单元格值与公式缓存结果、基础格式。', '不计算公式、不编辑单元格，也不刷新透视表或图表。'],
			pptx: ['只读预览：按页显示文本、图片、表格与基础形状布局。', '不播放动画与切换效果，不提供编辑或导出。'],
			pdf: ['由 Obsidian 原生阅读器打开，AnyView 不接管 PDF。', '社区版不包含 PDF 编辑引擎与字体资源。'],
		};
		this.contentEl.createEl('p', {
			text: isReadOnlyFormat(this.format)
				? '当前为只读预览，不提供编辑、保存或修改入口；原件不会被修改。'
				: this.writable ? '当前标签拥有写入权。' : '当前标签只读，文件已在另一标签中编辑。',
		});
		for (const line of notes[this.format]) {
			this.contentEl.createEl('p', { text: line });
		}
		this.contentEl.createEl('p', {
			text: '自动保存按操作停止后写入；所有覆盖都先校验基线并回读候选。',
			cls: 'anyview-muted',
		});
	}

	override onClose(): void {
		this.contentEl.empty();
	}
}

/** What a record's status is called for the user. */
const STATUS_LABEL: Record<RecoveryStatus, string> = {
	pending: '未保存',
	verified: '已校验，未写入',
	conflict: '与磁盘版本冲突',
	saved: '已保存',
};

class RecoveryModal extends Modal {
	constructor(
		app: App,
		private readonly entries: RecoveryEntry[],
		/** What is on the disk now, which says of each record whether it can be restored as it is. */
		private readonly diskHash: string,
		private readonly actions: {
			restore(entry: RecoveryEntry): void;
			saveAs(entry: RecoveryEntry, path: string): Promise<void>;
			discard(entry: RecoveryEntry): Promise<void>;
		},
	) {
		super(app);
	}

	override onOpen(): void {
		this.titleEl.setText('本地恢复稿');
		this.contentEl.createEl('p', {
			text: '恢复稿保存在本机 IndexedDB，不会同步到其他设备，也不进入插件设置。',
		});
		const { attention, history } = sortRecovery(this.entries, this.diskHash);
		if (attention.length === 0 && history.length === 0) {
			this.contentEl.createEl('p', { text: '这个文件没有本地恢复记录。' });
			return;
		}
		// What waits for the user stands apart from what was saved and is only kept to be looked back on.
		if (attention.length === 0) this.contentEl.createEl('p', { text: '没有需要处理的恢复稿。' });
		else this.section('需要处理', attention);
		if (history.length > 0) this.section('已保存的历史', history);
	}

	/** One group of records, each on a row with what can be done with it. */
	private section(title: string, entries: RecoveryEntry[]): void {
		this.contentEl.createEl('h4', { text: title });
		const list = this.contentEl.createDiv({ cls: 'anyview-recovery-list' });
		for (const entry of entries) {
			const row = list.createDiv({ cls: 'anyview-recovery-row' });
			const time = new Date(entry.createdAt).toLocaleString();
			const class_ = recoveryClass(entry, this.diskHash);
			const said =
				class_ === 'history' ? STATUS_LABEL[entry.status] : class_ === 'unsaved' ? '未保存，磁盘仍是它的基线' : `${STATUS_LABEL[entry.status]}，磁盘已不是它的基线`;
			row.createEl('strong', { text: `${time} · 版本 ${entry.revision} · ${said}` });
			row.createEl('p', {
				text: `基线与候选长度 ${entry.baseBytes?.length ?? '未知'} / ${entry.bytes.length} 字节`,
				cls: 'anyview-muted',
			});
			const actions = row.createDiv({ cls: 'anyview-modal-actions' });
			// Only a draft whose base is what is on the disk goes back into the editor as it is: a save of it then
			// writes over what it was made from. Anything else is kept beside the file.
			if (class_ === 'unsaved') {
				const restore = actions.createEl('button', {
					text: '恢复到编辑器', cls: 'anyview-button',
					attr: { type: 'button' },
				});
				restore.addEventListener('click', () => {
					this.actions.restore(entry);
					this.close();
				});
			}
			const save = actions.createEl('button', {
				text: '另存副本', cls: 'anyview-button',
				attr: { type: 'button' },
			});
			save.addEventListener('click', () => {
				const initial = entry.path.replace(/(\.\w+)?$/, '（恢复副本）$1');
				const prompt = new PromptModal(this.app, '恢复稿另存', '选择一个新路径创建副本。', initial, (path) => {
					void this.actions.saveAs(entry, path);
				});
				prompt.open();
			});
			const discard = actions.createEl('button', {
				text: '丢弃', cls: 'anyview-button mod-warning',
				attr: { type: 'button' },
			});
			discard.addEventListener('click', () => {
				new ConfirmModal(this.app, '丢弃恢复稿', '丢弃后无法从本机恢复这份候选。', '丢弃', () => {
					void this.actions.discard(entry).then(() => this.close());
				}).open();
			});
		}
	}

	override onClose(): void {
		this.contentEl.empty();
	}
}

export { SAVE_DEBOUNCE_TEXT };
