import {
	Notice,
	Platform,
	Plugin,
	TFile,
	WorkspaceLeaf,
	type Menu,
} from 'obsidian';
import { AppError, type Format, type Handler, type Snapshot } from './core/contracts';
import { SessionRegistry } from './core/session';
import { SaveCoordinator } from './core/save';
import { IndexedDbRecoveryStore, type RecoveryStore } from './core/draft';
import { detectFormat, formatLabel, isReadOnlyFormat, registrableExtensions } from './core/formats';
import { normalizeVaultPath, type VaultPort } from './core/vault';
import { sha256Hex } from './core/bytes';
import { ObsidianVaultPort, identityMap } from './host/vault-adapter';
import { AnyViewFileView } from './host/view';
import { VIEW_TYPE, openFileInAnyView } from './host/open';
import { AnyViewSettingTab, DEFAULT_SETTINGS, normalizeSettings, type AnyViewSettings } from './host/settings';
import { AnyViewEmbeds } from './host/embeds';
import { TextHandler } from './formats/text/handler';
import { CsvHandler } from './formats/csv/handler';
import { HtmlHandler } from './formats/html/handler';
import { OfficeHandler } from './office/handler';

const RECOVERY_NAMESPACE_KEY = 'anyview:recovery-namespace';

export default class AnyViewPlugin extends Plugin {
	settings: AnyViewSettings = structuredClone(DEFAULT_SETTINGS);
	readonly registry = new SessionRegistry();
	readonly identity = identityMap(this.app);
	coordinator!: SaveCoordinator;
	recoveryStore: RecoveryStore | null = null;
	private embeds: AnyViewEmbeds | null = null;
	private readonly registrationFailures = new Map<string, string>();
	private readonly handlers = new Map<Format, Handler>();
	private readonly savedListeners = new Set<(path: string, hash: string) => void>();

	async onload(): Promise<void> {
		await this.loadSettings();
		this.handlers.set('text', new TextHandler());
		this.handlers.set('csv', new CsvHandler());
		this.handlers.set('html', new HtmlHandler());
		this.handlers.set('docx', new OfficeHandler('docx'));
		this.handlers.set('xlsx', new OfficeHandler('xlsx'));
		this.handlers.set('pptx', new OfficeHandler('pptx'));
		// PDF is not handled by the plugin at all: Obsidian's native PDF viewer opens it.
		const namespace = this.recoveryNamespace();
		this.recoveryStore = new IndexedDbRecoveryStore(namespace);
		this.coordinator = new SaveCoordinator({
			debounceMs: 800,
			checkpointMs: 10_000,
			recovery: this.recoveryStore,
			engineVersion: this.manifest.version,
		});

		this.registerView(VIEW_TYPE, (leaf: WorkspaceLeaf) => new AnyViewFileView(leaf, this));
		this.registerExtensionsForEnabledFormats();
		this.registerOpeners();
		this.registerVaultEvents();
		this.addSettingTab(new AnyViewSettingTab(this.app, this));
		// Embeddings inside notes: reading mode, live preview and the `anyview` code block.
		this.embeds = new AnyViewEmbeds(this);
		this.embeds.register();
		this.addCommand({
			id: 'open-active',
			// The command palette shows the plugin's name beside a command's; a command's own name does not say it again.
			name: '打开当前文件',
			checkCallback: (checking) => {
				const file = this.app.workspace.getActiveFile();
				if (!file || !this.canHandle(file)) return false;
				if (!checking) {
					const format = detectFormat(file.path);
					void openFileInAnyView(this.app, file, {
						mode: format && isReadOnlyFormat(format) ? 'preview' : 'edit',
					});
				}
				return true;
			},
		});
	}

	onunload(): void {
		// Embeddings go first: they give the host its nodes back while the note is still on screen.
		this.embeds?.dispose();
		this.embeds = null;
		this.coordinator?.dispose();
		this.savedListeners.clear();
		this.recoveryStore?.close();
	}

	async loadSettings(): Promise<void> {
		this.settings = normalizeSettings(await this.loadData());
	}

	async saveSettings(): Promise<void> {
		await this.saveData(this.settings);
	}

	/**
	 * Recovery storage is namespaced per vault. A stable random name avoids
	 * colliding with another vault opened in the same application profile.
	 */
	private recoveryNamespace(): string {
		const stored: unknown = this.app.loadLocalStorage(RECOVERY_NAMESPACE_KEY);
		if (typeof stored === 'string' && stored.length >= 8) return stored;
		const generated = `vault-${crypto.randomUUID()}`;
		this.app.saveLocalStorage(RECOVERY_NAMESPACE_KEY, generated);
		return generated;
	}

	enabledFormats(): Set<Format> {
		return new Set(
			(Object.keys(this.settings.enabled) as Format[]).filter((format) => this.settings.enabled[format]),
		);
	}

	isFormatEnabled(format: Format): boolean {
		return this.settings.enabled[format];
	}

	handlerFor(format: Format): Handler {
		const handler = this.handlers.get(format);
		if (!handler) throw new AppError('engine-unavailable', `${formatLabel(format)} 不由 AnyView 打开`);
		return handler;
	}

	/** Registers only formats whose handler actually exists. */
	private registerExtensionsForEnabledFormats(): void {
		const enabled = this.enabledFormats();
		for (const extension of registrableExtensions(enabled)) {
			const format = detectFormat(`x.${extension}`);
			if (!format || !this.handlers.has(format)) continue;
			try {
				this.registerExtensions([extension], VIEW_TYPE);
			} catch (error) {
				const message = error instanceof Error ? error.message : String(error);
				this.registrationFailures.set(extension, message);
				console.warn(`AnyView: cannot register .${extension}`, message);
			}
		}
	}

	registrationReport(): string {
		if (this.registrationFailures.size === 0) return '所有已实现的格式都已注册；PDF 由 Obsidian 原生阅读器打开。';
		const lines = [...this.registrationFailures.entries()]
			.map(([extension, message]) => `.${extension}: ${message}`)
			.join('\n');
		return `以下扩展名与其他插件冲突，未抢占：\n${lines}`;
	}

	private registerOpeners(): void {
		this.registerEvent(
			this.app.workspace.on('file-menu', (menu: Menu, file) => {
				if (!(file instanceof TFile)) return;
				if (!this.canHandle(file)) return;
				const format = detectFormat(file.path);
				if (!format) return;
				const readOnly = isReadOnlyFormat(format);
				menu.addItem((item) => {
					item
						.setTitle(readOnly ? `用 AnyView 只读预览${formatLabel(format)}` : `用 AnyView 编辑${formatLabel(format)}`)
						.setIcon(readOnly ? 'eye' : 'pencil')
						.onClick(() => {
							void openFileInAnyView(this.app, file, { mode: readOnly ? 'preview' : 'edit' });
						});
				});
			}),
		);
	}

	private canHandle(file: TFile): boolean {
		const format = detectFormat(file.path);
		if (format === null) return false;
		if (!this.settings.enabled[format]) return false;
		if (!this.handlers.has(format)) return false;
		// PDF is never intercepted: it stays with Obsidian's native reader.
		return format !== 'pdf';
	}

	private registerVaultEvents(): void {
		this.registerEvent(
			this.app.vault.on('modify', (file) => {
				if (!(file instanceof TFile)) return;
				for (const view of this.anyViewLeaves()) view.handleVaultModify(file);
			}),
		);
		this.registerEvent(
			this.app.vault.on('rename', (file, oldPath) => {
				// Recovery records follow the file, or all that was in the renamed folder, whether or not a tab
				// shows it: they are found by where the file is.
				this.recoveryStore?.move(oldPath, file.path).catch((error: unknown) => {
					console.warn(`AnyView: recovery records could not follow the rename of ${oldPath}`, error);
				});
				if (!(file instanceof TFile)) return;
				for (const view of this.anyViewLeaves()) view.handleVaultRename(file, oldPath);
			}),
		);
		this.registerEvent(
			this.app.vault.on('delete', (file) => {
				if (!(file instanceof TFile)) return;
				for (const view of this.anyViewLeaves()) view.handleVaultDelete(file);
			}),
		);
	}

	private anyViewLeaves(): AnyViewFileView[] {
		return this.app.workspace
			.getLeavesOfType(VIEW_TYPE)
			.map((leaf) => leaf.view)
			.filter((view): view is AnyViewFileView => view instanceof AnyViewFileView);
	}

	portFor(file: TFile): VaultPort {
		return new ObsidianVaultPort(this.app, file);
	}

	resourceHost() {
		return {
			readLocal: async (path: string): Promise<Uint8Array | null> => {
				const file = this.app.vault.getFileByPath(path);
				if (!file) return null;
				try {
					return new Uint8Array(await this.app.vault.readBinary(file));
				} catch {
					return null;
				}
			},
			allowRemote: this.settings.allowHttpsResources,
			mobile: Platform.isMobile,
		};
	}

	async createVaultFile(path: string, bytes: Uint8Array): Promise<TFile> {
		const normalized = normalizeVaultPath(path);
		if (this.app.vault.getAbstractFileByPath(normalized)) {
			throw new AppError('conflict', '目标文件已存在');
		}
		return this.app.vault.createBinary(normalized, new Uint8Array(bytes).buffer);
	}

	broadcastSaved(path: string, hash: string): void {
		for (const listener of this.savedListeners) listener(path, hash);
	}

	onSaved(listener: (path: string, hash: string) => void): () => void {
		this.savedListeners.add(listener);
		return () => this.savedListeners.delete(listener);
	}

	async readSnapshot(file: TFile): Promise<Snapshot> {
		const format = detectFormat(file.path);
		if (!format) throw new AppError('format-mismatch', '未知格式');
		const bytes = new Uint8Array(await this.app.vault.readBinary(file));
		return {
			id: `${this.identity.of(file)}:${sha256Hex(bytes).slice(0, 12)}`,
			path: file.path,
			format,
			bytes,
			hash: sha256Hex(bytes),
		};
	}

	async clearRecoveryRecords(): Promise<void> {
		if (!this.recoveryStore) {
			new Notice('没有启用本地恢复稿');
			return;
		}
		const store = this.recoveryStore as RecoveryStore & { clearAll?: () => Promise<void> };
		if (typeof store.clearAll === 'function') {
			await store.clearAll();
			new Notice('已清除本库的全部恢复记录');
		} else {
			new Notice('当前存储不支持整体清除');
		}
	}
}
