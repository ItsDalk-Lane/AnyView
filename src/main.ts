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
import { ConfirmModal } from './host/open';
import { duplicateExtensionFix, type ExtensionFix } from './core/vault';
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
	private statusEl: HTMLElement | null = null;
	private readonly viewStatus = new Map<AnyViewFileView, string>();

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
		this.addCommand({
			id: 'save',
			name: '保存',
			checkCallback: (checking) => {
				const view = this.activeAnyView();
				if (!view) return false;
				if (!checking) void view.saveNow();
				return true;
			},
		});
		this.addCommand({
			id: 'undo',
			name: '撤销',
			checkCallback: (checking) => {
				const view = this.activeAnyView();
				if (!view) return false;
				if (!checking) void view.runHistory('undo');
				return true;
			},
		});
		this.addCommand({
			id: 'redo',
			name: '重做',
			checkCallback: (checking) => {
				const view = this.activeAnyView();
				if (!view) return false;
				if (!checking) void view.runHistory('redo');
				return true;
			},
		});
		this.addCommand({
			id: 'find',
			name: '查找',
			hotkeys: [{ modifiers: ['Mod'], key: 'f' }],
			checkCallback: (checking) => {
				const view = this.activeAnyView();
				if (!view) return false;
				if (!checking) view.openFind(false);
				return true;
			},
		});
		this.addCommand({
			id: 'replace',
			name: '替换',
			hotkeys: [{ modifiers: ['Mod', 'Alt'], key: 'f' }],
			checkCallback: (checking) => {
				const view = this.activeAnyView();
				if (!view) return false;
				if (!checking) view.openFind(true);
				return true;
			},
		});
		this.addCommand({
			id: 'fix-duplicate-extensions',
			name: '修复重复扩展名',
			callback: () => void this.fixDuplicateExtensions(),
		});
		// The status bar item is shared: it shows the active AnyView tab's own report, and nothing for other tabs.
		if (!Platform.isMobile) {
			this.statusEl = this.addStatusBarItem();
			this.statusEl.addClass('anyview-statusbar');
			this.statusEl.setAttribute('aria-live', 'polite');
			this.registerEvent(this.app.workspace.on('active-leaf-change', () => this.refreshStatusBar()));
			this.registerEvent(this.app.workspace.on('layout-change', () => this.refreshStatusBar()));
		}
	}

	/** The AnyView tab the user is in, when there is one. */
	activeAnyView(): AnyViewFileView | null {
		const view = this.app.workspace.getActiveViewOfType(AnyViewFileView);
		return view ?? null;
	}

	/** A view reports what its status bar shows; it is displayed only while that view is the active one. */
	setViewStatus(view: AnyViewFileView, text: string): void {
		if (text) this.viewStatus.set(view, text);
		else this.viewStatus.delete(view);
		this.refreshStatusBar();
	}

	private refreshStatusBar(): void {
		if (!this.statusEl) return;
		const view = this.activeAnyView();
		const text = view ? (this.viewStatus.get(view) ?? view.statusText()) : '';
		this.statusEl.textContent = text;
		this.statusEl.style.display = text ? '' : 'none';
	}

	/**
	 * Files whose names carry the same extension twice or more — what an older build's rename produced —
	 * are listed for the user to confirm before anything is renamed. Nothing is renamed without that confirmation.
	 */
	private async fixDuplicateExtensions(): Promise<void> {
		const fixes: ExtensionFix[] = [];
		for (const file of this.app.vault.getFiles()) {
			const fix = duplicateExtensionFix(file.path);
			if (!fix) continue;
			if (this.app.vault.getAbstractFileByPath(fix.to)) {
				new Notice(`跳过 ${file.path}：目标 ${fix.to} 已存在`, 6000);
				continue;
			}
			fixes.push(fix);
		}
		if (fixes.length === 0) {
			new Notice('没有发现重复扩展名的文件');
			return;
		}
		const list = fixes.map((fix) => `${fix.from} → ${fix.to}`).join('\n');
		new ConfirmModal(
			this.app,
			'修复重复扩展名',
			`以下 ${fixes.length} 个文件的扩展名重复了，将各去掉多余的部分：\n${list}`,
			`改名 ${fixes.length} 个文件`,
			() => void (async () => {
				let done = 0;
				for (const fix of fixes) {
					const file = this.app.vault.getFileByPath(fix.from);
					if (!file || this.app.vault.getAbstractFileByPath(fix.to)) continue;
					try {
						await this.app.vault.rename(file, fix.to);
						done++;
					} catch (error) {
						new Notice(`改名失败：${fix.from}。${error instanceof Error ? error.message : ''}`, 8000);
					}
				}
				new Notice(`已修复 ${done} 个文件名`);
			})(),
		).open();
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
