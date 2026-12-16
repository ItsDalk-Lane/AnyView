import {
	Modal,
	Notice,
	Setting,
	TFile,
	type App,
	type WorkspaceLeaf,
} from 'obsidian';
import type { Mode } from '../core/contracts';
import { detectFormat, isReadOnlyFormat } from '../core/formats';

export const VIEW_TYPE = 'anyview-file';

export type OpenOptions = {
	mode?: Mode;
	page?: number;
};

export async function openFileInAnyView(
	app: App,
	file: TFile,
	options: OpenOptions = {},
): Promise<WorkspaceLeaf> {
	const leaf = app.workspace.getLeaf('tab');
	const format = detectFormat(file.path);
	if (format === 'pdf') {
		// PDF always stays with Obsidian's native reader; never mounted in an AnyView view.
		await leaf.openFile(file);
		await app.workspace.revealLeaf(leaf);
		return leaf;
	}
	const readOnly = format !== null && isReadOnlyFormat(format);
	await leaf.setViewState({
		type: VIEW_TYPE,
		active: true,
		state: {
			file: file.path,
			mode: readOnly ? 'preview' : options.mode ?? 'edit',
			page: options.page,
		},
	});
	await app.workspace.revealLeaf(leaf);
	return leaf;
}

export function canOpenWithAnyView(file: TFile, enabled: ReadonlySet<string>): boolean {
	const format = detectFormat(file.path);
	return format !== null && format !== 'pdf' && enabled.has(format);
}

export async function openActiveFile(app: App, mode: Mode = 'edit', page?: number): Promise<void> {
	const file = app.workspace.getActiveFile();
	if (!file) {
		new Notice('当前没有活动文件');
		return;
	}
	await openFileInAnyView(app, file, { mode, page });
}

/**
 * Minimal text prompt implemented with the host Modal so it follows platform
 * keyboard behaviour and theme variables.
 */
export class PromptModal extends Modal {
	private value: string;
	private submitted = false;

	constructor(
		app: App,
		private readonly title: string,
		private readonly description: string,
		initial: string,
		private readonly onSubmit: (value: string) => void,
		private readonly validate?: (value: string) => string | null,
	) {
		super(app);
		this.value = initial;
	}

	override onOpen(): void {
		this.titleEl.setText(this.title);
		const form = this.contentEl.createEl('form');
		form.addEventListener('submit', (event) => {
			event.preventDefault();
			this.submit();
		});
		form.createEl('p', { text: this.description });
		new Setting(form)
			.setName('路径')
			.addText((text) => {
				text.setValue(this.value).onChange((value) => {
					this.value = value;
				});
				text.inputEl.classList.add('anyview-full-width');
				setTimeout(() => {
					text.inputEl.focus();
					text.inputEl.select();
				}, 50);
			});
		const actions = form.createEl('div', { cls: 'anyview-modal-actions' });
		actions.createEl('button', { text: '取消', attr: { type: 'button' } }).addEventListener('click', () => {
			this.close();
		});
		actions.createEl('button', {
			text: '确定',
			attr: { type: 'submit' },
			cls: 'mod-cta',
		});
	}

	private submit(): void {
		const error = this.validate?.(this.value);
		if (error) {
			new Notice(error);
			return;
		}
		this.submitted = true;
		this.onSubmit(this.value);
		this.close();
	}

	override onClose(): void {
		this.contentEl.empty();
		if (!this.submitted) {
			// The caller decides what to do with a cancelled prompt.
		}
	}
}

export class ConfirmModal extends Modal {
	private decided = false;

	constructor(
		app: App,
		private readonly title: string,
		private readonly message: string,
		private readonly confirmLabel: string,
		private readonly onConfirm: () => void,
	) {
		super(app);
	}

	override onOpen(): void {
		this.titleEl.setText(this.title);
		this.contentEl.createEl('p', { text: this.message });
		const actions = this.contentEl.createEl('div', { cls: 'anyview-modal-actions' });
		const cancel = actions.createEl('button', { text: '取消', attr: { type: 'button' } });
		cancel.addEventListener('click', () => this.close());
		const confirm = actions.createEl('button', {
			text: this.confirmLabel,
			cls: 'mod-warning',
			attr: { type: 'button' },
		});
		confirm.addEventListener('click', () => {
			this.decided = true;
			this.close();
			this.onConfirm();
		});
	}

	override onClose(): void {
		this.contentEl.empty();
		if (!this.decided) {
			// Explicit cancellation leaves the document untouched.
		}
	}
}

/** The path of a copy of a file, its name marked with what tells it apart from the original. */
export function defaultCopyPath(path: string, mark = '副本'): string {
	const slash = path.lastIndexOf('/');
	const folder = slash >= 0 ? path.slice(0, slash + 1) : '';
	const name = path.slice(slash + 1);
	const dot = name.lastIndexOf('.');
	const extension = dot > 0 ? name.slice(dot) : '';
	const stem = dot > 0 ? name.slice(0, dot) : name;
	return `${folder}${stem}（${mark}）${extension}`;
}

/**
 * Asks which encoding a file that is text is read with. What is made out of
 * its bytes is one of the choices; the one in use is marked. Choosing one reads
 * the file again with it, so that a wrong guess shows as it should.
 */
export class EncodingModal extends Modal {
	constructor(
		app: App,
		private readonly choices: ReadonlyArray<readonly [string, string]>,
		private readonly current: string,
		private readonly onChoose: (encoding: string) => void,
	) {
		super(app);
	}

	override onOpen(): void {
		this.titleEl.setText('以哪种编码读取');
		this.contentEl.createEl('p', { text: '文件会按所选的编码重新读取，原始文件不会被修改。显示乱码时换一种编码即可。' });
		const list = this.contentEl.createDiv({ cls: 'anyview-encoding-list', attr: { role: 'listbox' } });
		for (const [value, label] of this.choices) {
			const chosen = value === this.current;
			const button = list.createEl('button', {
				cls: chosen ? 'anyview-button mod-cta' : 'anyview-button',
				text: label,
				attr: { type: 'button', role: 'option', 'aria-selected': String(chosen) },
			});
			button.addEventListener('click', () => {
				this.close();
				this.onChoose(value);
			});
		}
	}

	override onClose(): void {
		this.contentEl.empty();
	}
}
