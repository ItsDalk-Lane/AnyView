/**
 * Small in-page dialogs. Format editors run both inside Obsidian and in a
 * plain test page, so they ask the user with their own markup instead of the
 * host's modal classes. A dialog is appended to the owner document's body
 * (pop-out windows have their own) and removed as soon as it is answered.
 */
import { AppError } from './contracts';
import { documentOf, element, setText } from './dom';

export type DialogChoice = { label: string; value: string };

export type DialogField =
	| { name: string; label: string; type: 'text'; value?: string; placeholder?: string }
	| { name: string; label: string; type: 'textarea'; value?: string; rows?: number; placeholder?: string }
	| { name: string; label: string; type: 'number'; value?: number; min?: number; max?: number; step?: number }
	| { name: string; label: string; type: 'select'; value?: string; options: DialogChoice[] }
	| { name: string; label: string; type: 'checkbox'; value?: boolean }
	| { name: string; label: string; type: 'color'; value?: string };

export type DialogValues = Record<string, string | boolean>;

export type DialogRequest = {
	title: string;
	message?: string;
	fields?: DialogField[];
	okLabel?: string;
	cancelLabel?: string;
	/** A destructive confirmation is worded and styled as such. */
	danger?: boolean;
	signal?: AbortSignal;
};

type Watching = { layers: Array<{ host: HTMLElement; end: () => void }>; timer: number };
const watching = new WeakMap<Document, Watching>();

/** How often the dialogs open in a document are looked over, in milliseconds. */
const LOOK_EVERY = 250;

/**
 * Ends a dialog over the document when the editor that asked for it has left
 * the page, as when its view is closed while the dialog is up: the layer
 * covers the whole window, and nothing else would take it away. The editor's
 * going gives the dialog no event of its own, so the dialogs open in a
 * document are looked over at a low rate; nothing is looked over once the
 * last one has ended. An editor already out of the page gets no dialog.
 * Returns what to call when the dialog ends another way.
 */
export function endWithHost(doc: Document, host: HTMLElement, end: () => void): () => void {
	const one = { host, end };
	if (!host.isConnected) {
		// After the dialog has finished being built.
		queueMicrotask(end);
		return () => {};
	}
	let current = watching.get(doc);
	if (!current) {
		current = { layers: [], timer: 0 };
		watching.set(doc, current);
		const listed: Watching = current;
		listed.timer = doc.defaultView?.setInterval(() => {
			for (const open of [...listed.layers]) if (!open.host.isConnected) open.end();
		}, LOOK_EVERY) ?? 0;
	}
		current.layers.push(one);
	return () => {
		const listed = watching.get(doc);
		if (!listed) return;
		listed.layers = listed.layers.filter((open) => open !== one);
		if (listed.layers.length === 0) {
			doc.defaultView?.clearInterval(listed.timer);
			watching.delete(doc);
		}
	};
}

/**
 * Lets Escape end a layer of a document from wherever the focus is, not only
 * from inside the layer. The focus comes into a layer a moment after the layer
 * is shown — the click that asked for it leaves it on its button till then —
 * and a click on the shade takes it out again; keyed there, Escape went to the
 * page and the layer stayed over the window. With layers one over another, the
 * key is the upper one's alone, and it goes no further: a layer covers the
 * window, and its key is not told to what is under it.
 * Returns what to call when the layer ends another way.
 */
export function endOnEscape(doc: Document, layer: HTMLElement, end: (event: KeyboardEvent) => void): () => void {
	const onKey = (event: KeyboardEvent): void => {
		if (event.key !== 'Escape') return;
		const open = doc.querySelectorAll('.anyview-dialog-layer');
		if (open.item(open.length - 1) !== layer) return;
		event.stopPropagation();
		event.preventDefault();
		end(event);
	};
	doc.addEventListener('keydown', onKey, true);
	return () => doc.removeEventListener('keydown', onKey, true);
}

function labelOf(doc: Document, field: DialogField, control: HTMLElement): HTMLLabelElement {
	const label = element(doc, 'label', { cls: 'anyview-dialog-field' });
	label.appendChild(element(doc, 'span', { cls: 'anyview-dialog-label', text: field.label }));
	label.appendChild(control);
	return label;
}

function controlOf(doc: Document, field: DialogField): HTMLElement {
	switch (field.type) {
		case 'textarea': {
			const area = element(doc, 'textarea', { cls: 'anyview-dialog-input', attr: { name: field.name, rows: field.rows ?? 4 } });
			area.value = field.value ?? '';
			if (field.placeholder) area.placeholder = field.placeholder;
			return area;
		}
		case 'number': {
			const input = element(doc, 'input', { cls: 'anyview-dialog-input', attr: { name: field.name, type: 'number' } });
			input.value = field.value === undefined ? '' : String(field.value);
			if (field.min !== undefined) input.min = String(field.min);
			if (field.max !== undefined) input.max = String(field.max);
			if (field.step !== undefined) input.step = String(field.step);
			return input;
		}
		case 'select': {
			const select = element(doc, 'select', { cls: 'anyview-dialog-input', attr: { name: field.name } });
			for (const option of field.options) {
				const node = element(doc, 'option', { text: option.label, attr: { value: option.value }, parent: select });
				if (option.value === field.value) node.selected = true;
			}
			return select;
		}
		case 'checkbox': {
			const box = element(doc, 'input', { attr: { name: field.name, type: 'checkbox' } });
			box.checked = field.value ?? false;
			return box;
		}
		case 'color': {
			const color = element(doc, 'input', { cls: 'anyview-dialog-color', attr: { name: field.name, type: 'color' } });
			color.value = field.value ?? '#ffd54a';
			return color;
		}
		default: {
			const input = element(doc, 'input', { cls: 'anyview-dialog-input', attr: { name: field.name, type: 'text' } });
			input.value = field.value ?? '';
			if (field.placeholder) input.placeholder = field.placeholder;
			return input;
		}
	}
}

/**
 * Shows a dialog with optional fields. Resolves with the entered values, or
 * `null` when the user cancelled. While one dialog is open, others wait.
 */
export function askDialog(host: HTMLElement, request: DialogRequest): Promise<DialogValues | null> {
	const doc = documentOf(host);
	const layer = element(doc, 'div', { cls: 'anyview-dialog-layer', parent: doc.body });
	layer.addEventListener('pointerdown', (event) => event.stopPropagation());
	const card = element(doc, 'div', {
		cls: 'anyview-dialog',
		attr: { role: 'dialog', 'aria-modal': 'true', 'aria-label': request.title },
		parent: layer,
	});
	setText(element(doc, 'h3', { cls: 'anyview-dialog-title', parent: card }), request.title);
	if (request.message) setText(element(doc, 'p', { cls: 'anyview-dialog-message', parent: card }), request.message);
	const form = element(doc, 'form', { cls: 'anyview-dialog-body', parent: card });
	const controls = new Map<string, HTMLElement>();
	for (const field of request.fields ?? []) {
		const control = controlOf(doc, field);
		controls.set(field.name, control);
		form.appendChild(labelOf(doc, field, control));
	}
	// Inside the form, so that its submit button submits it wherever the pointer clicks it.
	const actions = element(doc, 'div', { cls: 'anyview-dialog-actions', parent: form });
	return new Promise((resolve) => {
		let done = false;
		let withHost = (): void => {};
		let withEscape = (): void => {};
		const finish = (values: DialogValues | null): void => {
			if (done) return;
			done = true;
			request.signal?.removeEventListener('abort', cancel);
			withEscape();
			withHost();
			layer.remove();
			resolve(values);
		};
		const cancel = (): void => finish(null);
		const submit = (): void => {
			const values: DialogValues = {};
			for (const field of request.fields ?? []) {
				const control = controls.get(field.name);
				if (!control) continue;
				if (field.type === 'checkbox') values[field.name] = (control as HTMLInputElement).checked;
				else values[field.name] = (control as HTMLInputElement | HTMLTextAreaElement | HTMLSelectElement).value;
			}
			finish(values);
		};
		element(doc, 'button', {
			text: request.cancelLabel ?? '取消',
			cls: 'anyview-button',
			attr: { type: 'button' },
			parent: actions,
		}).addEventListener('click', cancel);
		const ok = element(doc, 'button', {
			text: request.okLabel ?? '确定',
			cls: `anyview-button ${request.danger ? 'anyview-dialog-danger' : 'mod-cta'}`,
			attr: { type: 'submit' },
			parent: actions,
		});
		form.addEventListener('submit', (event) => {
			event.preventDefault();
			submit();
		});
		request.signal?.addEventListener('abort', cancel, { once: true });
		withHost = endWithHost(doc, host, cancel);
		withEscape = endOnEscape(doc, layer, cancel);
		// The first field takes focus; Enter submits from any single-line control.
		const first = [...controls.values()][0] ?? ok;
		window.setTimeout(() => first.focus(), 0);
	});
}

/** Asks a yes/no question. Resolves false when cancelled or the view closed. */
export async function confirmDialog(host: HTMLElement, request: DialogRequest): Promise<boolean> {
	const values = await askDialog(host, request);
	return values !== null;
}

export type DialogChoiceEntry = { label: string; title?: string; danger?: boolean };

/**
 * Asks which of several things to do, as a menu of buttons. Resolves with the
 * label of the one chosen, or with null when the dialog is closed without
 * choosing.
 */
export function askChoice(host: HTMLElement, request: { title: string; message?: string; choices: DialogChoiceEntry[]; signal?: AbortSignal }): Promise<string | null> {
	const doc = documentOf(host);
	const layer = element(doc, 'div', { cls: 'anyview-dialog-layer', parent: doc.body });
	layer.addEventListener('pointerdown', (event) => event.stopPropagation());
	const card = element(doc, 'div', { cls: 'anyview-dialog anyview-dialog-menu', attr: { role: 'dialog', 'aria-modal': 'true', 'aria-label': request.title }, parent: layer });
	setText(element(doc, 'h3', { cls: 'anyview-dialog-title', parent: card }), request.title);
	if (request.message) setText(element(doc, 'p', { cls: 'anyview-dialog-message', parent: card }), request.message);
	const menu = element(doc, 'div', { cls: 'anyview-dialog-choices', attr: { role: 'menu' }, parent: card });
	const actions = element(doc, 'div', { cls: 'anyview-dialog-actions', parent: card });
	return new Promise((resolve) => {
		let done = false;
		let withHost = (): void => {};
		let withEscape = (): void => {};
		const finish = (choice: string | null): void => {
			if (done) return;
			done = true;
			request.signal?.removeEventListener('abort', cancel);
			withEscape();
			withHost();
			layer.remove();
			resolve(choice);
		};
		const cancel = (): void => finish(null);
		for (const one of request.choices) {
			const button = element(doc, 'button', {
				text: one.label,
				cls: `anyview-button anyview-dialog-choice${one.danger ? ' anyview-dialog-danger' : ''}`,
				attr: { type: 'button', role: 'menuitem', ...(one.title ? { title: one.title } : {}) },
				parent: menu,
			});
			button.addEventListener('click', () => finish(one.label));
		}
		const close = element(doc, 'button', { text: '取消', cls: 'anyview-button', attr: { type: 'button' }, parent: actions });
		close.addEventListener('click', cancel);
		request.signal?.addEventListener('abort', cancel, { once: true });
		withHost = endWithHost(doc, host, cancel);
		withEscape = endOnEscape(doc, layer, cancel);
		window.setTimeout(() => menu.querySelector<HTMLElement>('button')?.focus(), 0);
	});
}

/** A convenience for a single line of text; an empty answer resolves to null. */
export async function askText(host: HTMLElement, request: DialogRequest, name = 'value'): Promise<string | null> {
	const values = await askDialog(host, {
		...request,
		fields: [{ name, label: request.title, type: 'text', value: '', placeholder: request.message }],
	});
	const value = values?.[name];
	return typeof value === 'string' && value.trim() ? value : null;
}

/** Rejects with the project's cancelled error, so a dismissed dialog is never reported as a failure. */
export function cancelled(): AppError {
	return new AppError('cancelled', '已取消');
}
