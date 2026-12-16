/**
 * The form layer: real controls laid over the page pictures, and the field
 * list. A field is the data, a widget is one place it appears on a page; all
 * widgets of a field show the same value because they are one field.
 *
 * The page pictures are drawn without form fields, so each control is the
 * only thing painting its widget. A value is written on commit (blur, Enter,
 * a toggle), one engine transaction per write, and everything typed but not
 * yet committed is written before the file is saved. Document scripts are
 * never run: fields that calculate or react through JavaScript keep their
 * stored value and are flagged in the list.
 */
import type { PageRef } from '@embedpdf/engine/portable';
import { clear, documentOf, element, isElement, setText } from '../../core/dom';
import {
	fieldKey,
	fieldWidgets,
	type PageBox,
	type PagePoint,
	type PdfAnnotRef,
	type PdfFieldDraft,
	type PdfFormField,
	type PdfFieldValue,
	type PdfWidget,
} from './types';
import type { PdfViewer, ToolHandlers } from './viewer';

const KIND_LABELS: Record<string, string> = {
	text: '文本',
	checkbox: '复选框',
	radio: '单选钮',
	combobox: '下拉框',
	listbox: '列表框',
	pushbutton: '按钮',
	signature: '签名域',
	unknown: '未知类型',
};
const NEW_KINDS = ['text', 'checkbox', 'radio', 'combobox', 'listbox'] as const;
type NewKind = (typeof NEW_KINDS)[number];
const MIN_WIDGET = 10;

export type FormLayer = {
	/** Writes every typed-but-uncommitted value into the document; called before a save. */
	flush(): Promise<void>;
	/** Names of required fields that hold no value. */
	emptyRequired(): string[];
	dispose(): void;
};

/** The parts of a widget annotation the layer positions and styles. */
type WidgetRecord = PdfWidget & {
	ref: PdfAnnotRef;
	rect: PageBox;
	objectNumber: number;
	hidden?: boolean;
	invisible?: boolean;
	fontSize?: number | null;
	fontColor?: string | null;
	textAlign?: string | null;
};

type FieldControl = HTMLInputElement | HTMLTextAreaElement | HTMLSelectElement | HTMLButtonElement;

function widgetOf(widget: PdfWidget): WidgetRecord {
	const record = widget as unknown as WidgetRecord;
	record.objectNumber = widgetNumber(widget);
	return record;
}

/** The widget's object number, as the record itself or its reference carries it. */
function widgetNumber(widget: PdfWidget): number {
	const record = widget as { objectNumber?: number; ref?: { kind?: string; objectNumber?: number } | null };
	if (typeof record.objectNumber === 'number') return record.objectNumber;
	return record.ref?.kind === 'objectNumber' ? (record.ref.objectNumber ?? -1) : -1;
}

function isTextField(field: PdfFormField): boolean {
	return field.kind === 'text' || (field.kind === 'combobox' && field.edit);
}

function valueText(field: PdfFormField): string {
	if (field.kind === 'text' || field.kind === 'combobox' || field.kind === 'radio') return field.value;
	if (field.kind === 'checkbox') return field.checked ? '☑' : '☐';
	if (field.kind === 'listbox') return field.selectedValues.join('、');
	return '';
}

/** The value that clears a field of its kind. */
function emptyValue(field: PdfFormField): PdfFieldValue {
	if (field.kind === 'checkbox') return { checked: false };
	if (field.kind === 'listbox') return { selectedValues: [] };
	return { value: '' };
}

function samePage(a: PageRef | null | undefined, b: PageRef | null | undefined): boolean {
	return !!a && !!b && a.objectNumber === b.objectNumber;
}

export function installForms(viewer: PdfViewer): FormLayer {
	const doc = documentOf(viewer.root);
	const signal = viewer.options.signal;
	/** Typed text not yet written to the document, by field. */
	const drafts = new Map<string, string>();
	/** Value writes started by a control's own event, so a save can wait for them. */
	const pending = new Set<Promise<void>>();
	/** The control being edited, so a save can tell what is still open. */
	let focused: FieldControl | null = null;
	let newKind: NewKind = 'text';
	let gesture: { ref: PageRef; start: PagePoint; box: PageBox; shape: HTMLElement | null } | null = null;

	const canFill = (): boolean => !viewer.readOnly && viewer.session.capabilities.canFillForms;
	const canModify = (): boolean => !viewer.readOnly && viewer.session.capabilities.canModifyForms;
	const fields = (): PdfFormField[] => viewer.forms?.fields ?? [];
	const widgets = (): PdfWidget[] => viewer.forms?.widgets ?? [];
	const widgetByNumber = (objectNumber: number): PdfWidget | undefined =>
		widgets().find((widget) => widgetNumber(widget) === objectNumber);
	const pageNumbers = (field: PdfFormField): number[] => [...new Set(
		fieldWidgets(field).map((widget) => (widget.page ? viewer.pageIndexOf(widget.page) + 1 : 0)).filter((page) => page > 0),
	)];

	function track(work: Promise<void>): Promise<void> {
		pending.add(work);
		// A save waits for value writes through the viewer as well as through flush().
		viewer.track(work);
		void work.catch(() => undefined).finally(() => pending.delete(work));
		return work;
	}

	async function writeValue(field: PdfFormField, value: PdfFieldValue, label = '填写表单'): Promise<void> {
		drafts.delete(fieldKey(field.ref));
		const result = await viewer.run(label, () => viewer.session.apply(
			{ ops: [{ type: 'forms.setValue', field: field.ref, value }] },
			'forms',
		));
		if (!result) return;
		viewer.options.changed('forms');
		// A value without an appearance stream shows here but not in a reader
		// that draws only what the file carries.
		const written = result.items.flatMap((item) => (item.type === 'forms.setValue' ? item.widgets : []));
		if (written.some((widget) => !widget.hasAppearance)) {
			viewer.options.warn(`字段“${field.name}”的外观没有生成：其他阅读器可能要在点中它时才显示这个值`);
		}
	}

	// ---- controls -----------------------------------------------------------------

	function styleControl(control: HTMLElement, widget: WidgetRecord): void {
		if (!widget.page) return;
		const scale = viewer.scaleOf(widget.page) * (96 / 72);
		if (widget.fontSize && widget.fontSize > 0) control.style.fontSize = `${Math.max(6, widget.fontSize * scale)}px`;
		if (widget.fontColor) control.style.color = widget.fontColor;
		if (widget.textAlign) control.style.textAlign = widget.textAlign;
	}

	/** The control for one widget; null for a widget that is not shown. */
	function controlFor(field: PdfFormField, widget: WidgetRecord, wrap: HTMLElement): FieldControl | null {
		const name = `anyview-pdf-field-${fieldKey(field.ref).replace(/\D/g, '')}`;
		let control: FieldControl;
		let suggestions: HTMLDataListElement | null = null;
		switch (field.kind) {
			case 'text': {
				// The input's type is given as it is made: no test of what the control is, which would say no of a control made for a window apart.
				const area = field.multiline ? doc.createElement('textarea') : Object.assign(doc.createElement('input'), { type: field.password ? 'password' : 'text' });
				area.value = drafts.get(fieldKey(field.ref)) ?? field.value;
				if (field.maxLength !== null && field.maxLength > 0) area.maxLength = field.maxLength;
				control = area;
				break;
			}
			case 'checkbox': {
				const box = doc.createElement('input');
				box.type = 'checkbox';
				box.checked = field.checked;
				control = box;
				break;
			}
			case 'radio': {
				const toggle = fieldWidgets(field).find((item) => item.objectNumber === widget.objectNumber);
				const radio = doc.createElement('input');
				radio.type = 'radio';
				radio.name = name;
				radio.value = toggle?.exportValue ?? 'Yes';
				radio.checked = toggle?.checked ?? false;
				control = radio;
				break;
			}
			case 'combobox':
			case 'listbox': {
				const options = field.options.map((option) => ({ label: option.label, value: option.value, selected: option.selected }));
				if (field.kind === 'combobox') {
					// An empty entry lets the choice be cleared.
					if (!options.some((option) => option.value === '')) options.unshift({ label: '', value: '', selected: field.value === '' });
					if (field.value !== '' && !options.some((option) => option.value === field.value)) {
						options.push({ label: field.value, value: field.value, selected: true });
					}
					if (field.edit) {
						// An editable combo is a text box with the options as suggestions.
						const input = doc.createElement('input');
						input.type = 'text';
						input.setAttribute('list', `${name}-options`);
						input.value = drafts.get(fieldKey(field.ref)) ?? field.value;
						suggestions = doc.createElement('datalist');
						suggestions.id = `${name}-options`;
						for (const option of options) {
							if (option.value !== '') element(doc, 'option', { attr: { value: option.value }, parent: suggestions });
						}
						control = input;
						break;
					}
				}
				const select = doc.createElement('select');
				if (field.kind === 'listbox') {
					select.size = Math.max(2, Math.min(6, field.options.length));
					select.multiple = field.multiSelect;
				}
				for (const option of options) {
					const node = element(doc, 'option', { text: option.label, attr: { value: option.value }, parent: select });
					node.selected = option.selected;
				}
				control = select;
				break;
			}
			default: {
				// Buttons, signature fields and unknown kinds are shown, never activated.
				const placeholder = doc.createElement('button');
				placeholder.type = 'button';
				placeholder.textContent = field.kind === 'signature' ? '签名域' : (KIND_LABELS[field.kind] ?? field.kind);
				control = placeholder;
				break;
			}
		}
		control.classList.add('anyview-pdf-field-control');
		control.dataset.field = field.name;
		const interactive = canFill() && !field.readOnly && isFillable(field);
		if (!interactive) {
			control.setAttribute('data-locked', '');
			if ('disabled' in control) control.disabled = true;
		}
		styleControl(control, widget);
		wrap.appendChild(control);
		if (suggestions) wrap.appendChild(suggestions);
		return interactive ? control : null;
	}

	/** Whether the user's input can change this field's value. */
	function isFillable(field: PdfFormField): boolean {
		return field.kind === 'text' || field.kind === 'checkbox' || field.kind === 'radio' || field.kind === 'combobox' || field.kind === 'listbox';
	}

	function commitValue(field: PdfFormField, control: FieldControl): void {
		switch (field.kind) {
			case 'checkbox':
				void track(writeValue(field, { checked: (control as HTMLInputElement).checked }));
				break;
			case 'radio':
				if ((control as HTMLInputElement).checked) void track(writeValue(field, { value: (control as HTMLInputElement).value }));
				break;
			case 'listbox': {
				const picked = Array.from((control as HTMLSelectElement).selectedOptions).map((option) => option.value);
				void track(writeValue(field, field.multiSelect ? { selectedValues: picked } : { value: picked[0] ?? '' }));
				break;
			}
			default:
				void track(writeValue(field, { value: (control as HTMLInputElement).value }));
		}
	}

	function wireControl(field: PdfFormField, control: FieldControl): void {
		const key = fieldKey(field.ref);
		const typed = (): string => (control as HTMLInputElement).value;
		control.addEventListener('input', () => {
			if (isTextField(field)) drafts.set(key, typed());
		}, { signal });
		control.addEventListener('change', () => {
			if (isTextField(field)) drafts.set(key, typed());
			commitValue(field, control);
		}, { signal });
		control.addEventListener('focus', () => {
			focused = control;
		}, { signal });
		control.addEventListener('blur', () => {
			if (focused === control) focused = null;
			// A value typed and reverted needs no write; anything else still open is committed.
			const draft = drafts.get(key);
			if (draft === undefined) return;
			drafts.delete(key);
			if (isTextField(field) && draft !== valueText(field)) void track(writeValue(field, { value: draft }));
		}, { signal });
		control.addEventListener('keydown', ((event: KeyboardEvent) => {
			if (event.key === 'Enter' && !isElement(control, 'textarea')) {
				event.preventDefault();
				(control as HTMLInputElement).blur();
			}
		}) as EventListener, { signal });
	}

	function widgetWrap(field: PdfFormField, widget: WidgetRecord): HTMLElement {
		const wrap = element(doc, 'label', {
			cls: `anyview-pdf-field is-${field.kind}`,
			attr: {
				'data-interactive': '',
				'data-field': field.name,
				'data-widget': widget.objectNumber,
				title: field.alternateName ?? field.name,
			},
		});
		if (field.required) wrap.setAttribute('data-required', '');
		return wrap;
	}

	/** Rebuilds the controls of one page, or of every page. */
	function syncControls(page?: PageRef): void {
		for (const view of viewer.pageViews()) {
			if (!page || samePage(page, view.entry.ref)) clear(view.layers.widgets);
		}
		const fieldTool = viewer.tool === 'field' && canModify();
		for (const field of fields()) {
			for (const owned of fieldWidgets(field)) {
				const widget = widgetByNumber(owned.objectNumber);
				if (!widget?.page || (page && !samePage(page, widget.page))) continue;
				const record = widgetOf(widget);
				const view = viewer.view(widget.page);
				const css = viewer.boxToCss(widget.page, record.rect);
				if (record.hidden || record.invisible || !view || !css) continue;
				const wrap = widgetWrap(field, record);
				const control = controlFor(field, record, wrap);
				view.layers.widgets.appendChild(wrap);
				viewer.place(wrap, css);
				if (!control) continue;
				if (fieldTool) addWidgetHit(record, wrap);
				else wireControl(field, control);
			}
		}
	}

	// ---- field tool: create fields, move widgets -----------------------------------

	function addWidgetHit(widget: WidgetRecord, wrap: HTMLElement): void {
		wrap.classList.add('anyview-pdf-widget-hit');
		wrap.addEventListener('pointerdown', (event) => {
			if (event.button !== 0 || !widget.page) return;
			event.stopPropagation();
			event.preventDefault();
			void dragWidget(widget, event);
		}, { signal });
	}

	/** Moves one widget with the pointer; one transaction on release. */
	async function dragWidget(widget: WidgetRecord, startEvent: PointerEvent): Promise<void> {
		const ref = widget.page;
		const view = ref ? viewer.view(ref) : undefined;
		const origin = ref ? viewer.pagePointFromClient(ref, startEvent.clientX, startEvent.clientY) : null;
		if (!ref || !view || !origin) return;
		const startRect = widget.rect;
		let box = startRect;
		const preview = element(doc, 'div', { cls: 'anyview-pdf-widget-preview', parent: view.layers.widgets });
		const onMove = (event: PointerEvent): void => {
			const point = viewer.pagePointFromClient(ref, event.clientX, event.clientY);
			if (!point) return;
			box = { x: startRect.x + point.x - origin.x, y: startRect.y + point.y - origin.y, width: startRect.width, height: startRect.height };
			const css = viewer.boxToCss(ref, box);
			if (css) viewer.place(preview, css);
		};
		const onUp = (): void => {
			doc.removeEventListener('pointermove', onMove);
			preview.remove();
			if (box.x === startRect.x && box.y === startRect.y) return;
			void viewer.apply('移动表单域', 'forms', [{ type: 'forms.updateWidget', widget: widget.ref, patch: { rect: box } }]);
		};
		doc.addEventListener('pointermove', onMove, { signal });
		doc.addEventListener('pointerup', onUp, { once: true, signal });
	}

	function uniqueName(kind: NewKind): string {
		const taken = new Set(fields().map((field) => field.name));
		const base = KIND_LABELS[kind] ?? kind;
		for (let index = 1; index < 1000; index++) {
			if (!taken.has(`${base}${index}`)) return `${base}${index}`;
		}
		return `${base}${Date.now()}`;
	}

	/** One option per line; `显示名=导出值` separates the label from the exported value. */
	function parseOptions(text: string): Array<{ label: string; value: string }> {
		return text.split('\n').map((line) => line.trim()).filter(Boolean).map((line) => {
			const split = line.indexOf('=');
			return split > 0 ? { label: line.slice(0, split).trim(), value: line.slice(split + 1).trim() } : { label: line, value: line };
		});
	}

	async function createField(ref: PageRef, rect: PageBox): Promise<void> {
		const kind = newKind;
		const choice = kind === 'combobox' || kind === 'listbox';
		const answer = await viewer.services.ask({
			title: `新建${KIND_LABELS[kind]}`,
			message: '同名字段在 PDF 中是同一个字段，页面上各处会显示相同的值。名称里不要使用句点。',
			fields: [
				{ name: 'name', label: '字段名称', type: 'text', value: uniqueName(kind) },
				...(kind === 'text' ? [{ name: 'defaultValue', label: '默认值', type: 'text' as const, value: '' }] : []),
				...(choice ? [{ name: 'options', label: '选项（每行一个，可写成 显示名=导出值）', type: 'textarea' as const, value: '选项1\n选项2' }] : []),
				{ name: 'required', label: '必填', type: 'checkbox', value: false },
				{ name: 'readOnly', label: '只读', type: 'checkbox', value: false },
			],
		});
		if (!answer) return;
		const name = String(answer.name ?? '').trim();
		if (!name) return;
		if (name.includes('.')) {
			viewer.options.warn('字段名称不能包含句点');
			return;
		}
		if (fields().some((field) => field.name === name)) {
			viewer.options.warn(`已有同名字段“${name}”，没有新建`);
			return;
		}
		const options = choice ? parseOptions(String(answer.options ?? '')) : [];
		if (choice && options.length === 0) {
			viewer.options.warn('下拉框和列表框至少需要一个选项');
			return;
		}
		const draft: Record<string, unknown> = {
			kind,
			name,
			widgets: [kind === 'radio' ? { page: ref, rect, exportValue: '选项1' } : { page: ref, rect }],
		};
		if (answer.required) draft.required = true;
		if (answer.readOnly) draft.readOnly = true;
		if (kind === 'text' && String(answer.defaultValue ?? '')) draft.defaultValue = String(answer.defaultValue);
		if (choice) draft.options = options;
		await viewer.apply('新建字段', 'forms', [{ type: 'forms.create', draft: draft as unknown as PdfFieldDraft }]);
		viewer.setTool('select');
	}

	const fieldTool: ToolHandlers = {
		down({ ref, point }) {
			if (!canModify()) return;
			gesture = { ref, start: point, box: { x: point.x, y: point.y, width: 0, height: 0 }, shape: null };
		},
		move(context) {
			const g = gesture;
			if (!g || !samePage(g.ref, context.ref)) return;
			g.box = {
				x: Math.min(g.start.x, context.point.x),
				y: Math.min(g.start.y, context.point.y),
				width: Math.abs(context.point.x - g.start.x),
				height: Math.abs(context.point.y - g.start.y),
			};
			if (!g.shape) g.shape = element(doc, 'div', { cls: 'anyview-pdf-widget-preview' });
			const view = viewer.view(g.ref);
			const css = viewer.boxToCss(g.ref, g.box);
			if (!view || !css) return;
			if (g.shape.parentNode !== view.layers.widgets) view.layers.widgets.appendChild(g.shape);
			viewer.place(g.shape, css);
		},
		async up() {
			const g = gesture;
			gesture = null;
			g?.shape?.remove();
			if (!g) return;
			// A click gives a default size; a drag draws the widget's frame.
			const rect = g.box.width >= MIN_WIDGET && g.box.height >= MIN_WIDGET
				? g.box
				: { x: g.box.x, y: g.box.y, width: 160, height: 24 };
			await createField(g.ref, rect);
		},
		cancel() {
			gesture?.shape?.remove();
			gesture = null;
		},
	};
	viewer.registerTool('field', fieldTool);

	// ---- field list panel ---------------------------------------------------------

	async function patchField(field: PdfFormField, patch: Record<string, unknown>, label: string): Promise<void> {
		await viewer.apply(label, 'forms', [{ type: 'forms.update', field: field.ref, patch }]);
	}

	async function renameField(field: PdfFormField): Promise<void> {
		const answer = await viewer.services.ask({
			title: '重命名字段',
			message: '改成一个未使用的名称；与现有字段同名会合并为同一个字段。',
			fields: [{ name: 'name', label: '字段名称', type: 'text', value: field.name }],
		});
		const name = String(answer?.name ?? '').trim();
		if (!answer || !name || name === field.name) return;
		if (name.includes('.')) {
			viewer.options.warn('字段名称不能包含句点');
			return;
		}
		if (fields().some((other) => other.name === name)) {
			viewer.options.warn(`已有同名字段“${name}”，没有改名`);
			return;
		}
		await patchField(field, { name }, '重命名字段');
	}

	/** Where a radio group's next option goes: under its last option on the page, or the page's corner. */
	function nextRadioRect(field: PdfFormField, page: PageRef): PageBox {
		const onPage = fieldWidgets(field).filter((widget) => samePage(widget.page, page));
		const last = onPage.length > 0 ? widgetByNumber(onPage[onPage.length - 1]?.objectNumber ?? -1) : undefined;
		if (last?.page) {
			const rect = widgetOf(last).rect;
			return { x: rect.x, y: rect.y + rect.height + 18, width: 14, height: 14 };
		}
		return { x: 40, y: 40, width: 14, height: 14 };
	}

	async function addRadioOption(field: PdfFormField): Promise<void> {
		const first = fieldWidgets(field)[0]?.page;
		const answer = await viewer.services.ask({
			title: '为单选钮组添加选项',
			message: '新选项放在所选页上，之后可用“表单域”工具拖动。',
			fields: [
				{ name: 'exportValue', label: '导出值', type: 'text', value: `选项${fieldWidgets(field).length + 1}` },
				{ name: 'page', label: '页码', type: 'number', value: first ? viewer.pageIndexOf(first) + 1 : 1, min: 1, max: Math.max(1, viewer.pages.length), step: 1 },
			],
		});
		const value = String(answer?.exportValue ?? '').trim();
		if (!answer || !value) return;
		const page = viewer.pages[Math.max(0, Math.min(viewer.pages.length - 1, Number(answer.page) - 1))];
		if (!page) return;
		await viewer.apply('添加单选钮', 'forms', [{
			type: 'forms.addWidget',
			field: field.ref,
			placement: { page: page.ref, rect: nextRadioRect(field, page.ref), exportValue: value },
		}]);
	}

	async function deleteField(field: PdfFormField): Promise<void> {
		const ok = await viewer.services.confirm({
			title: '删除字段',
			message: `将删除“${field.name}”及其在第 ${pageNumbers(field).join('、')} 页上的全部控件，当前值一并删除。可用撤销恢复。`,
			okLabel: '删除',
			danger: true,
		});
		if (ok) await viewer.apply('删除字段', 'forms', [{ type: 'forms.delete', field: field.ref }]);
	}

	async function resetAll(): Promise<void> {
		const ok = await viewer.services.confirm({
			title: '重置表单',
			message: '所有字段恢复为文件里的默认值。可用撤销恢复。',
			okLabel: '重置',
			danger: true,
		});
		if (!ok) return;
		drafts.clear();
		await viewer.apply('重置表单', 'forms', [{ type: 'forms.reset' }]);
	}

	function fieldRow(parent: HTMLElement, field: PdfFormField): void {
		const row = element(doc, 'div', { cls: 'anyview-pdf-field-row', attr: { 'data-field-row': field.name }, parent });
		const head = element(doc, 'div', { cls: 'anyview-pdf-field-head', parent: row });
		const locate = element(doc, 'button', { cls: 'anyview-pdf-field-name', attr: { type: 'button', title: '跳到这个字段' }, parent: head });
		setText(locate, field.name);
		locate.addEventListener('click', () => {
			const first = fieldWidgets(field)[0]?.page;
			if (first) viewer.goToRef(first);
		}, { signal });
		head.appendChild(element(doc, 'span', { cls: 'anyview-pdf-field-kind', text: KIND_LABELS[field.kind] ?? field.kind }));
		const pages = pageNumbers(field);
		if (pages.length > 0) head.appendChild(element(doc, 'span', { cls: 'anyview-pdf-field-page', text: `第 ${pages.join('、')} 页` }));
		const flags = [field.required ? '必填' : '', field.readOnly ? '只读' : '', field.actions ? '含脚本' : ''].filter(Boolean);
		if (flags.length > 0) head.appendChild(element(doc, 'span', { cls: 'anyview-pdf-field-flags', text: flags.join(' · ') }));
		setText(element(doc, 'div', { cls: 'anyview-pdf-field-value', parent: row }), `当前值：${valueText(field) || '（空）'}`);
		if (!canModify()) return;
		const actions = element(doc, 'div', { cls: 'anyview-pdf-field-actions', parent: row });
		const action = (label: string, run: () => void | Promise<unknown>, active = false): void => {
			const button = element(doc, 'button', { text: label, cls: `anyview-button${active ? ' is-active' : ''}`, attr: { type: 'button' }, parent: actions });
			// Through the viewer, so a failed action is reported instead of left as an unhandled rejection.
			button.addEventListener('click', () => void viewer.run(label, async () => run()), { signal });
		};
		action('重命名', () => renameField(field));
		action('必填', () => patchField(field, { required: !field.required }, '更改必填'), field.required);
		action('只读', () => patchField(field, { readOnly: !field.readOnly }, '更改只读'), field.readOnly);
		action('清空', () => writeValue(field, emptyValue(field), '清空字段'));
		if (field.kind === 'radio') action('加选项', () => addRadioOption(field));
		action('删除', () => deleteField(field));
	}

	function buildPanel(body: HTMLElement): void {
		const all = fields();
		const scripted = viewer.forms?.formKind === 'xfa'
			|| (viewer.forms?.calculationOrder.length ?? 0) > 0
			|| all.some((field) => field.actions);
		const notice = (text: string): void => {
			element(doc, 'p', { cls: 'anyview-pdf-notice', text, parent: body });
		};
		if (all.length > 0 && !viewer.readOnly && !viewer.session.capabilities.canFillForms) {
			notice('这份文件不允许填写表单，字段以只读显示。');
		}
		if (scripted) {
			notice('此表单带有脚本、自动计算或动态结构。本编辑器不执行文档脚本：字段间的联动、格式与自动计算不会生效，请手动填写每个字段。');
		}
		if (all.some((field) => field.kind === 'signature')) {
			notice('数字签名需要专用工具并会改变文件结构，本编辑器不提供签署。用“手绘”工具画的笔迹只是普通批注，不具有数字签名的效力。');
		}
		if (all.length === 0) {
			setText(body, viewer.forms?.formKind === 'xfa' ? '这是一份 XFA 动态表单，本编辑器只显示其页面。' : '这份文件没有表单。');
		}
		if (canModify()) {
			const bar = element(doc, 'div', { cls: 'anyview-pdf-panel-actions', parent: body });
			const kind = element(doc, 'select', { cls: 'anyview-pdf-field-kind-select', attr: { 'aria-label': '新建字段类型' }, parent: bar });
			for (const option of NEW_KINDS) {
				const node = element(doc, 'option', { text: KIND_LABELS[option], attr: { value: option }, parent: kind });
				if (option === newKind) node.selected = true;
			}
			kind.addEventListener('change', () => {
				newKind = (kind.value || 'text') as NewKind;
			}, { signal });
			const create = element(doc, 'button', { text: '新建字段', cls: 'anyview-button', attr: { type: 'button' }, parent: bar });
			create.addEventListener('click', () => {
				newKind = (kind.value || 'text') as NewKind;
				viewer.setTool('field');
				viewer.setStatus('在页面上拖出字段的位置', 'busy');
			}, { signal });
		}
		if (all.length > 0 && canFill()) {
			const bar = element(doc, 'div', { cls: 'anyview-pdf-panel-actions', parent: body });
			const reset = element(doc, 'button', { text: '重置全部为默认值', cls: 'anyview-button', attr: { type: 'button' }, parent: bar });
			reset.addEventListener('click', () => void resetAll(), { signal });
		}
		const list = element(doc, 'div', { cls: 'anyview-pdf-field-list', parent: body });
		for (const field of all) fieldRow(list, field);
	}

	viewer.registerPanel('forms', buildPanel);
	viewer.onReload(() => syncControls());
	viewer.onPicture((ref) => syncControls(ref));
	viewer.onTool(() => syncControls());

	/** Writes what is still open: the control being edited first, then any value a rebuild left behind. */
	async function flush(): Promise<void> {
		if (!canFill()) return;
		const active = focused;
		focused = null;
		active?.blur();
		while (pending.size > 0) await Promise.all([...pending]);
		for (const [key, draft] of [...drafts]) {
			drafts.delete(key);
			const field = fields().find((item) => fieldKey(item.ref) === key);
			if (field && isTextField(field) && draft !== valueText(field)) await writeValue(field, { value: draft });
		}
	}

	function emptyRequired(): string[] {
		return fields().filter((field) => field.required && valueText(field).trim() === '').map((field) => field.name);
	}

	signal.addEventListener('abort', () => {
		drafts.clear();
		focused = null;
	}, { once: true });

	return { flush, emptyRequired, dispose: () => drafts.clear() };
}
