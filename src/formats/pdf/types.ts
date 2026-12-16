/**
 * The engine's page space and document records, as its public entry point
 * carries them. The entry point exports the services but not every helper
 * type they mention, so those are read off the services here once, and the
 * rest of the PDF code names them instead of repeating the lookups.
 */
import type {
	Annotation,
	AnnotationRef,
	Change,
	PageRef,
	SearchMatch,
	TextLayout,
} from '@embedpdf/engine/portable';
import type { PdfDocument } from './document';

/** A point from the visible page's top-left, y down, in 1/72 inch. */
export type PagePoint = Parameters<TextLayout['charAt']>[0];
/** An axis-aligned box in page space. */
export type PageBox = SearchMatch['segments'][number]['rect'];
/** Four named corners in page space. */
export type PageQuad = SearchMatch['segments'][number]['quad'];
export type PdfFormSnapshot = Awaited<ReturnType<PdfDocument['forms']['list']>>;
export type PdfWidget = PdfFormSnapshot['widgets'][number];
export type PdfFormField = PdfFormSnapshot['fields'][number];
export type PdfFieldRef = PdfFormField['ref'];
export type PdfFieldValue = Parameters<PdfDocument['forms']['setValue']>[1];
export type PdfFormPatch = Extract<PdfChangeOp, { type: 'forms.update'; patch: unknown }>['patch'];
export type PdfAnnotationList = Awaited<ReturnType<PdfDocument['annotations']['list']>>;
export type PdfAnnotation = Annotation;
export type PdfAnnotRef = AnnotationRef;
export type PdfPageList = Awaited<ReturnType<PdfDocument['pages']['list']>>;
export type PdfPageLayout = PdfPageList['pages'][number];
export type PdfOutline = Awaited<ReturnType<PdfDocument['outline']['get']>>;
export type PdfOutlineItem = PdfOutline['items'][number];
export type PdfChange = Change;
export type PdfChangeOp = Extract<Change, { ops: unknown }>['ops'][number];
export type PdfDraft = Extract<PdfChangeOp, { type: 'annotations.create'; data: unknown }>['data'];
export type PdfPatch = Extract<PdfChangeOp, { type: 'annotations.update'; patch: unknown }>['patch'];
export type PdfFieldDraft = Extract<PdfChangeOp, { type: 'forms.create'; draft: unknown }>['draft'];
export type PdfWidgetPatch = Extract<PdfChangeOp, { type: 'forms.updateWidget'; patch: unknown }>['patch'];
export type PdfPosition = Extract<PdfChangeOp, { type: 'pages.copy'; position?: unknown }>['position'];

/** A stable key for an annotation reference: its page and its name on that page. */
export function annotKey(ref: PdfAnnotRef): string {
	return ref.kind === 'objectNumber'
		? `${ref.page.objectNumber}:o:${ref.objectNumber}`
		: `${ref.page.objectNumber}:b:${ref.baseIndex}`;
}

/** A stable key for a form field reference. */
export function fieldKey(ref: PdfFieldRef): string {
	return JSON.stringify(ref);
}

/** A field's widgets as the layers read them: where they are, and for toggles what they export. */
export type FieldWidgetEntry = { objectNumber: number; page: PageRef | null; exportValue?: string; checked?: boolean };

export function fieldWidgets(field: PdfFormField): FieldWidgetEntry[] {
	return (field as { widgets: unknown }).widgets as FieldWidgetEntry[];
}
