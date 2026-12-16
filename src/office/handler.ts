/**
 * Community-edition Office handler entry. The legacy full-edition handler is
 * kept apart (legacy-handler.ts) and is never imported by the community build.
 */
export { ReadOnlyOfficeHandler as OfficeHandler, type ReadOnlyOfficeKind } from './readonly/handler';
