/**
 * What a PDF candidate needs for verification that must not be written down.
 *
 * A candidate is plain data and may be kept in the recovery store, so the
 * opening secret of an encrypted file never goes into it. It is held beside
 * it, in memory only, for as long as the candidate object lives.
 */
import type { Candidate } from '../../core/contracts';

type PdfCandidateContext = {
	/** The secret that opened the file, for reading an encrypted candidate back. */
	secret?: string;
};

const contexts = new WeakMap<Candidate, PdfCandidateContext>();

export function attachPdfCandidateContext(candidate: Candidate, context: PdfCandidateContext): void {
	contexts.set(candidate, context);
}

export function pdfCandidateContext(candidate: Candidate): PdfCandidateContext | undefined {
	return contexts.get(candidate);
}
