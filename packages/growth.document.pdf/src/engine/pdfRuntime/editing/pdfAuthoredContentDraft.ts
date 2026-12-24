/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
import { parsePdfContentStreamAst } from '../content/pdfContentStream.js';
import { createPdfAuthoredContentStreamAst } from '../document/pdfDocumentAst.js';
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { objectKey } from '@mokrew/document/pdf/syntax/pdfValues';

type EntryDictionary = import('@mokrew/document/pdf/syntax/pdfValues').PdfDictValue['entries'];
type Reference = { objectNumber: number; generationNumber: number };
type StreamDraft = import('@mokrew/document/pdf/syntax/pdfValues').PdfStreamValue;
type ContentAst = ReturnType<typeof createPdfAuthoredContentStreamAst>;
type Operations = Parameters<typeof createPdfAuthoredContentStreamAst>[2];
type Mutation = {
    objects?: readonly {ref: Reference; value: unknown}[];
    contentStreams?: readonly {ref: Reference; ast: ContentAst}[];
};

const authoredDrafts = new WeakMap<object, Operations>();

/** These are native drawing instructions sourced from a Mokrew appearance or layout generator. */
export function pdfAuthoredContentDraft(program: string | Operations, entries: EntryDictionary = {}): StreamDraft {
    if (typeof program === 'string') {
        const parsed = parsePdfContentStreamAst(program);
        if (parsed.trailingOperandCount) throw new Error('Generated PDF content ends with unconsumed operands');
        program = parsed.nodes.map(({ operator, operands }) => ({ operator, operands }));
    }
    const stream: StreamDraft = { kind: 'stream', dict: { kind: 'dict', entries }, data: Buffer.alloc(0) };
    authoredDrafts.set(stream, program);
    return stream;
}

export function wrapPdfAuthoredContentDraft(
    stream: StreamDraft, start: Operations, end: Operations, entries: EntryDictionary,
): StreamDraft {
    const operations = authoredDrafts.get(stream);
    if (!operations) throw new Error('Expected generated PDF drawing operations');
    return pdfAuthoredContentDraft([...start, ...operations, ...end], entries);
}

export function copyPdfContentDraft(stream: StreamDraft, entries: EntryDictionary): StreamDraft {
    const draft: StreamDraft = { ...stream, dict: { kind: 'dict', entries } };
    const operations = authoredDrafts.get(stream);
    if (operations) authoredDrafts.set(draft, operations);
    return draft;
}

export function stagePdfAuthoredContentDrafts<T extends Mutation>(model: PdfDocumentModel, mutation: T): T {
    const contentStreams = [...(mutation.contentStreams ?? [])];
    const authored = new Set(contentStreams.map(({ ref }) => objectKey(ref.objectNumber, ref.generationNumber)));
    for (const { ref, value } of mutation.objects ?? []) {
        if (!value || typeof value !== 'object' || authored.has(objectKey(ref.objectNumber, ref.generationNumber))) continue;
        const operations = authoredDrafts.get(value);
        if (operations) contentStreams.push({ ref, ast: createPdfAuthoredContentStreamAst(model, ref, operations) });
    }
    return contentStreams.length === (mutation.contentStreams?.length ?? 0) ? mutation : { ...mutation, contentStreams };
}
