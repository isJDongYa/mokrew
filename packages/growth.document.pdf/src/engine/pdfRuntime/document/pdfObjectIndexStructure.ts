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
import type { PdfDocumentObjectIndexSnapshot, PdfObjectReferenceSnapshot, PdfObjectSourceSnapshot } from '../pdfTypes.js';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import { pdfStructureRefKey } from './pdfDocumentStructureHelpers.js';
import { inspectPdfReferenceCycles } from '@mokrew/document/pdf/document/pdfObjectGraph';
function sourceSnapshot(ref: string, source: PdfDocumentModel['objectSources'] extends Map<string, infer T> ? T : never): PdfObjectSourceSnapshot {
    const base = {
        ref,
        kind: source.kind,
        objectNumber: source.objectNumber,
        generationNumber: source.generationNumber,
        revisionIndex: source.revisionIndex,
        sectionIndex: source.sectionIndex,
        sectionStartOffset: source.sectionStartOffset,
        sectionKind: source.sectionKind,
        valueSpan: source.valueSpan,
    };
    if (source.kind === 'compressed') {
        return {
            ...base,
            kind: 'compressed',
            objectStreamRef: `${source.objectStreamNumber}:0`,
            objectStreamIndex: source.objectStreamIndex,
            decodedSpan: source.decodedSpan,
        };
    }
    return {
        ...base,
        kind: 'in-use',
        offset: source.offset,
        span: source.objectSpan,
    };
}
function referenceSnapshot(reference: PdfDocumentModel['objectReferences']['edges'][number]): PdfObjectReferenceSnapshot {
    return {
        source: reference.source,
        fromRef: reference.from ? pdfStructureRefKey(reference.from) ?? undefined : undefined,
        toRef: pdfStructureRefKey(reference.to) ?? `${reference.to.objectNumber}:${reference.to.generationNumber}`,
        path: reference.path,
        resolved: reference.resolved,
    };
}
export function extractPdfObjectIndex(document: PdfDocumentModel): PdfDocumentObjectIndexSnapshot {
    const sources = Array.from(document.objectSources.entries())
        .map(([ref, source]) => sourceSnapshot(ref.replace(' ', ':'), source))
        .sort((a, b) => a.objectNumber - b.objectNumber || a.generationNumber - b.generationNumber);
    const references = document.objectReferences.edges.map(referenceSnapshot);
    return {
        sources,
        references,
        unresolvedReferences: references.filter((reference) => !reference.resolved),
        referenceCycles: inspectPdfReferenceCycles(document.objectReferences),
    };
}
