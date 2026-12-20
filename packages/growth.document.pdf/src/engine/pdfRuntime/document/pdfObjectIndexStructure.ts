// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/document/pdfObjectIndexStructure.mjs
import { pdfStructureRefKey } from './pdfDocumentStructureHelpers.js';
import { inspectPdfReferenceCycles } from '@mokrew/document/pdf/document/pdfObjectGraph';
function sourceSnapshot(ref, source) {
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
function referenceSnapshot(reference) {
    return {
        source: reference.source,
        fromRef: reference.from ? pdfStructureRefKey(reference.from) ?? undefined : undefined,
        toRef: pdfStructureRefKey(reference.to) ?? `${reference.to.objectNumber}:${reference.to.generationNumber}`,
        path: reference.path,
        resolved: reference.resolved,
    };
}
export function extractPdfObjectIndex(document) {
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
