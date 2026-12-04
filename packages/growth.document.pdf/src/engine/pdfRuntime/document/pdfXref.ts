// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/document/pdfXref.mjs
import { findLatestXrefMarker, parseClassicXrefSection, parseHybridXrefStreamSection, parseXrefSection, pdfOffsetFromValue } from './xref/parser.js';
import { buildPdfXrefRevisions, mergePdfXrefEntries } from './xref/revisions.js';
import { PdfSyntaxError } from '../syntax/pdfSyntaxError.js';
import { skipPdfTrivia } from '../syntax/objectParser/pdfStreamBoundaries.js';
import { parsePdfIndirectObjectAt } from '../syntax/objectParser/pdfObjectParser.js';
import { isPdfDict, isPdfRef, objectKey } from '../syntax/pdfValues.js';
import { pdfNameValue } from '../syntax/pdfValueAccessors.js';
import type { PdfXrefOptions } from './xref/parser.js';

export { PdfExternalXrefRequired } from './xref/parser.js';
export type { PdfXrefOptions } from './xref/parser.js';

const MAX_STARTXREF_DRIFT = 64;

function recoverLatestXrefTable(buffer, marker) {
    const start = Math.max(0, marker.offset - MAX_STARTXREF_DRIFT);
    const end = Math.min(marker.keywordOffset, marker.offset + MAX_STARTXREF_DRIFT + 4);
    const text = buffer.toString('latin1', start, end);
    const candidates = [];
    for (const match of text.matchAll(/(?:^|[\r\n])xref(?=[\t \r\n])/gu)) {
        const offset = start + match.index + match[0].lastIndexOf('xref');
        if (offset > 0 && buffer[offset - 1] !== 13 && buffer[offset - 1] !== 10) continue;
        try {
            const section = parseClassicXrefSection(buffer, offset, { kind: 'startxref' });
            if (!section || skipPdfTrivia(buffer, section.endOffset) !== marker.keywordOffset) continue;
            const root = section.trailer.entries.Root;
            if (!isPdfRef(root)) continue;
            const entry = section.entries.get(objectKey(root.objectNumber, root.generationNumber));
            if (entry?.kind !== 'in-use' || entry.offset >= offset) continue;
            const catalog = parsePdfIndirectObjectAt(buffer, entry.offset);
            if (catalog?.objectNumber !== root.objectNumber || catalog.generationNumber !== root.generationNumber ||
                !isPdfDict(catalog.value) || pdfNameValue(catalog.value.entries.Type) !== 'Catalog') continue;
            candidates.push(section);
        }
        catch {
            // A nearby keyword inside unrelated content is not a valid recovery candidate.
        }
    }
    return candidates.length === 1 ? candidates[0] : undefined;
}

export function parsePdfCrossReference(buffer, options: PdfXrefOptions = {}) {
    const marker = findLatestXrefMarker(buffer);
    if (!marker) {
        if (buffer.subarray(0, 1024).includes('%PDF-')) {
            throw new PdfSyntaxError('PDF cross-reference section or end-of-file marker was not found', buffer.length, 'unexpected-end');
        }
        return {
            trailer: { kind: 'dict', entries: {} },
            sections: [],
            revisions: [],
            entries: new Map(),
            repairs: [],
        };
    }
    const sections = [];
    const repairs = [];
    const seenOffsets = new Set();
    let nextOffset = marker.offset;
    let nextSource = { kind: 'startxref' };
    while (nextOffset !== null && !seenOffsets.has(nextOffset)) {
        if (!Number.isSafeInteger(nextOffset) || nextOffset >= buffer.length) {
            throw new PdfSyntaxError('PDF cross-reference offset exceeds available bytes', buffer.length, 'unexpected-end');
        }
        let section = parseXrefSection(buffer, nextOffset, nextSource, options);
        if (!section && nextSource.kind === 'startxref') {
            section = recoverLatestXrefTable(buffer, marker);
            if (section) repairs.push({
                kind: 'startxref-offset', declaredOffset: nextOffset, recoveredOffset: section.startOffset, span: marker.offsetSpan,
            });
        }
        if (!section) {
            throw new PdfSyntaxError('PDF cross-reference section was not found at its declared offset', nextOffset);
        }
        seenOffsets.add(nextOffset);
        seenOffsets.add(section.startOffset);
        sections.push(section);
        const hybridSection = parseHybridXrefStreamSection(buffer, section, seenOffsets, options);
        if (hybridSection) {
            sections.push(hybridSection);
        }
        const prev = pdfOffsetFromValue(section.trailer.entries.Prev);
        nextOffset = prev !== null ? prev : null;
        nextSource = prev !== null ? { kind: 'previous', fromOffset: section.startOffset } : nextSource;
    }
    const revisions = buildPdfXrefRevisions(sections);
    const entries = mergePdfXrefEntries(sections, revisions);
    return {
        trailer: sections[0]?.trailer ?? { kind: 'dict', entries: {} },
        sections,
        revisions,
        entries,
        repairs,
    };
}
