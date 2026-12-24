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
import { optionalField, isObject } from '@mokrew/contracts/field-values';
import type { PdfCrossReference, PdfXrefEntry, PdfXrefSection, PdfXrefSectionSource } from '../pdfTypes.js';
import { parseHybridXrefStreamSection, parseXrefSection } from './xref/parser.js';
import { findLatestXrefMarker, parseClassicXrefSection, pdfOffsetFromValue } from '@mokrew/document/pdf/document/xref/classic';
import { buildPdfXrefRevisions, mergePdfXrefEntries } from '@mokrew/document/pdf/document/xref/revisions';
import { PdfSyntaxError } from '@mokrew/document/pdf/syntax/pdfSyntaxError';
import { skipPdfTrivia } from '@mokrew/document/pdf/syntax/objectParser/pdfStreamBoundaries';
import { parsePdfIndirectObjectAt } from '@mokrew/document/pdf/syntax/objectParser/pdfIndirectObjectParser';
import { isPdfDict, isPdfRef, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import type { PdfXrefOptions } from './xref/parser.js';

export { PdfExternalXrefRequired } from './xref/parser.js';
export type { PdfXrefOptions } from './xref/parser.js';

const MAX_STARTXREF_DRIFT = 64;

function recoverLatestXrefTable(buffer: Buffer, marker: NonNullable<ReturnType<typeof findLatestXrefMarker>>, options: PdfXrefOptions) {
    const start = Math.max(0, marker.offset - MAX_STARTXREF_DRIFT);
    const end = Math.min(marker.keywordOffset, marker.offset + MAX_STARTXREF_DRIFT + 4);
    const text = buffer.toString('latin1', start, end);
    const candidates: PdfXrefSection[] = [];
    for (const match of text.matchAll(/(?:^|[\r\n])xref(?=[\t \r\n])/gu)) {
        const offset = start + match.index + match[0].lastIndexOf('xref');
        if (offset > 0 && buffer[offset - 1] !== 13 && buffer[offset - 1] !== 10) continue;
        try {
            options.parseBudget?.add('sections',1,'xref-recovery','offset '+offset);
            const section = parseClassicXrefSection(buffer, offset, { kind: 'startxref' }, options);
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
        catch (error) {
            if (isObject(error) && (error.code==='PDF_PARSE_LIMIT' || error.code==='PDF_PARSE_CANCELLED')) throw error;
            // A nearby keyword inside unrelated content is not a valid recovery candidate.
        }
    }
    return candidates.length === 1 ? candidates[0] : undefined;
}

export function parsePdfCrossReference(buffer: Buffer, options: PdfXrefOptions = {}): PdfCrossReference {
    const text = buffer.toString('latin1');
    options = {...options,tableText:()=>text};
    const marker = findLatestXrefMarker(buffer,text);
    if (!marker) {
        if (buffer.subarray(0, 1024).includes('%PDF-')) {
            throw new PdfSyntaxError('PDF cross-reference section or end-of-file marker was not found', buffer.length, 'unexpected-end');
        }
        return {
            trailer: { kind: 'dict' as const, entries: {} },
            sections: [],
            revisions: [],
            entries: new Map<string, PdfXrefEntry>(),
            repairs: [],
        };
    }
    const sections: PdfXrefSection[] = [];
    const repairs: { kind:'startxref-offset'; declaredOffset:number; recoveredOffset:number; span:typeof marker.offsetSpan }[] = [];
    const seenOffsets = new Set<number>();
    let nextOffset: number | null = marker.offset;
    let nextSource: PdfXrefSectionSource = { kind: 'startxref' };
    while (nextOffset !== null && !seenOffsets.has(nextOffset)) {
        if (!Number.isSafeInteger(nextOffset) || nextOffset >= buffer.length) {
            throw new PdfSyntaxError('PDF cross-reference offset exceeds available bytes', buffer.length, 'unexpected-end');
        }
        options.parseBudget?.add('sections',1,'xref','offset '+nextOffset);
        let section = parseXrefSection(buffer, nextOffset, nextSource, options);
        if (!section && nextSource.kind === 'startxref') {
            section = recoverLatestXrefTable(buffer, marker, options) ?? null;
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
        nextOffset = prev;
        nextSource = prev !== null ? { kind: 'previous', fromOffset: section.startOffset } : nextSource;
    }
    if (nextOffset!==null && nextSource.kind === 'previous') {
        const lastTrustedOffset = nextSource.fromOffset;
        throw Object.assign(new PdfSyntaxError('PDF cross-reference Prev cycle at offset '+nextOffset
            +' from section '+lastTrustedOffset,nextOffset),
            {failure:'prev-cycle',lastTrustedOffset,sectionCount:sections.length});
    }
    const trailing=skipPdfTrivia(buffer,marker.endOffset);
    const ending={
        keywordOffset:marker.keywordOffset,endOffset:marker.endOffset,declaredOffset:marker.offset,
        ...optionalField('selectedOffset', sections[0]?.startOffset),tailBytes:buffer.length-marker.endOffset,
        ...(trailing < buffer.length ? {incompleteAt:trailing} : {}),
    };
    const revisions = buildPdfXrefRevisions(sections,buffer);
    const entries = mergePdfXrefEntries(sections, revisions);
    return {
        trailer: sections[0]?.trailer ?? { kind: 'dict' as const, entries: {} },
        sections,
        revisions,
        entries,
        ending,
        repairs,
    };
}
