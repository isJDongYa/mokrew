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
import { itemAt } from '@mokrew/contracts/field-values';
import type { PdfRawXrefEntry, PdfXrefRevision, PdfXrefSection } from '../../syntax/valueTypes.js';
import { parsePdfIndirectObjectAt } from '../../syntax/objectParser/pdfIndirectObjectParser.js';
import { isPdfDict } from '../../syntax/pdfValues.js';
import { pdfOffsetFromValue } from './classic.js';
function entryKeysForRevision(sections: PdfXrefSection[]) {
    const entries = new Map<number, { key: string; entry: PdfRawXrefEntry }>();
    for (const section of sections) {
        for (const [key, entry] of section.entries) {
            entries.set(entry.objectNumber, { key, entry });
        }
    }
    return Array.from(entries.values())
        .filter(({ entry }) => entry.kind === 'in-use' || entry.kind === 'compressed')
        .map(({ key }) => key);
}
// Linearized PDFs link the first-page section forward to a main xref.
// Verify the *original* length and closing startxref, including for files
// later updated incrementally. A forward /Prev alone is not evidence.
function linearizedBase(buffer: Buffer | undefined,sections: readonly PdfXrefSection[]) {
    if (!buffer || sections.length<2) return;
    const front=itemAt(sections, sections.length - 2), main=itemAt(sections, sections.length - 1);
    if (main.source.kind!=='previous' || main.source.fromOffset!==front.startOffset ||
        front.startOffset>=main.startOffset || front.startOffset>1024 ||
        main.trailer.entries.Prev!==undefined || front.trailer.entries.Prev!==main.startOffset)return;
    const preamble=buffer.toString('latin1',0,front.startOffset);
    const first=/\b\d+\s+\d+\s+obj\b/u.exec(preamble);
    if (!first || !preamble.includes('/Linearized'))return;
    let object: ReturnType<typeof parsePdfIndirectObjectAt>;
    try { object=parsePdfIndirectObjectAt(buffer,first.index); }
    catch { return; }
    if (!object || !isPdfDict(object.value))return;
    const {Linearized,L,H,N,T}=object.value.entries;
    if (typeof Linearized!=='number' || Math.floor(Linearized)!==1 || typeof L!=='number' || !Number.isSafeInteger(L) || L>buffer.length || L<=main.startOffset ||
        !Array.isArray(H) || typeof N!=='number' || !(N>0) || typeof T!=='number' || !(T>=0&&T<L))return;
    const end=buffer.toString('latin1',Math.max(main.startOffset,L-1024),L);
    const footer=/[\r\n]startxref\s+(\d+)\s+%%EOF[\0\t\n\f\r ]*$/u.exec(end);
    if (footer && Number(footer[1])===front.startOffset)return front;
    return undefined;
}
export function buildPdfXrefRevisions(sections: PdfXrefSection[],buffer: Buffer | undefined = undefined) {
    const linearized=linearizedBase(buffer,sections);
    const revisions: PdfXrefRevision[] = [];
    let sectionIndex = 0;
    while (sectionIndex < sections.length) {
        const section = sections[sectionIndex];
        if (!section) {
            break;
        }
        const revisionSections = [section];
        let nextSectionIndex = sectionIndex + 1;
        while (nextSectionIndex < sections.length) {
            const nextSection = sections[nextSectionIndex];
            if (!nextSection
                || nextSection.source.kind !== 'hybrid-reference'
                || nextSection.source.tableOffset !== section.startOffset) {
                break;
            }
            revisionSections.push(nextSection);
            nextSectionIndex += 1;
        }
        if (section===linearized) {
            revisionSections.push(itemAt(sections, nextSectionIndex++));
        }
        revisions.push({
            index: revisions.length,
            startOffset: section.startOffset,
            previousOffset: section===linearized?null:pdfOffsetFromValue(section.trailer.entries.Prev),
            ...(section===linearized?{linearized:true}:{}),
            trailer: section.trailer,
            sections: revisionSections,
            entryKeys: entryKeysForRevision(section===linearized ? revisionSections.slice().reverse() : revisionSections),
        });
        sectionIndex = nextSectionIndex;
    }
    return revisions;
}
function sourcedXrefEntry(entry: PdfRawXrefEntry, revisionIndex: number, sectionIndex: number, section: PdfXrefSection) {
    return {
        ...entry,
        source: {
            revisionIndex,
            sectionIndex,
            sectionStartOffset: section.startOffset,
            sectionKind: section.kind,
            sectionSource: section.source,
        },
    };
}
export function mergePdfXrefEntries(sections: PdfXrefSection[], revisions: Pick<PdfXrefRevision, 'index' | 'sections' | 'linearized'>[]) {
    const entries = new Map<string, ReturnType<typeof sourcedXrefEntry>>();
    const selectedNumbers = new Set<number>();
    const sectionIndexes = new Map<PdfXrefSection, number>();
    sections.forEach((section, sectionIndex) => sectionIndexes.set(section, sectionIndex));
    for (const revision of revisions) {
        const revisionEntries = new Map<number, {key: string; entry: PdfRawXrefEntry; section: PdfXrefSection; sectionIndex: number}>();
        for (const section of (revision.linearized ? revision.sections.slice().reverse() : revision.sections)) {
            const sectionIndex = sectionIndexes.get(section);
            if (typeof sectionIndex !== 'number') {
                continue;
            }
            for (const [key, entry] of section.entries) {
                revisionEntries.set(entry.objectNumber, { key, entry, section, sectionIndex });
            }
        }
        for (const [objectNumber, { key, entry, section, sectionIndex }] of revisionEntries) {
            if (!selectedNumbers.has(objectNumber)) {
                selectedNumbers.add(objectNumber);
                entries.set(key, sourcedXrefEntry(entry, revision.index, sectionIndex, section));
            }
        }
    }
    return entries;
}
