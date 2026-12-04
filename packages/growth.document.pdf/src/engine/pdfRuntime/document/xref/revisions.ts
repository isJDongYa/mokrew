// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/document/xref/revisions.mjs
import { pdfOffsetFromValue } from './parser.js';
function entryKeysForRevision(sections) {
    const entries = new Map();
    for (const section of sections) {
        for (const [key, entry] of section.entries) {
            entries.set(entry.objectNumber, { key, entry });
        }
    }
    return Array.from(entries.values())
        .filter(({ entry }) => entry.kind === 'in-use' || entry.kind === 'compressed')
        .map(({ key }) => key);
}
export function buildPdfXrefRevisions(sections) {
    const revisions = [];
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
        revisions.push({
            index: revisions.length,
            startOffset: section.startOffset,
            previousOffset: pdfOffsetFromValue(section.trailer.entries.Prev),
            trailer: section.trailer,
            sections: revisionSections,
            entryKeys: entryKeysForRevision(revisionSections),
        });
        sectionIndex = nextSectionIndex;
    }
    return revisions;
}
function sourcedXrefEntry(entry, revisionIndex, sectionIndex, section) {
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
export function mergePdfXrefEntries(sections, revisions) {
    const entries = new Map();
    const selectedNumbers = new Set();
    const sectionIndexes = new Map();
    sections.forEach((section, sectionIndex) => sectionIndexes.set(section, sectionIndex));
    for (const revision of revisions) {
        const revisionEntries = new Map();
        for (const section of revision.sections) {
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
