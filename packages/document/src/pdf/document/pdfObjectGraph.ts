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
import type {
  PdfCrossReference, PdfDictValue, PdfIndirectObject, PdfObjectReference, PdfObjectReferenceIndex,
  PdfRefValue, PdfValue, PdfXrefEntry, PdfRawXrefEntry,
} from '../syntax/valueTypes.js';
import { createPdfIndirectObjectReader } from '../syntax/objectParser/pdfIndirectObjectParser.js';
import { pdfDictFromValue, pdfNameValue, resolvePdfValue } from '../syntax/pdfValueAccessors.js';
import { isPdfDict, isPdfRef, isPdfStream, objectKey } from '../syntax/pdfValues.js';
import { PdfSyntaxError } from '../syntax/pdfSyntaxError.js';
const PDF_STREAM_LENGTH_DEPTH = 64;
export function findPdfCatalog(objects: Map<string, PdfIndirectObject>, trailer: PdfDictValue) {
    const root = pdfDictFromValue(resolvePdfValue(objects, trailer.entries.Root));
    if (root) {
        return root;
    }
    for (const object of objects.values()) {
        const value = resolvePdfValue(objects, object.value);
        if (isPdfDict(value) && pdfNameValue(value.entries.Type) === 'Catalog') {
            return value;
        }
    }
    throw new Error('PDF catalog was not found');
}
function createPdfStreamLengthResolver(readObject: ReturnType<typeof createPdfIndirectObjectReader>, xref: { entries: ReadonlyMap<string, PdfRawXrefEntry> }) {
    const resolving = new Set<string>();
    const cache = new Map<string, number>();
    const resolveLength = (value: PdfValue, streamOffset: number) => {
        if (typeof value === 'number') {
            return Number.isSafeInteger(value) && value >= 0 ? value : null;
        }
        if (!isPdfRef(value)) {
            return null;
        }
        const key = objectKey(value.objectNumber, value.generationNumber);
        const cached = cache.get(key);
        if (typeof cached === 'number') {
            return cached;
        }
        const entry = xref.entries.get(key);
        if (!entry || entry.kind !== 'in-use') {
            throw new PdfSyntaxError(`PDF stream Length reference ${key} does not point to an in-use indirect object`,streamOffset);
        }
        if (entry.offset===0) throw xrefObjectError(entry,null);
        if (resolving.has(key)) {
            throw Object.assign(new PdfSyntaxError(`PDF stream Length reference cycle at ${key}`,entry.offset),
                { failure:'stream-length-cycle', references:[...resolving,key] });
        }
        if (resolving.size >= PDF_STREAM_LENGTH_DEPTH) {
            throw new PdfSyntaxError('PDF stream Length dependencies exceed the recursion limit', entry.offset, 'depth-limit');
        }
        resolving.add(key);
        try {
            const parsed = readObject(entry.offset, { resolveStreamLength: resolveLength });
            if (parsed?.objectNumber !== value.objectNumber || parsed.generationNumber !== value.generationNumber
                || typeof parsed.value !== 'number' || !Number.isSafeInteger(parsed.value) || parsed.value < 0) {
                throw new PdfSyntaxError(`PDF stream Length reference ${key} must resolve to a non-negative integer`,entry.offset);
            }
            cache.set(key, parsed.value);
            return parsed.value;
        }
        finally {
            resolving.delete(key);
        }
    };
    return resolveLength;
}
function objectSourceFromParsedObject(parsed: NonNullable<ReturnType<ReturnType<typeof createPdfIndirectObjectReader>>>, entry: Extract<PdfXrefEntry, {kind: 'in-use'}>) {
    return {
        kind: 'in-use' as const,
        objectNumber: parsed.objectNumber,
        generationNumber: parsed.generationNumber,
        revisionIndex: entry.source.revisionIndex,
        sectionIndex: entry.source.sectionIndex,
        sectionStartOffset: entry.source.sectionStartOffset,
        sectionKind: entry.source.sectionKind,
        sectionSource: entry.source.sectionSource,
        offset: entry.offset,
        objectSpan: {
            startOffset: parsed.startOffset,
            endOffset: parsed.endOffset,
        },
        ...(parsed.duplicateKeys ? {duplicateKeys:parsed.duplicateKeys} : {}),
        valueSpan: parsed.valueSpan,
        syntaxSpan: parsed.syntaxSpan,
    };
}
function xrefObjectError(entry: Extract<PdfRawXrefEntry, {kind: 'in-use'}> & Partial<Pick<PdfXrefEntry, 'source'>>, parsed?: Pick<PdfRefValue, 'objectNumber' | 'generationNumber'> | null) {
    const {objectNumber, generationNumber, offset} = entry;
    const failure = offset === 0 ? 'zero-offset' : parsed ? 'identity-mismatch' : 'missing-object';
    const actual = parsed ? {objectNumber: parsed.objectNumber, generationNumber: parsed.generationNumber} : undefined;
    const detail = actual ? 'points to object ' + actual.objectNumber + ' ' + actual.generationNumber
        : 'points to a missing indirect object';
    const message = 'PDF xref entry ' + objectNumber + ' ' + generationNumber + ' ' + detail
        + ' (declared offset ' + offset + ', ' + failure + ')';
    return Object.assign(new Error(message), {code:'pdf-xref-object', failure, objectNumber,
        generationNumber, offset, revision:entry.source?.revisionIndex, section:entry.source?.sectionIndex,
        ...(actual ? {actual} : {})});
}
export function parsePdfObjectGraphFromXref(buffer: Buffer, xref: Pick<PdfCrossReference, 'entries'>, budget?: import('./pdfParseBudget.js').PdfParseBudget) {
    const objects = new Map<string, PdfIndirectObject>();
    const objectSources = new Map<string, ReturnType<typeof objectSourceFromParsedObject>>();
    const readObject=createPdfIndirectObjectReader(buffer);
    const resolveStreamLength = createPdfStreamLengthResolver(readObject, xref);
    for (const entry of xref.entries.values()) {
        if (entry.kind !== 'in-use') {
            continue;
        }
        budget?.add('objects',1,'indirect-object',entry.objectNumber+' '+entry.generationNumber+' R');
        const parsed = readObject(entry.offset, { resolveStreamLength });
        // A header and its following comments are trivia to the object reader.
        // Byte zero must never bind an in-use entry to the first real object.
        if (!parsed || entry.offset === 0 || parsed.objectNumber !== entry.objectNumber
            || parsed.generationNumber !== entry.generationNumber) {
            throw xrefObjectError(entry, parsed);
        }
        const key = objectKey(parsed.objectNumber, parsed.generationNumber);
        objects.set(key, {
            objectNumber: parsed.objectNumber,
            generationNumber: parsed.generationNumber,
            value: parsed.value,
        });
        objectSources.set(key, objectSourceFromParsedObject(parsed, entry));
    }
    return { objects, objectSources };
}
/** Walk in-use objects replaced or retired by a later revision using their own Length references. */
export function visitSupersededPdfObjects(buffer: Buffer, xref: PdfCrossReference, visitor: (value: PdfValue) => void) {
    const readObject=createPdfIndirectObjectReader(buffer);
    const live = new Map<string, PdfRawXrefEntry>();
    const keyByNumber = new Map<number, string>();
    const seen = new Set([...xref.entries.values()].filter(({ kind }) => kind === 'in-use').map(({ offset }: {offset?: number} & {kind: string}) => offset));
    for (const revision of [...xref.revisions].reverse()) {
        const changes = new Map<number, PdfRawXrefEntry>();
        for (const section of revision.sections) {
            for (const [key,entry] of section.entries) {
                const previousKey = keyByNumber.get(entry.objectNumber);
                if (previousKey !== undefined) live.delete(previousKey);
                live.set(key,entry);
                keyByNumber.set(entry.objectNumber,key);
                changes.set(entry.objectNumber,entry);
            }
        }
        const resolveStreamLength = createPdfStreamLengthResolver(readObject,{entries:live});
        for (const entry of changes.values()) {
            if (entry.kind !== 'in-use' || seen.has(entry.offset)) continue;
            const parsed = readObject(entry.offset,{resolveStreamLength});
            if (parsed?.objectNumber !== entry.objectNumber || parsed.generationNumber !== entry.generationNumber) {
                throw new Error('The PDF contains an invalid historical cross-reference entry');
            }
            seen.add(entry.offset);
            visitor(parsed.value);
        }
    }
}
export function decryptPdfObjects(objects: Map<string, PdfIndirectObject>, decryptValue: (value: PdfValue, objectNumber: number, generationNumber: number) => PdfValue, encryptObjectKey: string | undefined) {
    if (!decryptValue) {
        return;
    }
    for (const [key, object] of objects.entries()) {
        if (key === encryptObjectKey || isPdfStream(object.value) && pdfNameValue(object.value.dict.entries.Type) === 'XRef') {
            continue;
        }
        object.value = decryptValue(object.value, object.objectNumber, object.generationNumber);
    }
}
function addObjectReference(index: PdfObjectReferenceIndex, reference: PdfObjectReference) {
    index.edges.push(reference);
    if (reference.fromKey !== null) {
        const outgoing = index.outgoing.get(reference.fromKey) ?? [];
        outgoing.push(reference);
        index.outgoing.set(reference.fromKey, outgoing);
    }
    const incoming = index.incoming.get(reference.toKey) ?? [];
    incoming.push(reference);
    index.incoming.set(reference.toKey, incoming);
    if (!reference.resolved) {
        index.unresolved.push(reference);
    }
}
function collectPdfReferences(value: PdfValue | undefined, path: string[], onReference: (to: PdfRefValue, path: string[]) => void) {
    if (typeof value === 'undefined') {
        return;
    }
    if (isPdfRef(value)) {
        onReference(value, path);
        return;
    }
    if (Array.isArray(value)) {
        value.forEach((entry, index) => collectPdfReferences(entry, [...path, String(index)], onReference));
        return;
    }
    if (isPdfStream(value)) {
        collectPdfReferences(value.dict, path, onReference);
        return;
    }
    if (isPdfDict(value)) {
        for (const [key, entry] of Object.entries(value.entries)) {
            collectPdfReferences(entry, [...path, key], onReference);
        }
    }
}
export function indexPdfObjectReferences(objects: Map<string, PdfIndirectObject>, trailer: PdfDictValue) {
    const index: PdfObjectReferenceIndex = {
        edges: [],
        outgoing: new Map<string, PdfObjectReference[]>(),
        incoming: new Map<string, PdfObjectReference[]>(),
        unresolved: [],
    };
    for (const object of objects.values()) {
        const from: PdfRefValue = {
            kind: 'ref',
            objectNumber: object.objectNumber,
            generationNumber: object.generationNumber,
        };
        const fromKey = objectKey(object.objectNumber, object.generationNumber);
        collectPdfReferences(object.value, [], (to, path) => {
            const toKey = objectKey(to.objectNumber, to.generationNumber);
            addObjectReference(index, {
                source: 'object',
                from,
                fromKey,
                to,
                toKey,
                path,
                resolved: objects.has(toKey),
            });
        });
    }
    collectPdfReferences(trailer, [], (to, path) => {
        const toKey = objectKey(to.objectNumber, to.generationNumber);
        addObjectReference(index, {
            source: 'trailer',
            from: null,
            fromKey: null,
            to,
            toKey,
            path,
            resolved: objects.has(toKey),
        });
    });
    return index;
}

export function inspectPdfReferenceCycles(index: PdfObjectReferenceIndex, limit = 256) {
    const finished = new Set<string>();
    const active = new Map<string, number>();
    const cycles: { objectRefs: string[]; closingPath: string[] }[] = [];
    const stack: {key: string; edges: IterableIterator<PdfObjectReference, void, void>}[] = [];
    const push = (key: string) => {
        active.set(key, stack.length);
        stack.push({ key, edges: (index.outgoing.get(key) ?? []).values() });
    };
    for (const [key] of index.outgoing) {
        if (finished.has(key)) continue;
        push(key);
        while (stack.length) {
            const current = stack[stack.length - 1];
            if (!current) break;
            const next = current.edges.next();
            if (next.done) {
                stack.pop();
                active.delete(current.key);
                finished.add(current.key);
                continue;
            }
            const edge = next.value;
            if (!edge.resolved || finished.has(edge.toKey)) continue;
            const start = active.get(edge.toKey);
            if (start === undefined) {
                push(edge.toKey);
                continue;
            }
            if (cycles.length === limit) return { cycles, truncated: true };
            cycles.push({
                objectRefs: [...stack.slice(start).map(frame => frame.key), edge.toKey].map(ref => ref.replace(' ', ':')),
                closingPath: edge.path,
            });
        }
    }
    return { cycles, truncated: false };
}
