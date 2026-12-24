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
import type { PdfParseBudget } from '@mokrew/document/pdf/document/pdfParseBudget';
import type {
  PdfCompressedXrefEntry, PdfCrossReference, PdfIndirectObjectSource,
  PdfObjectStreamHeaderEntry,
} from '../pdfTypes.js';
import type { PdfIndirectObject, PdfStreamValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { decodePdfEmbeddedStreamData } from '../filters/pdfEmbeddedStreamData.js';
import { PdfObjectParser } from '@mokrew/document/pdf/syntax/objectParser/pdfObjectParser';
import { pdfIntegerValue, pdfNameValue, resolvePdfValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfStream, objectKey } from '@mokrew/document/pdf/syntax/pdfValues';
function groupCompressedEntriesByStream(xref: PdfCrossReference): Map<number, PdfCompressedXrefEntry[]> {
    const entriesByStream = new Map<number, PdfCompressedXrefEntry[]>();
    for (const entry of xref.entries.values()) {
        if (entry.kind !== 'compressed') {
            continue;
        }
        if (!Number.isInteger(entry.objectStreamNumber) || entry.objectStreamNumber <= 0) {
            throw new Error(`Compressed xref entry ${entry.objectNumber} 0 has an invalid object stream number`);
        }
        const entries = entriesByStream.get(entry.objectStreamNumber) ?? [];
        entries.push(entry);
        entriesByStream.set(entry.objectStreamNumber, entries);
    }
    return entriesByStream;
}
function objectStreamValue(objects: Map<string, PdfIndirectObject>, objectStreamNumber: number): PdfStreamValue {
    const object = objects.get(objectKey(objectStreamNumber, 0));
    if (!object) {
        throw new Error(`Object stream ${objectStreamNumber} referenced by compressed xref entries was not found`);
    }
    if (!isPdfStream(object.value) || pdfNameValue(resolvePdfValue(objects,object.value.dict.entries.Type)) !== 'ObjStm') {
        throw new Error(`Object ${objectStreamNumber} 0 is not an object stream`);
    }
    return object.value;
}
function parseObjectStreamHeader(objectStreamNumber: number, headerText: string, count: number): PdfObjectStreamHeaderEntry[] {
    const tokens = headerText.trim().length > 0 ? headerText.trim().split(/\s+/) : [];
    if (tokens.length !== count * 2) {
        throw new Error(`Object stream ${objectStreamNumber} header contains ${tokens.length / 2} entries but /N is ${count}`);
    }
    const entries: PdfObjectStreamHeaderEntry[] = [];
    for (let index = 0; index < tokens.length; index += 2) {
        const objectNumberToken = tokens[index] ?? '';
        const offsetToken = tokens[index + 1] ?? '';
        if (!/^\d+$/.test(objectNumberToken) || !/^\d+$/.test(offsetToken)) {
            throw new Error(`Object stream ${objectStreamNumber} header contains a non-integer object number or offset`);
        }
        const objectNumber = Number(objectNumberToken);
        const offset = Number(offsetToken);
        if (!Number.isSafeInteger(objectNumber) || objectNumber <= 0 || !Number.isSafeInteger(offset)) {
            throw new Error(`Object stream ${objectStreamNumber} header contains an out-of-range object number or offset`);
        }
        entries.push({ objectNumber, offset });
    }
    return entries;
}
function validateObjectStreamOffsets(objectStreamNumber: number, headerEntries: PdfObjectStreamHeaderEntry[], bodyLength: number): void {
    for (let index = 0; index < headerEntries.length; index += 1) {
        const current = headerEntries[index];
        const nextOffset = headerEntries[index + 1]?.offset ?? bodyLength;
        if (!current || current.offset < 0 || current.offset >= nextOffset || nextOffset > bodyLength) {
            throw new Error(`Object stream ${objectStreamNumber} offsets must be strictly increasing and inside the stream body`);
        }
    }
}
function validateCompressedXrefEntries(objectStreamNumber: number, headerEntries: PdfObjectStreamHeaderEntry[], compressedEntries: PdfCompressedXrefEntry[], first: number, containerOffset: unknown) {
    const entriesByIndex = new Map<number, PdfCompressedXrefEntry>();
    for (const entry of compressedEntries) {
        const headerEntry = headerEntries[entry.objectStreamIndex];
        const mismatch = (failure: string,message: string) => Object.assign(new Error(message),{
            code:'pdf-object-stream-index',failure,objectStreamNumber,containerOffset,
            objectNumber:entry.objectNumber,generationNumber:0,objectStreamIndex:entry.objectStreamIndex,
            sectionOffset:entry.source.sectionStartOffset,
            ...(headerEntry ? {declaredObjectNumber:headerEntry.objectNumber,decodedOffset:first+headerEntry.offset} : {}),
        });
        if (!Number.isInteger(entry.objectStreamIndex) || entry.objectStreamIndex < 0 || entry.objectStreamIndex >= headerEntries.length) {
            throw mismatch('out-of-range',`Compressed xref entry ${entry.objectNumber} 0 points outside object stream ${objectStreamNumber}`);
        }
        if (entriesByIndex.has(entry.objectStreamIndex)) {
            throw mismatch('duplicate-slot',`Object stream ${objectStreamNumber} has duplicate compressed xref entries for index ${entry.objectStreamIndex}`);
        }
        if (!headerEntry || headerEntry.objectNumber !== entry.objectNumber) {
            throw mismatch('identity-mismatch',`Compressed xref entry ${entry.objectNumber} 0 points at object stream ${objectStreamNumber} index ${entry.objectStreamIndex}, but the header contains object ${headerEntry?.objectNumber ?? 'none'}`);
        }
        entriesByIndex.set(entry.objectStreamIndex, entry);
    }
    return entriesByIndex;
}
function expandObjectStream(objects: Map<string, PdfIndirectObject>, objectSources: Map<string, PdfIndirectObjectSource>, objectStreamNumber: number, compressedEntries: PdfCompressedXrefEntry[], budget: PdfParseBudget | undefined): void {
    const stream = objectStreamValue(objects, objectStreamNumber);
    const count = pdfIntegerValue(resolvePdfValue(objects,stream.dict.entries.N));
    const first = pdfIntegerValue(resolvePdfValue(objects,stream.dict.entries.First));
    if (count === null || count <= 0) {
        throw new Error(`Object stream ${objectStreamNumber} has an invalid /N value`);
    }
    const location = objectStreamNumber+' 0 R';
    budget?.add('objects',count,'object-stream',location);
    const decoded = budget ? budget.decode('object-stream',location,(remaining: number) =>
        decodePdfEmbeddedStreamData(objects,stream,{limits:{maxDecodedBytes:Math.min(24*1024*1024,remaining)}}))
        : decodePdfEmbeddedStreamData(objects,stream);
    if (first === null || first < 0 || first > decoded.length) {
        throw new Error(`Object stream ${objectStreamNumber} has an invalid /First value`);
    }
    const headerEntries = parseObjectStreamHeader(objectStreamNumber, decoded.subarray(0, first).toString('latin1'), count);
    const body = decoded.subarray(first);
    validateObjectStreamOffsets(objectStreamNumber, headerEntries, body.length);
    // A newer revision can replace a compressed object without changing its old stream.
    const entriesByIndex = validateCompressedXrefEntries(objectStreamNumber,headerEntries,compressedEntries,
        first,sourceOffset(objectSources.get(objectKey(objectStreamNumber,0))));
    for (const [index, entry] of entriesByIndex) {
        if (index % 256 === 0) budget?.check('object-stream', location);
        const headerEntry = itemAt(headerEntries, index);
        const key = objectKey(headerEntry.objectNumber, 0);
        if (objects.has(key)) {
            throw new Error(`Compressed object ${headerEntry.objectNumber} 0 already exists outside object stream ${objectStreamNumber}`);
        }
        const nextOffset = headerEntries[index + 1]?.offset ?? body.length;
        const decodedStart = first + headerEntry.offset;
        const decodedEnd = first + nextOffset;
        const objectText = decoded.subarray(decodedStart, decodedEnd).toString('latin1');
        const parser = new PdfObjectParser(objectText, 0, { baseOffset: decodedStart });
        if (parser.eof()) {
            throw new Error(`Object stream ${objectStreamNumber} contains an empty object at index ${index}`);
        }
        const valueStart = decodedStart + parser.position();
        const value = parser.readValue();
        const valueEnd = decodedStart + parser.position();
        if (!parser.eof()) throw new Error(`Object stream ${objectStreamNumber} contains excess tokens at index ${index}`);
        objects.set(key, {
            objectNumber: headerEntry.objectNumber,
            generationNumber: 0,
            value,
        });
        objectSources.set(key, {
            kind: 'compressed',
            ...(parser.duplicateKeys ? {duplicateKeys:parser.duplicateKeys} : {}),
            objectNumber: headerEntry.objectNumber,
            generationNumber: 0,
            revisionIndex: entry.source.revisionIndex,
            sectionIndex: entry.source.sectionIndex,
            sectionStartOffset: entry.source.sectionStartOffset,
            sectionKind: entry.source.sectionKind,
            sectionSource: entry.source.sectionSource,
            objectStreamNumber,
            objectStreamGenerationNumber: 0,
            objectStreamIndex: entry.objectStreamIndex,
            decodedSpan: {
                startOffset: headerEntry.offset,
                endOffset: nextOffset,
            },
            valueSpan: { startOffset: valueStart, endOffset: valueEnd },
            syntaxSpan: { startOffset: decodedStart, endOffset: decodedEnd },
        });
    }
}
export function expandPdfObjectStreams(objects: Map<string, PdfIndirectObject>, xref: PdfCrossReference, objectSources: Map<string, PdfIndirectObjectSource>, budget?: PdfParseBudget): void {
    const entriesByStream = groupCompressedEntriesByStream(xref);
    for (const [objectStreamNumber, compressedEntries] of entriesByStream) {
        try {
            expandObjectStream(objects, objectSources, objectStreamNumber, compressedEntries, budget);
        } catch (error) {
            const source=objectSources.get(objectKey(objectStreamNumber,0));
            if (error instanceof Error && Object.isExtensible(error)) {
                Object.assign(error,{objectStreamNumber,containerOffset:sourceOffset(source)});
            }
            throw error;
        }
    }
}

export function sourceOffset(source: PdfIndirectObjectSource | undefined) {
    return source?.kind === 'in-use' ? source.offset : undefined;
}
