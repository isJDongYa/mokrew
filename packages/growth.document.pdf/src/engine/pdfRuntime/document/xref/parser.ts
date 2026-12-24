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
import type { PdfRawXrefEntry, PdfXrefSection, PdfXrefSectionSource } from '../../pdfTypes.js';
import type { PdfDictValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { canonicalPdfStreamFilterName, decodePdfStreamData } from '../../filters/pdfFilters.js';
import { pdfStreamStorageDictionary } from '../../filters/pdfEmbeddedStreamData.js';
import { parsePdfIndirectObjectAt } from '@mokrew/document/pdf/syntax/objectParser/pdfIndirectObjectParser';
import { pdfNameValue, pdfNumberArray as numberArray, pdfNumericValue as numericValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfDict, isPdfName, isPdfStream, objectKey, } from '@mokrew/document/pdf/syntax/pdfValues';
import { decodePdfTextString } from '@mokrew/document/pdf/syntax/pdfTextString';
import { PdfSyntaxError } from '@mokrew/document/pdf/syntax/pdfSyntaxError';
import { parsePdfDocumentHeader } from '@mokrew/document/pdf/document/pdfVersion';
import { pdfExternalXrefFileLimit, pdfExternalXrefName, pdfExternalXrefRequiredCode } from '@mokrew/contracts/pdf-protection';
import { parseClassicXrefSection, pdfOffsetFromValue } from '@mokrew/document/pdf/document/xref/classic';


export interface PdfXrefOptions {
    parseBudget?: import('@mokrew/document/pdf/document/pdfParseBudget').PdfParseBudget;
    tableText?: () => string;
    /** Bytes independently supplied by the caller, keyed by the exact relative basename. */
    externalXrefFiles?: ReadonlyMap<string, Uint8Array>;
}

export class PdfExternalXrefRequired extends Error {
    readonly code = pdfExternalXrefRequiredCode;

    constructor(readonly fileName: string) {
        super(`PDF cross-reference stream requires an explicitly supplied companion file: ${fileName}`);
        this.name = 'PdfExternalXrefRequired';
    }
}

const externalRowLimit = 1_000_000;
const externalXrefFilters = new Set(['ASCIIHexDecode', 'ASCII85Decode', 'FlateDecode', 'LZWDecode', 'RunLengthDecode']);
const predictorKeys = new Set(['Predictor', 'Colors', 'BitsPerComponent', 'Columns']);

function decodeExternalXref(buffer: Buffer, dictionary: PdfDictValue, indexArray: number[], entryWidth: number, options: PdfXrefOptions, offset: number) {
    if (!/^1\.[5-7]$/u.test(parsePdfDocumentHeader(buffer).version)) {
        throw new PdfSyntaxError('External cross-reference streams require a PDF 1.5 to 1.7 header', offset);
    }
    const { F: file, FFilter: filters, FDecodeParms: params } = dictionary.entries;
    // Both permitted representations bind one caller-supplied basename.
    // Reject conflicting names and remote or embedded data sources before lookup.
    const spec=isPdfDict(file)?file.entries:undefined;
    const fileName=spec?spec.F:file;
    if (spec && (spec.Type!=null && pdfNameValue(spec.Type)!=='Filespec' ||
        ['FS','EF','RF','DOS','Mac','Unix'].some(k=>spec[k]!=null) ||
        spec.UF!=null && (typeof spec.UF!=='string' || decodePdfTextString(spec.UF)!==fileName))) {
        throw new PdfSyntaxError('PDF cross-reference companion must be a direct relative file name', offset);
    }
    if (typeof fileName !== 'string' || !pdfExternalXrefName.test(fileName)) {
        throw new PdfSyntaxError('PDF cross-reference companion must be a direct relative file name', offset);
    }
    const filterNames = (Array.isArray(filters) ? filters : filters == null ? [] : [filters]).map(pdfNameValue);
    const canonicalFilters = filterNames.map(name => name && canonicalPdfStreamFilterName(name));
    if (canonicalFilters.some(name => !name || !externalXrefFilters.has(name))) {
        throw new PdfSyntaxError('PDF external cross-reference stream requires direct lossless file filters', offset);
    }
    const parameterList = Array.isArray(params) ? params : params == null ? [] : [params];
    if (Array.isArray(filters) && !filters.length ||
        params!=null && (Array.isArray(filters)!==Array.isArray(params) || parameterList.length!==canonicalFilters.length) ||
        parameterList.some((item, index) => {
        if (item === null) return false;
        const filter = canonicalFilters[index];
        return !isPdfDict(item) || Object.entries(item.entries).some(([key, value]) =>
            !Number.isSafeInteger(value) || !(key === 'EarlyChange' && filter === 'LZWDecode'
                || predictorKeys.has(key) && (filter === 'FlateDecode' || filter === 'LZWDecode')));
    })) {
        throw new PdfSyntaxError('PDF cross-reference file filter parameters must be direct and match their filters', offset);
    }
    const rowCount = indexArray.reduce((total, value, index: number) => index % 2 ? total + value : total, 0);
    const expectedBytes = rowCount * entryWidth;
    if (rowCount > externalRowLimit || expectedBytes > pdfExternalXrefFileLimit) {
        throw new PdfSyntaxError('PDF external cross-reference stream exceeds the row budget', offset);
    }
    const files = options.externalXrefFiles;
    const readCompanion: (this: ReadonlyMap<string, Uint8Array>, key: string) => Uint8Array | undefined = Map.prototype.get;
    const input = files === undefined ? undefined : readCompanion.call(files, fileName);
    if (input === undefined) throw new PdfExternalXrefRequired(fileName);
    if (!(input instanceof Uint8Array) || input.byteLength > pdfExternalXrefFileLimit) {
        throw new PdfSyntaxError('PDF cross-reference companion exceeds the input budget or is invalid', offset);
    }
    // The decoder may need room for predictor bytes before the final row count is checked.
    const read = (remaining: number) => decodePdfStreamData(Buffer.from(input),pdfStreamStorageDictionary(dictionary),{
        limits:{maxDecodedBytes:Math.min(pdfExternalXrefFileLimit,remaining)},
    });
    const data = options.parseBudget ? options.parseBudget.decode('external-xref','offset '+offset,read)
        : read(pdfExternalXrefFileLimit);
    if (data.length !== expectedBytes) {
        throw new PdfSyntaxError('PDF cross-reference companion has the wrong decoded length', offset);
    }
    return { data, fileName };
}
export function readXrefStreamField(data: Buffer, offset: number, width: number, fallback: number): number {
    if (width === 0) {
        return fallback;
    }
    let value = 0;
    if (offset + width > data.length) throw new RangeError('PDF xref field exceeds the decoded stream');
    for (let index = 0; index < width; index += 1) {
        value = value * 256 + itemAt(data, offset + index);
        if (!Number.isSafeInteger(value)) throw new RangeError('PDF xref field exceeds the representable integer range');
    }
    return value;
}
export function parseXrefStreamSection(buffer: Buffer, startOffset: number, source: PdfXrefSectionSource, options: PdfXrefOptions = {}): PdfXrefSection | null {
    const object = parsePdfIndirectObjectAt(buffer, startOffset);
    if (!object || !isPdfStream(object.value)) {
        return null;
    }
    if (!isPdfName(object.value.dict.entries.Type) || object.value.dict.entries.Type.value !== 'XRef') {
        return null;
    }
    const size = numericValue(object.value.dict.entries.Size);
    const widths = numberArray(object.value.dict.entries.W);
    if (size == null || !Number.isSafeInteger(size) || size <= 0 || !widths || widths.length !== 3
        || widths.some(width => !Number.isSafeInteger(width) || width < 0)) {
        throw new PdfSyntaxError('PDF xref stream has invalid Size or W values', startOffset);
    }
    const { dict, data } = object.value;
    const hasExternalFile = dict.entries.F != null;
    const parsedIndex = numberArray(dict.entries.Index);
    const indexArray = parsedIndex ?? [0, size];
    const entryWidth = (widths[0] ?? 0) + (widths[1] ?? 0) + (widths[2] ?? 0);
    if (!Number.isSafeInteger(entryWidth) || entryWidth <= 0) {
        throw new PdfSyntaxError('PDF xref stream entry width is invalid', startOffset);
    }
    // Only an omitted Index defaults to [0 Size]. An explicit malformed
    // Index must not quietly expose superseded objects from a prior revision.
    if ((dict.entries.Index != null && parsedIndex === null)
        || indexArray.length === 0 || indexArray.length % 2 !== 0
        || indexArray.some(value => !Number.isSafeInteger(value) || value < 0)) {
        throw new PdfSyntaxError('PDF xref stream Index must contain integer pairs', startOffset);
    }
    const external = hasExternalFile && decodeExternalXref(buffer, dict, indexArray, entryWidth, options, startOffset);
    const decoded = external ? external.data : options.parseBudget ?
        options.parseBudget.decode('xref-stream','offset '+startOffset,remaining =>
            decodePdfStreamData(data,dict,{limits:{maxDecodedBytes:Math.min(256*1024*1024,remaining)}}))
        : decodePdfStreamData(data,dict);
    const entries = new Map<string, PdfRawXrefEntry>();
    let dataOffset = 0;
    let previousEnd = 0;
    for (let indexOffset = 0; indexOffset < indexArray.length; indexOffset += 2) {
        const startObjectNumber = indexArray[indexOffset] ?? 0;
        const count = indexArray[indexOffset + 1] ?? 0;
        const end = startObjectNumber + count;
        if (startObjectNumber < previousEnd || end > size) {
            throw new PdfSyntaxError('PDF xref stream Index overlaps or exceeds Size', startOffset);
        }
        previousEnd = end;
        if (count > Math.floor((decoded.length - dataOffset) / entryWidth)) {
            throw new PdfSyntaxError('PDF xref stream has fewer entries than declared', object.value.source?.dataSpan.endOffset ?? startOffset, 'unexpected-end');
        }
        options.parseBudget?.add('xrefEntries',count,'xref-stream','offset '+startOffset);
        for (let entryIndex = 0; entryIndex < count; entryIndex += 1) {
            if (entryIndex % 256 === 0) options.parseBudget?.check('xref-stream','offset '+startOffset);
            const type = readXrefStreamField(decoded, dataOffset, widths[0] ?? 0, 1);
            const field1 = readXrefStreamField(decoded, dataOffset + (widths[0] ?? 0), widths[1] ?? 0, 0);
            const field2 = readXrefStreamField(decoded, dataOffset + (widths[0] ?? 0) + (widths[1] ?? 0), widths[2] ?? 0, 0);
            const objectNumber = startObjectNumber + entryIndex;
            if (type === 0) {
                entries.set(objectKey(objectNumber, field2), {
                    kind: 'free',
                    objectNumber,
                    generationNumber: field2,
                    nextFreeObjectNumber: field1,
                });
            }
            else if (type === 1) {
                entries.set(objectKey(objectNumber, field2), {
                    kind: 'in-use',
                    objectNumber,
                    generationNumber: field2,
                    offset: field1,
                });
            }
            else if (type === 2) {
                entries.set(objectKey(objectNumber, 0), {
                    kind: 'compressed',
                    objectNumber,
                    generationNumber: 0,
                    objectStreamNumber: field1,
                    objectStreamIndex: field2,
                });
            }
            else {
                entries.set(objectKey(objectNumber, 0), {
                    kind: 'unknown', objectNumber, generationNumber: 0, type,
                });
            }
            dataOffset += entryWidth;
        }
    }
    return { kind: 'stream' as const, source, startOffset, trailer: dict, entries,
        ...(object.duplicateKeys ? {duplicateKeys:object.duplicateKeys} : {}), ...(external ? { externalFile: external.fileName } : {}) };
}
export function parseXrefSection(buffer: Buffer, startOffset: number, source: PdfXrefSectionSource, options: PdfXrefOptions = {}): PdfXrefSection | null {
    return parseClassicXrefSection(buffer, startOffset, source, options) ?? parseXrefStreamSection(buffer, startOffset, source, options);
}
export function parseHybridXrefStreamSection(buffer: Buffer, tableSection: PdfXrefSection, seenOffsets: Set<number>, options: PdfXrefOptions = {}): PdfXrefSection | null {
    if (tableSection.kind !== 'table') {
        return null;
    }
    const streamOffset = pdfOffsetFromValue(tableSection.trailer.entries.XRefStm);
    if (streamOffset === null) {
        return null;
    }
    if (seenOffsets.has(streamOffset)) {
        return null;
    }
    options.parseBudget?.add('sections',1,'hybrid-xref','offset '+streamOffset);
    seenOffsets.add(streamOffset);
    const section = parseXrefStreamSection(buffer, streamOffset, {
        kind: 'hybrid-reference',
        tableOffset: tableSection.startOffset,
    }, options);
    if (!section) {
        throw new Error(`Hybrid-reference xref stream was not found at offset ${streamOffset}`);
    }
    return section;
}
