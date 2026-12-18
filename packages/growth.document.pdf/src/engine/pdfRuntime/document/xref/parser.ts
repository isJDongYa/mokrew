// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/document/xref/parser.mjs
import { canonicalPdfStreamFilterName, decodePdfStreamData } from '../../filters/pdfFilters.js';
import { pdfStreamStorageDictionary } from '../../filters/pdfEmbeddedStreamData.js';
import { parsePdfIndirectObjectAt, PdfObjectParser } from '../../syntax/objectParser/pdfObjectParser.js';
import { pdfNameValue, pdfNumberArray as numberArray, pdfNumericValue as numericValue, } from '../../syntax/pdfValueAccessors.js';
import { isPdfDict, isPdfName, isPdfStream, objectKey, } from '../../syntax/pdfValues.js';
import { decodePdfTextString } from '../../syntax/pdfTextString.js';
import { isPdfDelimiter } from '../../syntax/objectParser/pdfObjectParserChars.js';
import { PdfSyntaxError } from '../../syntax/pdfSyntaxError.js';
import { parsePdfDocumentHeader } from '../pdfDocumentHeader.js';
import { pdfExternalXrefFileLimit, pdfExternalXrefName, pdfExternalXrefRequiredCode } from '@mokrew/contracts/pdf-protection';

export interface PdfXrefOptions {
    parseBudget?: import('../pdfParseBudget.js').PdfParseBudget;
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

function decodeExternalXref(buffer, dictionary, indexArray, entryWidth, options, offset) {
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
    if (canonicalFilters.some(name => !externalXrefFilters.has(name))) {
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
    const rowCount = indexArray.reduce((total, value, index) => index % 2 ? total + value : total, 0);
    const expectedBytes = rowCount * entryWidth;
    if (rowCount > externalRowLimit || expectedBytes > pdfExternalXrefFileLimit) {
        throw new PdfSyntaxError('PDF external cross-reference stream exceeds the row budget', offset);
    }
    const files = options.externalXrefFiles;
    const input = files === undefined ? undefined : Map.prototype.get.call(files, fileName);
    if (input === undefined) throw new PdfExternalXrefRequired(fileName);
    if (!(input instanceof Uint8Array) || input.byteLength > pdfExternalXrefFileLimit) {
        throw new PdfSyntaxError('PDF cross-reference companion exceeds the input budget or is invalid', offset);
    }
    // The decoder may need room for predictor bytes before the final row count is checked.
    const read = remaining => decodePdfStreamData(Buffer.from(input),pdfStreamStorageDictionary(dictionary),{
        limits:{maxDecodedBytes:Math.min(pdfExternalXrefFileLimit,remaining)},
    });
    const data = options.parseBudget ? options.parseBudget.decode('external-xref','offset '+offset,read)
        : read(pdfExternalXrefFileLimit);
    if (data.length !== expectedBytes) {
        throw new PdfSyntaxError('PDF cross-reference companion has the wrong decoded length', offset);
    }
    return { data, fileName };
}
export function isWhitespace(char) {
    return char === '\x00' || char === '\t' || char === '\n' || char === '\f' || char === '\r' || char === ' ';
}
export function skipWhitespace(text, index) {
    while (index < text.length && isWhitespace(text[index] ?? '')) {
        index += 1;
    }
    return index;
}
export function readToken(text, index) {
    index = skipWhitespace(text, index);
    const start = index;
    // "trailer<<" is legal. PDF delimiters terminate a keyword without
    // whitespace. Leave the dictionary delimiter to the object parser.
    while (index < text.length && !isPdfDelimiter(text[index])) {
        index += 1;
    }
    return { token: text.slice(start, index), next: index };
}
export function findLatestXrefMarker(buffer, text = buffer.toString('latin1')) {
    const pattern = /(?:^|[\r\n])[\t ]*startxref[\x00\t\n\f\r ]+(\d+)[\x00\t\n\f\r ]+%%EOF(?=[\x00\t\n\f\r ]|$)/gu;
    let latest = null;
    let match;
    while ((match = pattern.exec(text)) !== null) {
        const keywordOffset = match.index + match[0].indexOf('startxref');
        const offsetStart = match.index + match[0].indexOf(match[1], match[0].indexOf('startxref') + 9);
        latest = { offset: Number(match[1]), keywordOffset, endOffset: pattern.lastIndex,
            offsetSpan: { startOffset: offsetStart, endOffset: offsetStart + match[1].length } };
    }
    return latest;
}
export function pdfOffsetFromValue(value) {
    const offset = numericValue(value);
    return offset !== null && Number.isSafeInteger(offset) && offset >= 0 ? offset : null;
}
export function parseClassicXrefSection(buffer, startOffset, source, options: PdfXrefOptions = {}) {
    if (buffer.toString('latin1',startOffset,startOffset + 4) !== 'xref') {
        return null;
    }
    const text = options.tableText?.() ?? buffer.toString('latin1');
    let cursor = startOffset + 4;
    const entries = new Map();
    while (cursor < text.length) {
        const first = readToken(text, cursor);
        cursor = first.next;
        if (first.token === 'trailer') {
            const parser = new PdfObjectParser(text, cursor);
            const trailerValue = parser.readValue();
            if (!isPdfDict(trailerValue)) {
                return null;
            }
            return { kind: 'table', source, startOffset, endOffset: parser.position(), trailer: trailerValue, entries,
                ...(parser.duplicateKeys ? {duplicateKeys:parser.duplicateKeys} : {}) };
        }
        const countToken = readToken(text, cursor);
        cursor = countToken.next;
        const startObjectNumber = unsignedXrefInteger(first.token);
        const count = unsignedXrefInteger(countToken.token);
        if (startObjectNumber === null || count === null || !Number.isSafeInteger(startObjectNumber + count)) {
            throw new PdfSyntaxError('PDF xref table has an invalid subsection header', cursor,
                cursor >= buffer.length ? 'unexpected-end' : 'invalid-syntax');
        }
        options.parseBudget?.add('xrefEntries',count,'xref-table','offset '+cursor);
        for (let index = 0; index < count; index += 1) {
            if (index % 256 === 0) options.parseBudget?.check('xref-table','offset '+cursor);
            const offsetToken = readToken(text, cursor);
            const generationToken = readToken(text, offsetToken.next);
            const flagToken = readToken(text, generationToken.next);
            cursor = flagToken.next;
            const objectNumber = startObjectNumber + index;
            const offset = unsignedXrefInteger(offsetToken.token);
            const generationNumber = unsignedXrefInteger(generationToken.token);
            if (offset === null || generationNumber === null || generationNumber > 65535
                || !['n', 'f'].includes(flagToken.token)) {
                throw new PdfSyntaxError('PDF xref table contains an invalid entry', cursor,
                    cursor >= buffer.length ? 'unexpected-end' : 'invalid-syntax');
            }
            if (flagToken.token === 'n') {
                entries.set(objectKey(objectNumber, generationNumber), {
                    kind: 'in-use',
                    objectNumber,
                    generationNumber,
                    offset,
                });
            }
            else {
                entries.set(objectKey(objectNumber, generationNumber), {
                    kind: 'free',
                    objectNumber,
                    generationNumber,
                    nextFreeObjectNumber: offset,
                });
            }
        }
    }
    throw new PdfSyntaxError('PDF xref table is missing its trailer', buffer.length, 'unexpected-end');
}
function unsignedXrefInteger(token) {
    if (!/^\d+$/u.test(token)) return null;
    const value = Number(token);
    return Number.isSafeInteger(value) ? value : null;
}
export function readXrefStreamField(data, offset, width, fallback) {
    if (width === 0) {
        return fallback;
    }
    let value = 0;
    if (offset + width > data.length) throw new RangeError('PDF xref field exceeds the decoded stream');
    for (let index = 0; index < width; index += 1) {
        value = value * 256 + data[offset + index];
        if (!Number.isSafeInteger(value)) throw new RangeError('PDF xref field exceeds the representable integer range');
    }
    return value;
}
export function parseXrefStreamSection(buffer, startOffset, source, options: PdfXrefOptions = {}) {
    const object = parsePdfIndirectObjectAt(buffer, startOffset);
    if (!object || !isPdfStream(object.value)) {
        return null;
    }
    if (!isPdfName(object.value.dict.entries.Type) || object.value.dict.entries.Type.value !== 'XRef') {
        return null;
    }
    const size = numericValue(object.value.dict.entries.Size);
    const widths = numberArray(object.value.dict.entries.W);
    if (!Number.isSafeInteger(size) || size <= 0 || !widths || widths.length !== 3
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
    const entries = new Map();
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
            throw new PdfSyntaxError('PDF xref stream has fewer entries than declared', object.value.source.dataSpan.endOffset, 'unexpected-end');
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
    return { kind: 'stream', source, startOffset, trailer: dict, entries,
        ...(object.duplicateKeys ? {duplicateKeys:object.duplicateKeys} : {}), ...(external ? { externalFile: external.fileName } : {}) };
}
export function parseXrefSection(buffer, startOffset, source, options: PdfXrefOptions = {}) {
    return parseClassicXrefSection(buffer, startOffset, source, options) ?? parseXrefStreamSection(buffer, startOffset, source, options);
}
export function parseHybridXrefStreamSection(buffer, tableSection, seenOffsets, options: PdfXrefOptions = {}) {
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
