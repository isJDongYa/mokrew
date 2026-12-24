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
import { omitUndefined } from '@mokrew/contracts/field-values';
import type { PdfIndirectReadOptions } from '../valueTypes.js';
import { PdfObjectParser } from './pdfObjectParser.js';
import { matchesPdfKeyword, parsePdfStreamBoundary, skipPdfTrivia, } from './pdfStreamBoundaries.js';
import { isPdfDict, isPdfRef } from '../pdfValues.js';
import { PdfSyntaxError } from '../pdfSyntaxError.js';
function endobjOffset(buffer: Buffer, offset: number) {
    const endOffset = skipPdfTrivia(buffer, offset);
    if (!matchesPdfKeyword(buffer, endOffset, 'endobj')) {
        throw new PdfSyntaxError('PDF indirect object must terminate with endobj', endOffset,
            buffer.length - endOffset < 'endobj'.length ? 'unexpected-end' : 'invalid-syntax');
    }
    return endOffset;
}
function readUnsignedInteger(buffer: Buffer, offset: number) {
    let end = offset;
    let value = 0;
    while (end < buffer.length) {
        const digit = buffer[end];
        if (digit === undefined || digit < 0x30 || digit > 0x39) break;
        value = value * 10 + digit - 0x30;
        if (!Number.isSafeInteger(value)) throw new PdfSyntaxError('PDF indirect-object identity is out of range', offset);
        end += 1;
    }
    return end === offset ? null : { value, end };
}
// Latin-1 has exactly one code unit per input byte. Share the same immutable
// view throughout a graph walk, including indirect stream lengths. Creating a
// new suffix for every xref entry otherwise copies quadratic amounts of data.
export function createPdfIndirectObjectReader(buffer: Buffer) {
    let text: string | undefined;
    return (offset: number,options: PdfIndirectReadOptions = {})=>readAt(buffer,offset,options,text ??= buffer.toString('latin1'));
}

export function parsePdfIndirectObjectAt(buffer: Uint8Array, offset: number, options: PdfIndirectReadOptions = {}) {
    const bytes = Buffer.isBuffer(buffer) ? buffer : Buffer.from(buffer.buffer, buffer.byteOffset, buffer.byteLength);
    return readAt(bytes,offset,options);
}
function readAt(buffer: Buffer,offset: number,options: PdfIndirectReadOptions,text?: string) {
    if (!Number.isSafeInteger(offset) || offset < 0 || offset >= buffer.length) return null;
    const first = readUnsignedInteger(buffer, skipPdfTrivia(buffer, offset));
    if (!first) return null;
    const secondStart = skipPdfTrivia(buffer, first.end);
    if (secondStart === first.end) return null;
    const second = readUnsignedInteger(buffer, secondStart);
    if (!second) return null;
    const keyword = skipPdfTrivia(buffer, second.end);
    if (keyword === second.end || !matchesPdfKeyword(buffer, keyword, 'obj')) return null;
    const objectNumber = first.value;
    const generationNumber = second.value;
    if (objectNumber <= 0 || generationNumber > 65535) {
        throw new PdfSyntaxError('PDF indirect-object identity is out of range', offset);
    }
    const contentStart = keyword + 'obj'.length;
    const valueStart = skipPdfTrivia(buffer, contentStart);
    const baseOffset=text===undefined ? valueStart : 0;
    const parser = new PdfObjectParser(text ?? buffer.toString('latin1',valueStart), valueStart-baseOffset,
        omitUndefined({ baseOffset, maxDepth: options.maxDepth, trackSource: options.trackSource }));
    const parsedValue = parser.readValue();
    const valueEnd = baseOffset + parser.position();
    const streamKeywordOffset = skipPdfTrivia(buffer, valueEnd);
    const valueSpan = { startOffset: valueStart, endOffset: valueEnd };
    const syntaxSpan = { startOffset: contentStart, endOffset: streamKeywordOffset };
    if (matchesPdfKeyword(buffer, streamKeywordOffset, 'stream')) {
        if (!isPdfDict(parsedValue)) {
            throw new Error('PDF stream object must begin with a dictionary');
        }
        let boundary: ReturnType<typeof parsePdfStreamBoundary>;
        try {
            boundary = parsePdfStreamBoundary(buffer, streamKeywordOffset, parsedValue, options);
        } catch (error) {
            // An indirect length can fail far from the stream using it. Keep
            // the original offending byte and the innermost owner together.
            if (error instanceof PdfSyntaxError && !error.streamObject) {
                const length = parsedValue.entries.Length;
                error.streamObject = { objectNumber, generationNumber, offset };
                error.message += ' in stream ' + objectNumber + ' ' + generationNumber + ' R at ' + offset;
                if (isPdfRef(length)) {
                    error.lengthRef = length;
                    error.message += ' /Length ' + length.objectNumber + ' ' + length.generationNumber + ' R';
                }
            }
            throw error;
        }
        const endOffset = endobjOffset(buffer, boundary.endOffset);
        const value = {
            kind: 'stream' as const,
            dict: parsedValue,
            data: boundary.data,
            source: {
                ...boundary.source,
                objectSpan: { startOffset: offset, endOffset: endOffset + 'endobj'.length },
                dictionarySpan: valueSpan,
            },
        };
        return {
            objectNumber,
            generationNumber,
            value,
            valueSpan,
            syntaxSpan,
            ...(parser.duplicateKeys ? {duplicateKeys:parser.duplicateKeys} : {}),
            locations: options.trackSource ? parser.sourceLocations() : undefined,
            startOffset: offset,
            endOffset: endOffset + 'endobj'.length,
        };
    }
    const endOffset = endobjOffset(buffer, valueEnd);
    return {
        objectNumber,
        generationNumber,
        value: parsedValue,
        valueSpan,
        syntaxSpan,
        ...(parser.duplicateKeys ? {duplicateKeys:parser.duplicateKeys} : {}),
        locations: options.trackSource ? parser.sourceLocations() : undefined,
        startOffset: offset,
        endOffset: endOffset + 'endobj'.length,
    };
}
