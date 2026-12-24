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
import type { PdfDictValue, PdfIndirectReadOptions } from '../valueTypes.js';
import { isPdfRef } from '../pdfValues.js';
import { PdfSyntaxError } from '../pdfSyntaxError.js';
function isWhitespaceByte(byte: number | undefined) {
    return byte === 0x00 || byte === 0x09 || byte === 0x0a || byte === 0x0c || byte === 0x0d || byte === 0x20;
}
function isKeywordBoundary(byte: number | undefined) {
    return typeof byte === 'undefined' || isWhitespaceByte(byte)
        || byte === 0x28 || byte === 0x29 || byte === 0x3c || byte === 0x3e || byte === 0x5b
        || byte === 0x5d || byte === 0x7b || byte === 0x7d || byte === 0x2f || byte === 0x25;
}
function skipPdfComment(buffer: Uint8Array, offset: number) {
    while (offset < buffer.length && buffer[offset] !== 0x0a && buffer[offset] !== 0x0d) {
        offset += 1;
    }
    return offset;
}
export function skipPdfTrivia(buffer: Uint8Array, offset: number) {
    while (offset < buffer.length) {
        const byte = buffer[offset];
        if (isWhitespaceByte(byte)) {
            offset += 1;
            continue;
        }
        if (byte === 0x25) {
            offset = skipPdfComment(buffer, offset + 1);
            continue;
        }
        break;
    }
    return offset;
}
export function matchesPdfKeyword(buffer: Buffer, offset: number, keyword: string) {
    const endOffset = offset + keyword.length;
    return (buffer.toString('latin1', offset, endOffset) === keyword
        && isKeywordBoundary(buffer[endOffset]));
}
function readStreamLineBreak(buffer: Buffer, offset: number): { lineBreak: 'CR' | 'LF' | 'CRLF'; dataStart: number } {
    const first = buffer[offset];
    const second = buffer[offset + 1];
    if (first === 0x0d && second === 0x0a) {
        return { lineBreak: 'CRLF', dataStart: offset + 2 };
    }
    if (first === 0x0d) {
        return { lineBreak: 'CR', dataStart: offset + 1 };
    }
    if (first === 0x0a) {
        return { lineBreak: 'LF', dataStart: offset + 1 };
    }
    throw new PdfSyntaxError('PDF stream keyword must be followed by a line break', offset,
        offset >= buffer.length ? 'unexpected-end' : 'invalid-syntax');
}
function skipSingleLineBreak(buffer: Buffer, offset: number) {
    const first = buffer[offset];
    const second = buffer[offset + 1];
    if (first === 0x0d && second === 0x0a) {
        return offset + 2;
    }
    if (first === 0x0d || first === 0x0a) {
        return offset + 1;
    }
    return offset;
}
function resolveStreamLength(dict: PdfDictValue, options: PdfIndirectReadOptions, streamKeywordOffset: number) {
    const lengthValue = dict.entries.Length;
    const length = typeof lengthValue === 'number'
        ? lengthValue
        : isPdfRef(lengthValue)
            ? options.resolveStreamLength?.(lengthValue, streamKeywordOffset) ?? null
            : null;
    if (length === null || !Number.isSafeInteger(length) || length < 0) {
        throw new PdfSyntaxError('PDF stream Length must resolve to a non-negative integer',streamKeywordOffset);
    }
    return length;
}
export function parsePdfStreamBoundary(buffer: Buffer, streamKeywordOffset: number, dict: PdfDictValue, options: PdfIndirectReadOptions = {}) {
    if (buffer.toString('latin1', streamKeywordOffset, streamKeywordOffset + 'stream'.length) !== 'stream') {
        throw new Error('PDF stream keyword was not found');
    }
    const streamKeywordEnd = streamKeywordOffset + 'stream'.length;
    const { lineBreak, dataStart } = readStreamLineBreak(buffer, streamKeywordEnd);
    const declaredLength = resolveStreamLength(dict, options, streamKeywordOffset);
    const dataEnd = dataStart + declaredLength;
    if (dataEnd > buffer.length) {
        throw new PdfSyntaxError('PDF stream Length exceeds available bytes', buffer.length, 'unexpected-end');
    }
    const endstreamStart = skipSingleLineBreak(buffer, dataEnd);
    if (!matchesPdfKeyword(buffer, endstreamStart, 'endstream')) {
        throw new PdfSyntaxError('PDF stream Length does not terminate before endstream', endstreamStart,
            buffer.length - endstreamStart < 'endstream'.length ? 'unexpected-end' : 'invalid-syntax');
    }
    return {
        data: buffer.subarray(dataStart, dataEnd),
        endOffset: endstreamStart + 'endstream'.length,
        source: {
            declaredLength,
            lineBreak,
            streamKeywordSpan: { startOffset: streamKeywordOffset, endOffset: streamKeywordEnd },
            dataSpan: { startOffset: dataStart, endOffset: dataEnd },
            endstreamSpan: { startOffset: endstreamStart, endOffset: endstreamStart + 'endstream'.length },
        },
    };
}
