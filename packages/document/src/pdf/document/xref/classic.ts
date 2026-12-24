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
import type { PdfValue, PdfRawXrefEntry, PdfXrefSectionSource } from '../../syntax/valueTypes.js';
import { PdfObjectParser } from '../../syntax/objectParser/pdfObjectParser.js';
import { pdfNumericValue as numericValue } from '../../syntax/pdfValueAccessors.js';
import { isPdfDict, objectKey } from '../../syntax/pdfValues.js';
import { isPdfDelimiter } from '../../syntax/objectParser/pdfObjectParserChars.js';
import { PdfSyntaxError } from '../../syntax/pdfSyntaxError.js';
import type { PdfParseBudget } from '../pdfParseBudget.js';

type ClassicOptions = { parseBudget?: PdfParseBudget; tableText?: () => string };

export function isWhitespace(char: string) {
    return char === '\x00' || char === '\t' || char === '\n' || char === '\f' || char === '\r' || char === ' ';
}
export function skipWhitespace(text: string, index: number) {
    while (index < text.length && isWhitespace(text[index] ?? '')) {
        index += 1;
    }
    return index;
}
export function readToken(text: string, index: number) {
    index = skipWhitespace(text, index);
    const start = index;
    // "trailer<<" is legal. PDF delimiters terminate a keyword without
    // whitespace. Leave the dictionary delimiter to the object parser.
    while (index < text.length && !isPdfDelimiter(itemAt(text, index))) {
        index += 1;
    }
    return { token: text.slice(start, index), next: index };
}
export function findLatestXrefMarker(buffer: Buffer, text = buffer.toString('latin1')) {
    const pattern = /(?:^|[\r\n])[\t ]*startxref[\x00\t\n\f\r ]+(\d+)[\x00\t\n\f\r ]+%%EOF(?=[\x00\t\n\f\r ]|$)/gu;
    let latest: {
        offset: number; keywordOffset: number; endOffset: number;
        offsetSpan: { startOffset: number; endOffset: number };
    } | null = null;
    let match: RegExpExecArray | null;
    while ((match = pattern.exec(text)) !== null) {
        const keywordOffset = match.index + match[0].indexOf('startxref');
        const offsetStart = match.index + match[0].indexOf(itemAt(match, 1), match[0].indexOf('startxref') + 9);
        latest = { offset: Number(match[1]), keywordOffset, endOffset: pattern.lastIndex,
            offsetSpan: { startOffset: offsetStart, endOffset: offsetStart + itemAt(match, 1).length } };
    }
    return latest;
}
export function pdfOffsetFromValue(value: PdfValue | undefined) {
    const offset = numericValue(value);
    return offset !== null && Number.isSafeInteger(offset) && offset >= 0 ? offset : null;
}
export function parseClassicXrefSection(buffer: Buffer, startOffset: number, source: PdfXrefSectionSource, options: ClassicOptions = {}) {
    if (buffer.toString('latin1',startOffset,startOffset + 4) !== 'xref') {
        return null;
    }
    const text = options.tableText?.() ?? buffer.toString('latin1');
    let cursor = startOffset + 4;
    const entries = new Map<string, PdfRawXrefEntry>();
    while (cursor < text.length) {
        const first = readToken(text, cursor);
        cursor = first.next;
        if (first.token === 'trailer') {
            const parser = new PdfObjectParser(text, cursor);
            const trailerValue = parser.readValue();
            if (!isPdfDict(trailerValue)) {
                return null;
            }
            return { kind: 'table' as const, source, startOffset, endOffset: parser.position(), trailer: trailerValue, entries,
                ...(parser.duplicateKeys ? { duplicateKeys: parser.duplicateKeys } : {}) };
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
function unsignedXrefInteger(token: string) {
    if (!/^\d+$/u.test(token)) return null;
    const value = Number(token);
    return Number.isSafeInteger(value) ? value : null;
}
