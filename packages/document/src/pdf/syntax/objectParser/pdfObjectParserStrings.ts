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
import { isPdfDelimiter, isPdfWhitespace } from './pdfObjectParserChars.js';
import { PdfSyntaxError } from '../pdfSyntaxError.js';
export function readPdfLiteralString(text: string, index: number, baseOffset = 0) {
    let cursor = index + 1;
    let depth = 1;
    let output = '';
    while (cursor < text.length && depth > 0) {
        const char = text[cursor++];
        if (char === '\\') {
            const escaped = text[cursor++];
            if (escaped && /[0-7]/.test(escaped)) {
                let octal = escaped;
                for (let count = 0; count < 2 && /[0-7]/.test(text[cursor] ?? ''); count += 1) {
                    octal += text[cursor++];
                }
                output += String.fromCharCode(Number.parseInt(octal, 8) & 0xff);
                continue;
            }
            if (escaped === 'n')
                output += '\n';
            else if (escaped === 'r')
                output += '\r';
            else if (escaped === 't')
                output += '\t';
            else if (escaped === 'b')
                output += '\b';
            else if (escaped === 'f')
                output += '\f';
            else if (escaped === '\r' && text[cursor] === '\n')
                cursor += 1;
            else if (escaped === '\n' || escaped === '\r')
                output += '';
            else
                output += escaped ?? '';
            continue;
        }
        if (char === '(') {
            depth += 1;
            output += char;
            continue;
        }
        if (char === ')') {
            depth -= 1;
            if (depth > 0) {
                output += char;
            }
            continue;
        }
        if (char === '\r') {
            if (text[cursor] === '\n') cursor += 1;
            output += '\n';
        }
        else output += char;
    }
    if (depth > 0) {
        throw new PdfSyntaxError('PDF literal string must terminate with )', baseOffset + text.length, 'unexpected-end');
    }
    return { value: output, nextIndex: cursor };
}
export function readPdfHexString(text: string, index: number, baseOffset = 0) {
    let cursor = index + 1;
    let hex = '';
    while (cursor < text.length && text[cursor] !== '>') {
        const char = itemAt(text, cursor++);
        if (!isPdfWhitespace(char)) {
            if (!/[0-9a-fA-F]/.test(char)) {
                throw new PdfSyntaxError('PDF hex string contains non-hexadecimal data', baseOffset + cursor - 1);
            }
            hex += char;
        }
    }
    if (text[cursor] !== '>') {
        throw new PdfSyntaxError('PDF hex string must terminate with >', baseOffset + text.length, 'unexpected-end');
    }
    cursor += 1;
    if (hex.length % 2 === 1) {
        hex += '0';
    }
    return { value: Buffer.from(hex, 'hex').toString('latin1'), nextIndex: cursor };
}
export function readPdfName(text: string, index: number) {
    let cursor = index + 1;
    let value = '';
    while (cursor < text.length && !isPdfDelimiter(text[cursor] ?? '')) {
        const char = text[cursor++];
        if (char === '#' && /[0-9a-fA-F]{2}/.test(text.slice(cursor, cursor + 2))) {
            value += String.fromCharCode(Number.parseInt(text.slice(cursor, cursor + 2), 16));
            cursor += 2;
        }
        else {
            value += char;
        }
    }
    return { value: { kind: 'name' as const, value }, nextIndex: cursor };
}
export function readPdfNumber(text: string, index: number) {
    let cursor = index;
    if (text[cursor] === '+' || text[cursor] === '-') {
        cursor += 1;
    }
    while (cursor < text.length && /\d/.test(text[cursor] ?? '')) {
        cursor += 1;
    }
    if (text[cursor] === '.') {
        cursor += 1;
        while (cursor < text.length && /\d/.test(text[cursor] ?? '')) {
            cursor += 1;
        }
    }
    if ((text[cursor]==='e' || text[cursor]==='E') && /^[+-]?\d/.test(text.slice(cursor+1,cursor+3))) {
        throw new Error('Scientific notation is not a PDF numeric object');
    }
    const token = text.slice(index, cursor);
    if (!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)$/.test(token)) {
        throw new Error('Invalid PDF numeric object');
    }
    const value = Number(token);
    if (!Number.isFinite(value)) throw new Error('PDF numeric object exceeds the representable range');
    return { value, nextIndex: cursor, raw: token };
}
export function readPdfKeyword(text: string, index: number) {
    let cursor = index;
    while (cursor < text.length && !isPdfDelimiter(text[cursor] ?? '')) {
        cursor += 1;
    }
    const value = text.slice(index, cursor);
    if (!value) {
        throw new Error('PDF object token expected');
    }
    if (value === 'true')
        return { value: true, nextIndex: cursor };
    if (value === 'false')
        return { value: false, nextIndex: cursor };
    if (value === 'null')
        return { value: null, nextIndex: cursor };
    return { value: { kind: 'keyword' as const, value }, nextIndex: cursor };
}
