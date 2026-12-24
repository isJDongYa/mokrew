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
function isPdfWhitespace(char: string): boolean {
    return char === '\u0000' || char === '\t' || char === '\n' || char === '\f' || char === '\r' || char === ' ';
}
export function decodePdfAsciiHex(data: Buffer, report: (reason: string, offset: number) => void): Buffer {
    let ended=false;
    let hex = '';
    for (const char of data.toString('latin1')) {
        if (char === '>') {
            ended=true;
            break;
        }
        if (!isPdfWhitespace(char)) {
            if (!/^[0-9a-f]$/iu.test(char)) throw new Error('Invalid hexadecimal digit in PDF ASCIIHexDecode stream');
            hex += char;
        }
    }
    if (!ended) report?.('missing-eod',data.length);
    if (hex.length % 2 === 1) {
        hex += '0';
    }
    return Buffer.from(hex, 'hex');
}
export function decodePdfAscii85(data: Buffer, maxOutputLength = Number.POSITIVE_INFINITY, report: (reason: string, offset: number) => void): Buffer {
    let ended=false;
    if (data[0]===60 && data[1]===126) report?.('unexpected-prefix',0);
    const bytes: number[] = [];
    let group: number[] = [];
    const text = data.toString('latin1').replace(/^<~/, '');
    for (let index = 0; index < text.length; index += 1) {
        const char = text[index] ?? '';
        if (isPdfWhitespace(char)) {
            continue;
        }
        if (char === '~' && text[index + 1] === '>') {
            ended=true;
            break;
        }
        if (char === 'z' && group.length === 0) {
            assertPdfFilterOutputLength(bytes.length + 4, maxOutputLength);
            bytes.push(0, 0, 0, 0);
            continue;
        }
        const code = char.charCodeAt(0);
        if (code < 33 || code > 117) {
            throw new Error('Invalid digit in PDF ASCII85Decode stream');
        }
        group.push(code - 33);
        if (group.length === 5) {
            let value = 0;
            for (const digit of group) {
                value = value * 85 + digit;
            }
            if (value > 0xffffffff) throw new Error('PDF ASCII85Decode group exceeds the 32-bit range');
            assertPdfFilterOutputLength(bytes.length + 4, maxOutputLength);
            bytes.push((value >>> 24) & 0xff, (value >>> 16) & 0xff, (value >>> 8) & 0xff, value & 0xff);
            group = [];
        }
    }
    if (!ended) report?.('missing-eod',data.length);
    if (group.length > 0) {
        if (group.length === 1) throw new Error('PDF ASCII85Decode final group requires at least two digits');
        const outputLength = group.length - 1;
        while (group.length < 5) {
            group.push(84);
        }
        let value = 0;
        for (const digit of group) {
            value = value * 85 + digit;
        }
        if (value > 0xffffffff) throw new Error('PDF ASCII85Decode group exceeds the 32-bit range');
        assertPdfFilterOutputLength(bytes.length + outputLength, maxOutputLength);
        bytes.push(...[(value >>> 24) & 0xff, (value >>> 16) & 0xff, (value >>> 8) & 0xff, value & 0xff].slice(0, outputLength));
    }
    return Buffer.from(bytes);
}
export function decodePdfRunLength(data: Buffer, maxOutputLength = Number.POSITIVE_INFINITY, report: (reason: string, offset: number) => void): Buffer {
    let ended=false;
    const output: number[] = [];
    for (let index = 0; index < data.length; index += 1) {
        const length = data[index] ?? 128;
        if (length === 128) {
            ended=true;
            break;
        }
        if (length <= 127) {
            const count = length + 1;
            if (index + count >= data.length) throw new Error('PDF RunLengthDecode literal run is truncated');
            assertPdfFilterOutputLength(output.length + count, maxOutputLength);
            for (let offset = 0; offset < count; offset += 1) {
                output.push(data[index + 1 + offset] ?? 0);
            }
            index += count;
            continue;
        }
        const count = 257 - length;
        if (index + 1 >= data.length) throw new Error('PDF RunLengthDecode repeat run is truncated');
        assertPdfFilterOutputLength(output.length + count, maxOutputLength);
        const value = data[index + 1] ?? 0;
        for (let offset = 0; offset < count; offset += 1) {
            output.push(value);
        }
        index += 1;
    }
    if (!ended) report?.('missing-eod',data.length);
    return Buffer.from(output);
}

function assertPdfFilterOutputLength(length: number, maximum: number) {
    if (length > maximum) throw new RangeError('PDF stream decoded bytes exceed the resource budget');
}
