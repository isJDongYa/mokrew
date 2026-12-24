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
const PDF_DOC_ENCODING = new Map([
    [0x18, 0x02d8], [0x19, 0x02c7], [0x1a, 0x02c6], [0x1b, 0x02d9],
    [0x1c, 0x02dd], [0x1d, 0x02db], [0x1e, 0x02da], [0x1f, 0x02dc],
    [0x80, 0x2022], [0x81, 0x2020], [0x82, 0x2021], [0x83, 0x2026],
    [0x84, 0x2014], [0x85, 0x2013], [0x86, 0x0192], [0x87, 0x2044],
    [0x88, 0x2039], [0x89, 0x203a], [0x8a, 0x2212], [0x8b, 0x2030],
    [0x8c, 0x201e], [0x8d, 0x201c], [0x8e, 0x201d], [0x8f, 0x2018],
    [0x90, 0x2019], [0x91, 0x201a], [0x92, 0x2122], [0x93, 0xfb01],
    [0x94, 0xfb02], [0x95, 0x0141], [0x96, 0x0152], [0x97, 0x0160],
    [0x98, 0x0178], [0x99, 0x017d], [0x9a, 0x0131], [0x9b, 0x0142],
    [0x9c, 0x0153], [0x9d, 0x0161], [0x9e, 0x017e], [0xa0, 0x20ac],
]);

function decodeUtf16(bytes: Buffer<ArrayBuffer>, littleEndian: boolean) {
    if ((bytes.length - 2) % 2 !== 0) return null;
    let output = '';
    for (let index = 2; index < bytes.length; index += 2) {
        const code = littleEndian
            ? itemAt(bytes, index) | (itemAt(bytes, index + 1) << 8)
            : (itemAt(bytes, index) << 8) | itemAt(bytes, index + 1);
        output += String.fromCharCode(code);
    }
    return output;
}

function decodeUtf8(bytes: Buffer<ArrayBuffer>) {
    try {
        return new TextDecoder('utf-8', { fatal: true }).decode(bytes.subarray(3));
    }
    catch {
        return null;
    }
}

export function decodePdfTextString(value: unknown) {
    if (typeof value !== 'string') return undefined;
    const bytes = Buffer.from(value, 'latin1');
    if (bytes[0] === 0xfe && bytes[1] === 0xff) {
        return decodeUtf16(bytes, false) ?? value;
    }
    if (bytes[0] === 0xff && bytes[1] === 0xfe) {
        return decodeUtf16(bytes, true) ?? value;
    }
    if (bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) {
        return decodeUtf8(bytes) ?? value;
    }
    return [...bytes].map((byte) => String.fromCodePoint(PDF_DOC_ENCODING.get(byte) ?? byte)).join('');
}

export function encodePdfTextStringHex(value: string) {
    if (typeof value !== 'string') throw new TypeError('PDF text string must be a string');
    for (let index = 0; index < value.length; index += 1) {
        const code = value.charCodeAt(index);
        if (code >= 0xd800 && code <= 0xdbff) {
            const next = value.charCodeAt(index + 1);
            if (!Number.isInteger(next) || next < 0xdc00 || next > 0xdfff) throw new TypeError('PDF text string contains an unpaired high surrogate');
            index += 1;
        }
        else if (code >= 0xdc00 && code <= 0xdfff) {
            throw new TypeError('PDF text string contains an unpaired low surrogate');
        }
    }
    let hex = 'FEFF';
    for (let index = 0; index < value.length; index += 1) {
        hex += value.charCodeAt(index).toString(16).toUpperCase().padStart(4, '0');
    }
    return hex;
}
