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
export { buildPdfEncodingMaps } from './pdfEncodingMaps.js';
export { glyphNameCandidatesForUnicode, glyphNameToUnicode, } from './pdfGlyphNames.js';
export { parsePdfToUnicodeCMap } from './pdfToUnicodeCmap.js';
export { winAnsiCharacter, winAnsiGlyphName, } from './pdfWinAnsiEncoding.js';
export function decodePdfTextBytes(value: string) {
    const bytes: number[] = [];
    for (let index = 0; index < value.length; index += 1) {
        bytes.push(value.charCodeAt(index) & 0xff);
    }
    return bytes;
}
export function pdfTextHexKeyFromBytes(bytes: readonly number[]) {
    return bytes.map((byte) => byte.toString(16).padStart(2, '0').toUpperCase()).join('');
}
