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
import type { PdfPredefinedCMapCharacter } from '../pdfTypes.js';
import { TextDecoder } from 'node:util';
const GBK_DECODER = new TextDecoder('gbk', { fatal: false });
function codeFromBytes(bytes: number[]): number {
    return bytes.reduce((value, byte) => (value << 8) | byte, 0);
}
function isGbkLeadByte(byte: number): boolean {
    return byte >= 0x81 && byte <= 0xfe;
}
function isGbkTrailByte(byte: number): boolean {
    return byte >= 0x40 && byte <= 0xfe && byte !== 0x7f;
}
function decodeGbkEucCharacter(bytes: number[], index: number): PdfPredefinedCMapCharacter | null {
    const first = bytes[index];
    if (typeof first !== 'number') {
        return null;
    }
    const second = bytes[index + 1];
    const codeBytes = isGbkLeadByte(first) && typeof second === 'number' && isGbkTrailByte(second)
        ? [first, second]
        : [first];
    return {
        code: codeFromBytes(codeBytes),
        codeBytes,
        consumed: codeBytes.length,
        text: GBK_DECODER.decode(Uint8Array.from(codeBytes)),
    };
}
function decodeIdentityCharacter(bytes: number[], index: number): PdfPredefinedCMapCharacter | null {
    const first = bytes[index];
    const second = bytes[index + 1];
    if (typeof first !== 'number') {
        return null;
    }
    const codeBytes = typeof second === 'number' ? [first, second] : [first];
    const code = codeFromBytes(codeBytes);
    return {
        code,
        codeBytes,
        consumed: codeBytes.length,
        text: String.fromCodePoint(code),
    };
}
export function decodePdfPredefinedCMapCharacter(cmapName: string | null | undefined, bytes: number[], index: number): PdfPredefinedCMapCharacter | null {
    const normalized = (cmapName ?? '').toUpperCase();
    if (normalized === 'IDENTITY-H' || normalized === 'IDENTITY-V') {
        return decodeIdentityCharacter(bytes, index);
    }
    if (normalized === 'GBK-EUC-H' || normalized === 'GBK-EUC-V' || normalized === 'GB-EUC-H' || normalized === 'GB-EUC-V') {
        return decodeGbkEucCharacter(bytes, index);
    }
    return null;
}
