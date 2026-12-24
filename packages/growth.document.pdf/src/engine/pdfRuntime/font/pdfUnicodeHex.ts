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
export function pdfUnicodeFromUtf16BeHex(hex: string) {
    const normalized = hex.replace(/\s+/g, '');
    const bytes = Buffer.from(normalized.length % 2 === 0 ? normalized : `${normalized}0`, 'hex');
    let offset = bytes.length >= 2 && bytes[0] === 0xfe && bytes[1] === 0xff ? 2 : 0;
    let output = '';
    while (offset + 1 < bytes.length) {
        output += String.fromCharCode(((bytes[offset] ?? 0) << 8) | (bytes[offset + 1] ?? 0));
        offset += 2;
    }
    return output;
}
