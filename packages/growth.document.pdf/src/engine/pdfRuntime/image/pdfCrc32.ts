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
const CRC32_TABLE = Uint32Array.from({ length: 256 }, (_value, index) => {
    let entry = index;
    for (let bit = 0; bit < 8; bit += 1) {
        entry = (entry >>> 1) ^ (0xedb88320 & -(entry & 1));
    }
    return entry >>> 0;
});
export function pdfCrc32(buffers: Iterable<Iterable<number, void, void>, void, void>) {
    let crc = 0xffffffff;
    for (const buffer of buffers) {
        for (const byte of buffer) {
            crc = (crc >>> 8) ^ (CRC32_TABLE[(crc ^ byte) & 0xff] ?? 0);
        }
    }
    return (crc ^ 0xffffffff) >>> 0;
}
