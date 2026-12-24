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
export function createPdfUint16(value: number): Buffer {
    const buffer = Buffer.alloc(2);
    buffer.writeUInt16BE(value & 0xffff, 0);
    return buffer;
}
export function createPdfInt16(value: number): Buffer {
    const buffer = Buffer.alloc(2);
    buffer.writeInt16BE(Math.max(-32768, Math.min(32767, Math.round(value))), 0);
    return buffer;
}
export function createPdfUint32(value: number): Buffer {
    const buffer = Buffer.alloc(4);
    buffer.writeUInt32BE(value >>> 0, 0);
    return buffer;
}
export function createPdfFixed16(value: number): Buffer {
    return createPdfUint32(Math.round(value * 65536));
}
export function padPdfTable4(buffer: Buffer): Buffer {
    const padding = (4 - (buffer.length % 4)) % 4;
    return padding === 0 ? buffer : Buffer.concat([buffer, Buffer.alloc(padding)]);
}
export function pdfTableChecksum(buffer: Buffer): number {
    const padded = padPdfTable4(buffer);
    let sum = 0;
    for (let offset = 0; offset < padded.length; offset += 4) {
        sum = (sum + padded.readUInt32BE(offset)) >>> 0;
    }
    return sum >>> 0;
}
