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
import type { PdfJbig2DecodeOptions } from '../pdfTypes.js';
import { createPdfCodec } from './pdfCodecs.js';
const JBIG2_FILE_MAGIC = Buffer.from([0x97, 0x4a, 0x42, 0x32, 0x0d, 0x0a, 0x1a, 0x0a]);
function hasJbig2FileHeader(data: Buffer): boolean {
    return data.subarray(0, JBIG2_FILE_MAGIC.length).equals(JBIG2_FILE_MAGIC);
}
function stripJbig2FileHeader(data: Buffer): Buffer {
    if (!hasJbig2FileHeader(data)) {
        return data;
    }
    const headerLength = ((data[8] ?? 0) & 2) === 0 ? 13 : 9;
    if (data.length < headerLength) {
        throw new Error('Truncated JBIG2 file header');
    }
    return data.subarray(headerLength);
}
function verifyJbig2SegmentBounds(data: Buffer, expectedSize?: PdfJbig2DecodeOptions) {
    let cursor = 0;
    let pageInfo: number | undefined;
    while (cursor < data.length) {
        if (cursor + 11 > data.length) throw new Error('Truncated JBIG2 segment header');
        const number = data.readUInt32BE(cursor);
        const flags = data.readUInt8(cursor + 4);
        let references = data.readUInt8(cursor + 5) >> 5;
        if (references === 5 || references === 6) throw new Error('Invalid JBIG2 reference count');
        if (references === 7) {
            references = data.readUInt32BE(cursor + 5) & 0x1fffffff;
            cursor += 9 + Math.ceil((references + 1) / 8);
        } else {
            cursor += 6;
        }
        cursor += references * (number <= 256 ? 1 : number <= 65536 ? 2 : 4) + (flags & 0x40 ? 4 : 1);
        if (cursor + 4 > data.length) throw new Error('Truncated JBIG2 reference fields');
        const length = data.readUInt32BE(cursor);
        cursor += 4;
        const type = flags & 63;
        if (length === 0xffffffff) {
            // Immediate generic regions can use a terminator instead of a segment length.
            if (type !== 38 || data.length - cursor < 18) throw new Error('Invalid JBIG2 segment of unknown length');
            break;
        }
        if (length > data.length - cursor) throw new Error('Truncated JBIG2 segment body');
        if (type === 48 && expectedSize) {
            if (length !== 19) throw new Error('Invalid JBIG2 page information');
            pageInfo = cursor;
            const width = data.readUInt32BE(cursor);
            const height = data.readUInt32BE(cursor + 4);
            if (width !== expectedSize.width || height !== expectedSize.height && height !== 0xffffffff) {
                throw new Error('JBIG2 page dimensions do not agree with the PDF image size');
            }
        }
        cursor += length;
    }
    return pageInfo;
}
export function decodePdfJbig2Data(data: Buffer, options: PdfJbig2DecodeOptions): Buffer {
    if (!Number.isInteger(options.width) || options.width <= 0
        || !Number.isInteger(options.height) || options.height <= 0) {
        throw new Error('JBIG2Decode requires positive integer Width and Height values');
    }
    let payload = stripJbig2FileHeader(data);
    const globals = options.globals ? stripJbig2FileHeader(options.globals) : undefined;
    if (!payload.length) throw new Error('JBIG2 image stream is empty');
    if (globals?.length) verifyJbig2SegmentBounds(globals);
    const info = verifyJbig2SegmentBounds(payload, options);
    if (info === undefined) throw new Error('Missing JBIG2 page information');
    // Striped streams may leave the height unspecified. Embedded images also
    // declare it in the PDF dictionary. Never patch the original PDF bytes.
    if (payload.readUInt32BE(info + 4) === 0xffffffff) {
        payload = Buffer.from(payload);
        payload.writeUInt32BE(options.height, info + 4);
    }
    const defaultBlack = (payload.readUInt8(info + 16) & 4) !== 0;
    const { width, height } = options;
    try {
        // The split offset must describe the same headerless bytes that were validated above.
        const codec = createPdfCodec(payload, globals);
        const address = codec.jbig2(globals?.length ?? 0, width, height, Number(defaultBlack));
        if (!address) throw new Error('Invalid JBIG2 page or shared dictionary');
        return Buffer.from(new Uint8Array(codec.memory.buffer, address, Math.ceil(width / 8) * height));
    } catch (cause) {
        throw new Error('Unable to decode JBIG2 image', { cause });
    }
}
