import type { PdfJbig2DecodeOptions } from '../pdfTypes.js';
import { decodePdfJbig2Raster } from './pdfJbig2Runtime.js';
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
            return;
        }
        if (length > data.length - cursor) throw new Error('Truncated JBIG2 segment body');
        if (type === 48 && expectedSize) {
            if (length !== 19) throw new Error('Invalid JBIG2 page information');
            const width = data.readUInt32BE(cursor);
            const height = data.readUInt32BE(cursor + 4);
            if (width !== expectedSize.width || height !== expectedSize.height && height !== 0xffffffff) {
                throw new Error('JBIG2 page dimensions do not agree with the PDF image size');
            }
        }
        cursor += length;
    }
}
export function decodePdfJbig2Data(data: Buffer, options: PdfJbig2DecodeOptions): Buffer {
    if (!Number.isInteger(options.width) || options.width <= 0
        || !Number.isInteger(options.height) || options.height <= 0) {
        throw new Error('JBIG2Decode requires positive integer Width and Height values');
    }
    const payload = stripJbig2FileHeader(data);
    const globals = options.globals ? stripJbig2FileHeader(options.globals) : undefined;
    if (!payload.length) throw new Error('JBIG2 image stream is empty');
    if (globals?.length) verifyJbig2SegmentBounds(globals);
    verifyJbig2SegmentBounds(payload, options);
    if (!options.environmentBonds) throw new Error('JBIG2Decode requires a decoder environment');
    const decoded = decodePdfJbig2Raster(payload, options.width, options.height, globals, options.environmentBonds);
    if (decoded.length !== Math.ceil(options.width / 8) * options.height) throw new Error('JBIG2 raster size does not agree with the image size');
    return decoded;
}
