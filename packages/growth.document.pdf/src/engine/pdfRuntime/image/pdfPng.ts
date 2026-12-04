// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/image/pdfPng.mjs
import * as zlib from 'node:zlib';
import { pdfCrc32 } from './pdfCrc32.js';
function pngChunk(type, data) {
    const typeBuffer = Buffer.from(type, 'ascii');
    const length = Buffer.alloc(4);
    length.writeUInt32BE(data.byteLength, 0);
    const crc = Buffer.alloc(4);
    crc.writeUInt32BE(pdfCrc32([typeBuffer, data]), 0);
    return Buffer.concat([length, typeBuffer, data, crc]);
}
export function encodePdfPng(width, height, colorType, data) {
    const channels = colorType === 6 ? 4 : colorType === 2 ? 3 : 1;
    const rowLength = width * channels;
    const filtered = Buffer.allocUnsafe((rowLength + 1) * height);
    for (let row = 0; row < height; row += 1) {
        const targetOffset = row * (rowLength + 1);
        filtered[targetOffset] = 0;
        data.copy(filtered, targetOffset + 1, row * rowLength, (row + 1) * rowLength);
    }
    const ihdr = Buffer.alloc(13);
    ihdr.writeUInt32BE(width, 0);
    ihdr.writeUInt32BE(height, 4);
    ihdr[8] = 8;
    ihdr[9] = colorType;
    ihdr[10] = 0;
    ihdr[11] = 0;
    ihdr[12] = 0;
    return Buffer.concat([
        Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
        pngChunk('IHDR', ihdr),
        pngChunk('IDAT', zlib.deflateSync(filtered)),
        pngChunk('IEND', Buffer.alloc(0)),
    ]);
}
