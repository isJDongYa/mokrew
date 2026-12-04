// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/font/pdfFontBinary.mjs
export function createPdfUint16(value) {
    const buffer = Buffer.alloc(2);
    buffer.writeUInt16BE(value & 0xffff, 0);
    return buffer;
}
export function createPdfInt16(value) {
    const buffer = Buffer.alloc(2);
    buffer.writeInt16BE(Math.max(-32768, Math.min(32767, Math.round(value))), 0);
    return buffer;
}
export function createPdfUint32(value) {
    const buffer = Buffer.alloc(4);
    buffer.writeUInt32BE(value >>> 0, 0);
    return buffer;
}
export function createPdfFixed16(value) {
    return createPdfUint32(Math.round(value * 65536));
}
export function padPdfTable4(buffer) {
    const padding = (4 - (buffer.length % 4)) % 4;
    return padding === 0 ? buffer : Buffer.concat([buffer, Buffer.alloc(padding)]);
}
export function pdfTableChecksum(buffer) {
    const padded = padPdfTable4(buffer);
    let sum = 0;
    for (let offset = 0; offset < padded.length; offset += 4) {
        sum = (sum + padded.readUInt32BE(offset)) >>> 0;
    }
    return sum >>> 0;
}
