// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/image/pdfCrc32.mjs
const CRC32_TABLE = Uint32Array.from({ length: 256 }, (_value, index) => {
    let entry = index;
    for (let bit = 0; bit < 8; bit += 1) {
        entry = (entry >>> 1) ^ (0xedb88320 & -(entry & 1));
    }
    return entry >>> 0;
});
export function pdfCrc32(buffers) {
    let crc = 0xffffffff;
    for (const buffer of buffers) {
        for (const byte of buffer) {
            crc = (crc >>> 8) ^ (CRC32_TABLE[(crc ^ byte) & 0xff] ?? 0);
        }
    }
    return (crc ^ 0xffffffff) >>> 0;
}
