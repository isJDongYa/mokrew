// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/font/pdfUnicodeHex.mjs
export function pdfUnicodeFromUtf16BeHex(hex) {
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
