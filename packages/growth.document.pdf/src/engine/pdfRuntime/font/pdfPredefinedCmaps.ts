// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/font/pdfPredefinedCmaps.mjs
import { TextDecoder } from 'node:util';
const GBK_DECODER = new TextDecoder('gbk', { fatal: false });
function codeFromBytes(bytes) {
    return bytes.reduce((value, byte) => (value << 8) | byte, 0);
}
function isGbkLeadByte(byte) {
    return byte >= 0x81 && byte <= 0xfe;
}
function isGbkTrailByte(byte) {
    return byte >= 0x40 && byte <= 0xfe && byte !== 0x7f;
}
function decodeGbkEucCharacter(bytes, index) {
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
function decodeIdentityCharacter(bytes, index) {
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
export function decodePdfPredefinedCMapCharacter(cmapName, bytes, index) {
    const normalized = (cmapName ?? '').toUpperCase();
    if (normalized === 'IDENTITY-H' || normalized === 'IDENTITY-V') {
        return decodeIdentityCharacter(bytes, index);
    }
    if (normalized === 'GBK-EUC-H' || normalized === 'GBK-EUC-V' || normalized === 'GB-EUC-H' || normalized === 'GB-EUC-V') {
        return decodeGbkEucCharacter(bytes, index);
    }
    return null;
}
