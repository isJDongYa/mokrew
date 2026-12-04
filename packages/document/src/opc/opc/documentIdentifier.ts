// @ts-nocheck
// Ported from Echo Ink Studio echoink.document.opc/src/opc/documentIdentifier.mjs
let identifierSequence = 0n;

export function nextDocumentIdentifierBytes(size) {
    if (!Number.isSafeInteger(size) || size < 1) {
        throw new TypeError('Document identifier byte length must be positive');
    }
    identifierSequence += 1n;
    const bytes = Buffer.alloc(size);
    let value = identifierSequence;
    for (let index = size - 1; index >= 0; index -= 1) {
        bytes[index] = Number(value & 0xffn);
        value >>= 8n;
    }
    bytes[0] |= 0x40;
    return bytes;
}

export function nextDocumentGuid() {
    const bytes = nextDocumentIdentifierBytes(16);
    bytes[6] = (bytes[6] & 0x0f) | 0x40;
    bytes[8] = (bytes[8] & 0x3f) | 0x80;
    const hex = bytes.toString('hex').toUpperCase();
    return `{${hex.slice(0, 8)}-${hex.slice(8, 12)}-${hex.slice(12, 16)}-${hex.slice(16, 20)}-${hex.slice(20)}}`;
}
