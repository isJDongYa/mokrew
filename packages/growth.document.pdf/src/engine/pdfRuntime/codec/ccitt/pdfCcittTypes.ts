// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/codec/ccitt/pdfCcittTypes.mjs
export class CcittBitReader {
    data;
    bitOffset = 0;
    constructor(data) {
        this.data = data;
    }
    get offset() {
        return this.bitOffset;
    }
    readBit() {
        if (this.bitOffset >= this.data.length * 8) {
            return null;
        }
        const byte = this.data[this.bitOffset >> 3] ?? 0;
        const bit = (byte >> (7 - (this.bitOffset & 7))) & 1;
        this.bitOffset += 1;
        return bit;
    }
    alignToByte() {
        const remainder = this.bitOffset % 8;
        if (remainder !== 0) {
            this.bitOffset += 8 - remainder;
        }
    }
}
export class CcittTrieNode {
    zero = null;
    one = null;
    code = null;
}
export class CcittModeTrieNode {
    zero = null;
    one = null;
    mode = null;
}
