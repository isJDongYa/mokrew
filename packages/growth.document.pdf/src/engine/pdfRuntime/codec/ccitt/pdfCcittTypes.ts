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
import type { Ccitt2DMode, CcittCode } from '../../pdfTypes.js';

export class CcittBitReader {
    data;
    bitOffset = 0;
    constructor(data: Uint8Array) {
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
    zero: CcittTrieNode | null = null;
    one: CcittTrieNode | null = null;
    code: CcittCode | null = null;
}
export class CcittModeTrieNode {
    zero: CcittModeTrieNode | null = null;
    one: CcittModeTrieNode | null = null;
    mode: Ccitt2DMode | null = null;
}
