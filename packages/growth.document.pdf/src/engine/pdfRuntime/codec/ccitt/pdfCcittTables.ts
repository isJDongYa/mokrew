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
import type { CcittBitReader } from './pdfCcittTypes.js';
import { CcittModeTrieNode, CcittTrieNode, } from './pdfCcittTypes.js';
function addCode(root: CcittTrieNode, code: CcittCode): void {
    let node = root;
    for (const bit of code.bits) {
        if (bit === '0') {
            node.zero ??= new CcittTrieNode();
            node = node.zero;
        }
        else {
            node.one ??= new CcittTrieNode();
            node = node.one;
        }
    }
    node.code = code;
}
function buildTrie(codes: CcittCode[]): CcittTrieNode {
    const root = new CcittTrieNode();
    for (const code of codes) {
        addCode(root, code);
    }
    return root;
}
function addMode(root: CcittModeTrieNode, bits: string, mode: Ccitt2DMode): void {
    let node = root;
    for (const bit of bits) {
        if (bit === '0') {
            node.zero ??= new CcittModeTrieNode();
            node = node.zero;
        }
        else {
            node.one ??= new CcittModeTrieNode();
            node = node.one;
        }
    }
    node.mode = mode;
}
function buildModeTrie(): CcittModeTrieNode {
    const root = new CcittModeTrieNode();
    addMode(root, '0001', { kind: 'pass' });
    addMode(root, '001', { kind: 'horizontal' });
    addMode(root, '1', { kind: 'vertical', offset: 0 });
    addMode(root, '011', { kind: 'vertical', offset: 1 });
    addMode(root, '000011', { kind: 'vertical', offset: 2 });
    addMode(root, '0000011', { kind: 'vertical', offset: 3 });
    addMode(root, '010', { kind: 'vertical', offset: -1 });
    addMode(root, '000010', { kind: 'vertical', offset: -2 });
    addMode(root, '0000010', { kind: 'vertical', offset: -3 });
    return root;
}
function code(bits: string, runLength: number, terminating: boolean): CcittCode {
    return { bits, runLength, terminating };
}
const twoDimensionalModeTrie = buildModeTrie();
const additionalMakeupCodes = [
    code('00000001000', 1792, false),
    code('00000001100', 1856, false),
    code('00000001101', 1920, false),
    code('000000010010', 1984, false),
    code('000000010011', 2048, false),
    code('000000010100', 2112, false),
    code('000000010101', 2176, false),
    code('000000010110', 2240, false),
    code('000000010111', 2304, false),
    code('000000011100', 2368, false),
    code('000000011101', 2432, false),
    code('000000011110', 2496, false),
    code('000000011111', 2560, false),
];
export const whiteCcittTrie = buildTrie([
    code('00110101', 0, true), code('000111', 1, true), code('0111', 2, true), code('1000', 3, true),
    code('1011', 4, true), code('1100', 5, true), code('1110', 6, true), code('1111', 7, true),
    code('10011', 8, true), code('10100', 9, true), code('00111', 10, true), code('01000', 11, true),
    code('001000', 12, true), code('000011', 13, true), code('110100', 14, true), code('110101', 15, true),
    code('101010', 16, true), code('101011', 17, true), code('0100111', 18, true), code('0001100', 19, true),
    code('0001000', 20, true), code('0010111', 21, true), code('0000011', 22, true), code('0000100', 23, true),
    code('0101000', 24, true), code('0101011', 25, true), code('0010011', 26, true), code('0100100', 27, true),
    code('0011000', 28, true), code('00000010', 29, true), code('00000011', 30, true), code('00011010', 31, true),
    code('00011011', 32, true), code('00010010', 33, true), code('00010011', 34, true), code('00010100', 35, true),
    code('00010101', 36, true), code('00010110', 37, true), code('00010111', 38, true), code('00101000', 39, true),
    code('00101001', 40, true), code('00101010', 41, true), code('00101011', 42, true), code('00101100', 43, true),
    code('00101101', 44, true), code('00000100', 45, true), code('00000101', 46, true), code('00001010', 47, true),
    code('00001011', 48, true), code('01010010', 49, true), code('01010011', 50, true), code('01010100', 51, true),
    code('01010101', 52, true), code('00100100', 53, true), code('00100101', 54, true), code('01011000', 55, true),
    code('01011001', 56, true), code('01011010', 57, true), code('01011011', 58, true), code('01001010', 59, true),
    code('01001011', 60, true), code('00110010', 61, true), code('00110011', 62, true), code('00110100', 63, true),
    code('11011', 64, false), code('10010', 128, false), code('010111', 192, false), code('0110111', 256, false),
    code('00110110', 320, false), code('00110111', 384, false), code('01100100', 448, false), code('01100101', 512, false),
    code('01101000', 576, false), code('01100111', 640, false), code('011001100', 704, false), code('011001101', 768, false),
    code('011010010', 832, false), code('011010011', 896, false), code('011010100', 960, false), code('011010101', 1024, false),
    code('011010110', 1088, false), code('011010111', 1152, false), code('011011000', 1216, false), code('011011001', 1280, false),
    code('011011010', 1344, false), code('011011011', 1408, false), code('010011000', 1472, false), code('010011001', 1536, false),
    code('010011010', 1600, false), code('011000', 1664, false), code('010011011', 1728, false),
    ...additionalMakeupCodes,
]);
const blackCcittTrie = buildTrie([
    code('0000110111', 0, true), code('010', 1, true), code('11', 2, true), code('10', 3, true),
    code('011', 4, true), code('0011', 5, true), code('0010', 6, true), code('00011', 7, true),
    code('000101', 8, true), code('000100', 9, true), code('0000100', 10, true), code('0000101', 11, true),
    code('0000111', 12, true), code('00000100', 13, true), code('00000111', 14, true), code('000011000', 15, true),
    code('0000010111', 16, true), code('0000011000', 17, true), code('0000001000', 18, true), code('00001100111', 19, true),
    code('00001101000', 20, true), code('00001101100', 21, true), code('00000110111', 22, true), code('00000101000', 23, true),
    code('00000010111', 24, true), code('00000011000', 25, true), code('000011001010', 26, true), code('000011001011', 27, true),
    code('000011001100', 28, true), code('000011001101', 29, true), code('000001101000', 30, true), code('000001101001', 31, true),
    code('000001101010', 32, true), code('000001101011', 33, true), code('000011010010', 34, true), code('000011010011', 35, true),
    code('000011010100', 36, true), code('000011010101', 37, true), code('000011010110', 38, true), code('000011010111', 39, true),
    code('000001101100', 40, true), code('000001101101', 41, true), code('000011011010', 42, true), code('000011011011', 43, true),
    code('000001010100', 44, true), code('000001010101', 45, true), code('000001010110', 46, true), code('000001010111', 47, true),
    code('000001100100', 48, true), code('000001100101', 49, true), code('000001010010', 50, true), code('000001010011', 51, true),
    code('000000100100', 52, true), code('000000110111', 53, true), code('000000111000', 54, true), code('000000100111', 55, true),
    code('000000101000', 56, true), code('000001011000', 57, true), code('000001011001', 58, true), code('000000101011', 59, true),
    code('000000101100', 60, true), code('000001011010', 61, true), code('000001100110', 62, true), code('000001100111', 63, true),
    code('0000001111', 64, false), code('000011001000', 128, false), code('000011001001', 192, false), code('000001011011', 256, false),
    code('000000110011', 320, false), code('000000110100', 384, false), code('000000110101', 448, false), code('0000001101100', 512, false),
    code('0000001101101', 576, false), code('0000001001010', 640, false), code('0000001001011', 704, false), code('0000001001100', 768, false),
    code('0000001001101', 832, false), code('0000001110010', 896, false), code('0000001110011', 960, false), code('0000001110100', 1024, false),
    code('0000001110101', 1088, false), code('0000001110110', 1152, false), code('0000001110111', 1216, false), code('0000001010010', 1280, false),
    code('0000001010011', 1344, false), code('0000001010100', 1408, false), code('0000001010101', 1472, false), code('0000001011010', 1536, false),
    code('0000001011011', 1600, false), code('0000001100100', 1664, false), code('0000001100101', 1728, false),
    ...additionalMakeupCodes,
]);
function readCode(reader: CcittBitReader, root: CcittTrieNode): CcittCode {
    let node: CcittTrieNode | null = root;
    while (node) {
        const bit = reader.readBit();
        if (bit === null) {
            throw new Error('Unexpected end of CCITT Fax stream');
        }
        node = bit === 0 ? node.zero : node.one;
        if (node?.code) {
            return node.code;
        }
    }
    throw new Error('Invalid CCITT Fax Huffman code');
}
export function readCcitt2DMode(reader: CcittBitReader): Ccitt2DMode {
    let node: CcittModeTrieNode | null = twoDimensionalModeTrie;
    while (node) {
        const bit = reader.readBit();
        if (bit === null) {
            throw new Error('Unexpected end of CCITT Fax stream');
        }
        node = bit === 0 ? node.zero : node.one;
        if (node?.mode) {
            return node.mode;
        }
    }
    throw new Error('Invalid CCITT Fax 2-D mode code');
}
export function readCcittRunLength(reader: CcittBitReader, black: boolean): number {
    const trie = black ? blackCcittTrie : whiteCcittTrie;
    let runLength = 0;
    for (;;) {
        const entry = readCode(reader, trie);
        runLength += entry.runLength;
        if (entry.terminating) {
            return runLength;
        }
    }
}
