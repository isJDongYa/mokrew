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
import type { PdfCffDictEntry, PdfCffIndex } from '../pdfTypes.js';
const PDF_CFF_STANDARD_STRINGS: Record<number, string> = {
    0: '.notdef',
    1: 'space',
    2: 'exclam',
    3: 'quotedbl',
    4: 'numbersign',
    5: 'dollar',
    6: 'percent',
    7: 'ampersand',
    8: 'quoteright',
    9: 'parenleft',
    10: 'parenright',
    11: 'asterisk',
    12: 'plus',
    13: 'comma',
    14: 'hyphen',
    15: 'period',
    16: 'slash',
    17: 'zero',
    18: 'one',
    19: 'two',
    20: 'three',
    21: 'four',
    22: 'five',
    23: 'six',
    24: 'seven',
    25: 'eight',
    26: 'nine',
    27: 'colon',
    28: 'semicolon',
    29: 'less',
    30: 'equal',
    31: 'greater',
    32: 'question',
    33: 'at',
    34: 'A',
    35: 'B',
    36: 'C',
    37: 'D',
    38: 'E',
    39: 'F',
    40: 'G',
    41: 'H',
    42: 'I',
    43: 'J',
    44: 'K',
    45: 'L',
    46: 'M',
    47: 'N',
    48: 'O',
    49: 'P',
    50: 'Q',
    51: 'R',
    52: 'S',
    53: 'T',
    54: 'U',
    55: 'V',
    56: 'W',
    57: 'X',
    58: 'Y',
    59: 'Z',
    60: 'bracketleft',
    61: 'backslash',
    62: 'bracketright',
    63: 'asciicircum',
    64: 'underscore',
    65: 'quoteleft',
    66: 'a',
    67: 'b',
    68: 'c',
    69: 'd',
    70: 'e',
    71: 'f',
    72: 'g',
    73: 'h',
    74: 'i',
    75: 'j',
    76: 'k',
    77: 'l',
    78: 'm',
    79: 'n',
    80: 'o',
    81: 'p',
    82: 'q',
    83: 'r',
    84: 's',
    85: 't',
    86: 'u',
    87: 'v',
    88: 'w',
    89: 'x',
    90: 'y',
    91: 'z',
    92: 'braceleft',
    93: 'bar',
    94: 'braceright',
    95: 'asciitilde',
    96: 'exclamdown',
    97: 'cent',
    98: 'sterling',
    99: 'fraction',
    100: 'yen',
    101: 'florin',
    102: 'section',
    103: 'currency',
    104: 'quotesingle',
    105: 'quotedblleft',
    106: 'guillemotleft',
    107: 'guilsinglleft',
    108: 'guilsinglright',
    109: 'fi',
    110: 'fl',
    111: 'endash',
    112: 'dagger',
    113: 'daggerdbl',
    114: 'periodcentered',
    115: 'paragraph',
    116: 'bullet',
    117: 'quotesinglbase',
    118: 'quotedblbase',
    119: 'quotedblright',
    120: 'guillemotright',
    121: 'ellipsis',
    122: 'perthousand',
    123: 'questiondown',
    124: 'grave',
    125: 'acute',
    126: 'circumflex',
    127: 'tilde',
    128: 'macron',
    129: 'breve',
    130: 'dotaccent',
    131: 'dieresis',
    132: 'ring',
    133: 'cedilla',
    134: 'hungarumlaut',
    135: 'ogonek',
    136: 'caron',
    137: 'emdash',
    138: 'AE',
    139: 'ordfeminine',
    140: 'Lslash',
    141: 'Oslash',
    142: 'OE',
    143: 'ordmasculine',
    144: 'ae',
    145: 'dotlessi',
    146: 'lslash',
    147: 'oslash',
    148: 'oe',
    149: 'germandbls',
};
export function readPdfCffOffset(data: Buffer, offset: number, size: number): number {
    let value = 0;
    for (let index = 0; index < size; index += 1) {
        value = (value << 8) | (data[offset + index] ?? 0);
    }
    return value;
}
export function readPdfCffIndex(data: Buffer, offset: number): PdfCffIndex | null {
    if (offset + 2 > data.length) {
        return null;
    }
    const count = data.readUInt16BE(offset);
    offset += 2;
    if (count === 0) {
        return { objects: [], endOffset: offset };
    }
    const offSize = data[offset] ?? 1;
    offset += 1;
    if (offSize < 1 || offSize > 4 || offset + ((count + 1) * offSize) > data.length) {
        return null;
    }
    const offsets: number[] = [];
    for (let index = 0; index <= count; index += 1) {
        offsets.push(readPdfCffOffset(data, offset, offSize));
        offset += offSize;
    }
    const dataStart = offset;
    const objects: Buffer[] = [];
    for (let index = 0; index < count; index += 1) {
        const start = dataStart + (offsets[index] ?? 1) - 1;
        const end = dataStart + (offsets[index + 1] ?? 1) - 1;
        if (start < dataStart || end < start || end > data.length) {
            return null;
        }
        objects.push(data.subarray(start, end));
    }
    return { objects, endOffset: dataStart + (offsets[count] ?? 1) - 1 };
}
export function parsePdfCffDictNumbers(data: Buffer): PdfCffDictEntry[] {
    const entries: PdfCffDictEntry[] = [];
    const operands: number[] = [];
    for (let offset = 0; offset < data.length;) {
        const byte = data[offset] ?? 0;
        offset += 1;
        if (byte <= 21) {
            const operator = byte === 12 ? `12 ${data[offset++] ?? 0}` : String(byte);
            entries.push({ operator, operands: operands.splice(0) });
            continue;
        }
        if (byte === 28 && offset + 2 <= data.length) {
            operands.push(data.readInt16BE(offset));
            offset += 2;
            continue;
        }
        if (byte === 29 && offset + 4 <= data.length) {
            operands.push(data.readInt32BE(offset));
            offset += 4;
            continue;
        }
        if (byte === 30) {
            let text = '';
            let done = false;
            while (offset < data.length && !done) {
                const packed = data[offset++] ?? 0xff;
                for (const nibble of [packed >> 4, packed & 0x0f]) {
                    if (nibble <= 9)
                        text += String(nibble);
                    else if (nibble === 0x0a)
                        text += '.';
                    else if (nibble === 0x0b)
                        text += 'E';
                    else if (nibble === 0x0c)
                        text += 'E-';
                    else if (nibble === 0x0e)
                        text += '-';
                    else if (nibble === 0x0f)
                        done = true;
                }
            }
            const value = Number(text);
            operands.push(Number.isFinite(value) ? value : 0);
            continue;
        }
        if (byte >= 32 && byte <= 246) {
            operands.push(byte - 139);
            continue;
        }
        if (byte >= 247 && byte <= 250) {
            operands.push((byte - 247) * 256 + (data[offset++] ?? 0) + 108);
            continue;
        }
        if (byte >= 251 && byte <= 254) {
            operands.push(-(byte - 251) * 256 - (data[offset++] ?? 0) - 108);
        }
    }
    return entries;
}
export function pdfCffDictEntry(entries: PdfCffDictEntry[], operator: string): PdfCffDictEntry | null {
    return entries.find((entry) => entry.operator === operator) ?? null;
}
export function pdfCffDictOperand(entries: PdfCffDictEntry[], operator: string, fallback: number): number {
    const entry = pdfCffDictEntry(entries, operator);
    const value = entry?.operands[entry.operands.length - 1];
    return typeof value === 'number' && Number.isFinite(value) ? value : fallback;
}
export function pdfCffSidName(sid: number, strings: string[]): string {
    return PDF_CFF_STANDARD_STRINGS[sid] ?? strings[sid - 391] ?? `sid${sid}`;
}
export function pdfCffGlyphNameAliases(name: string): string[] {
    const aliases = [name];
    if (name.includes('.')) {
        aliases.push(name.split('.')[0] ?? name);
    }
    if (name.endsWith('short')) {
        aliases.push(name.replace(/short$/, '.short'));
    }
    return aliases;
}
