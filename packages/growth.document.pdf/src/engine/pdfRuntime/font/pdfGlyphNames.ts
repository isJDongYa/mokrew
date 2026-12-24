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
import { pdfUnicodeFromUtf16BeHex } from './pdfUnicodeHex.js';
const GLYPH_NAME_MAP: Record<string, string> = {
    space: ' ',
    comma: ',',
    period: '.',
    colon: ':',
    semicolon: ';',
    slash: '/',
    parenleft: '(',
    parenright: ')',
    bracketleft: '[',
    bracketright: ']',
    braceleft: '{',
    braceright: '}',
    plus: '+',
    equal: '=',
    less: '<',
    greater: '>',
    question: '?',
    exclam: '!',
    at: '@',
    numbersign: '#',
    dollar: '$',
    percent: '%',
    ampersand: '&',
    asterisk: '*',
    underscore: '_',
    bar: '|',
    backslash: '\\',
    asciicircum: '^',
    asciitilde: '~',
    zero: '0',
    one: '1',
    two: '2',
    three: '3',
    four: '4',
    five: '5',
    six: '6',
    seven: '7',
    eight: '8',
    nine: '9',
    hyphen: '-',
    minus: '\u2212',
    endash: '\u2013',
    emdash: '\u2014',
    quoteleft: '\u2018',
    quoteright: '\u2019',
    quotedblleft: '\u201c',
    quotedblright: '\u201d',
    quotesingle: "'",
    quotedbl: '"',
    bullet: '\u2022',
    ellipsis: '\u2026',
    copyright: '\u00a9',
    registered: '\u00ae',
    multiply: '\u00d7',
    divide: '\u00f7',
    fi: 'fi',
    fl: 'fl',
    f_f_i: 'ffi',
    f_i: 'fi',
    f_l: 'fl',
    fshort: 'f',
    'f.short': 'f',
    uni00A0: '\u00a0',
    uni2009: '\u2009',
    Delta: '\u0394',
    summation: '\u2211',
    beta: '\u03b2',
    theta: '\u03b8',
    pi: '\u03c0',
};
export function glyphNameToUnicode(name: string): string | null {
    const normalized = name.replace(/[\s-]+/g, '');
    if (Object.hasOwn(GLYPH_NAME_MAP, name)) {
        return GLYPH_NAME_MAP[name] ?? null;
    }
    if (Object.hasOwn(GLYPH_NAME_MAP, normalized)) {
        return GLYPH_NAME_MAP[normalized] ?? null;
    }
    const uniMatch = /^uni([0-9A-Fa-f]{4,})$/.exec(name);
    if (uniMatch) {
        return pdfUnicodeFromUtf16BeHex(uniMatch[1] ?? '');
    }
    const uMatch = /^u([0-9A-Fa-f]{4,6})$/.exec(name);
    if (uMatch) {
        const codePoint = Number.parseInt(uMatch[1] ?? '', 16);
        return Number.isFinite(codePoint) && codePoint <= 0x10ffff ? String.fromCodePoint(codePoint) : null;
    }
    if (name.length === 1) {
        return name;
    }
    return null;
}
const UNICODE_TO_GLYPH_NAMES: Record<string, string[]> = {
    '\u00a0': ['space', 'uni00A0'],
    '\u00a1': ['exclamdown', 'uni00A1'],
    '\u00a2': ['cent', 'uni00A2'],
    '\u00a3': ['sterling', 'uni00A3'],
    '\u00a4': ['currency', 'uni00A4'],
    '\u00a5': ['yen', 'uni00A5'],
    '\u00a6': ['brokenbar', 'uni00A6'],
    '\u00a7': ['section', 'uni00A7'],
    '\u00a8': ['dieresis', 'uni00A8'],
    '\u00a9': ['copyright', 'uni00A9'],
    '\u00aa': ['ordfeminine', 'uni00AA'],
    '\u00ab': ['guillemotleft', 'uni00AB'],
    '\u00ac': ['logicalnot', 'uni00AC'],
    '\u00ad': ['hyphen', 'uni00AD'],
    '\u00ae': ['registered', 'uni00AE'],
    '\u00af': ['macron', 'uni00AF'],
    '\u00b0': ['degree', 'uni00B0'],
    '\u00b1': ['plusminus', 'uni00B1'],
    '\u00b2': ['twosuperior', 'uni00B2'],
    '\u00b3': ['threesuperior', 'uni00B3'],
    '\u00b4': ['acute', 'uni00B4'],
    '\u00b5': ['mu', 'uni00B5'],
    '\u00b6': ['paragraph', 'uni00B6'],
    '\u00b7': ['periodcentered', 'uni00B7'],
    '\u00b8': ['cedilla', 'uni00B8'],
    '\u00b9': ['onesuperior', 'uni00B9'],
    '\u00ba': ['ordmasculine', 'uni00BA'],
    '\u00bb': ['guillemotright', 'uni00BB'],
    '\u00bc': ['onequarter', 'uni00BC'],
    '\u00bd': ['onehalf', 'uni00BD'],
    '\u00be': ['threequarters', 'uni00BE'],
    '\u00bf': ['questiondown', 'uni00BF'],
    '\u00c0': ['Agrave', 'uni00C0'],
    '\u00c1': ['Aacute', 'uni00C1'],
    '\u00c2': ['Acircumflex', 'uni00C2'],
    '\u00c3': ['Atilde', 'uni00C3'],
    '\u00c4': ['Adieresis', 'uni00C4'],
    '\u00c5': ['Aring', 'uni00C5'],
    '\u00c6': ['AE', 'uni00C6'],
    '\u00c7': ['Ccedilla', 'uni00C7'],
    '\u00c8': ['Egrave', 'uni00C8'],
    '\u00c9': ['Eacute', 'uni00C9'],
    '\u00ca': ['Ecircumflex', 'uni00CA'],
    '\u00cb': ['Edieresis', 'uni00CB'],
    '\u00cc': ['Igrave', 'uni00CC'],
    '\u00cd': ['Iacute', 'uni00CD'],
    '\u00ce': ['Icircumflex', 'uni00CE'],
    '\u00cf': ['Idieresis', 'uni00CF'],
    '\u00d0': ['Eth', 'uni00D0'],
    '\u00d1': ['Ntilde', 'uni00D1'],
    '\u00d2': ['Ograve', 'uni00D2'],
    '\u00d3': ['Oacute', 'uni00D3'],
    '\u00d4': ['Ocircumflex', 'uni00D4'],
    '\u00d5': ['Otilde', 'uni00D5'],
    '\u00d6': ['Odieresis', 'uni00D6'],
    '\u00d7': ['multiply', 'uni00D7'],
    '\u00d8': ['Oslash', 'uni00D8'],
    '\u00d9': ['Ugrave', 'uni00D9'],
    '\u00da': ['Uacute', 'uni00DA'],
    '\u00db': ['Ucircumflex', 'uni00DB'],
    '\u00dc': ['Udieresis', 'uni00DC'],
    '\u00dd': ['Yacute', 'uni00DD'],
    '\u00de': ['Thorn', 'uni00DE'],
    '\u00df': ['germandbls', 'uni00DF'],
    '\u00e0': ['agrave', 'uni00E0'],
    '\u00e1': ['aacute', 'uni00E1'],
    '\u00e2': ['acircumflex', 'uni00E2'],
    '\u00e3': ['atilde', 'uni00E3'],
    '\u00e4': ['adieresis', 'uni00E4'],
    '\u00e5': ['aring', 'uni00E5'],
    '\u00e6': ['ae', 'uni00E6'],
    '\u00e7': ['ccedilla', 'uni00E7'],
    '\u00e8': ['egrave', 'uni00E8'],
    '\u00e9': ['eacute', 'uni00E9'],
    '\u00ea': ['ecircumflex', 'uni00EA'],
    '\u00eb': ['edieresis', 'uni00EB'],
    '\u00ec': ['igrave', 'uni00EC'],
    '\u00ed': ['iacute', 'uni00ED'],
    '\u00ee': ['icircumflex', 'uni00EE'],
    '\u00ef': ['idieresis', 'uni00EF'],
    '\u00f0': ['eth', 'uni00F0'],
    '\u00f1': ['ntilde', 'uni00F1'],
    '\u00f2': ['ograve', 'uni00F2'],
    '\u00f3': ['oacute', 'uni00F3'],
    '\u00f4': ['ocircumflex', 'uni00F4'],
    '\u00f5': ['otilde', 'uni00F5'],
    '\u00f6': ['odieresis', 'uni00F6'],
    '\u00f7': ['divide', 'uni00F7'],
    '\u00f8': ['oslash', 'uni00F8'],
    '\u00f9': ['ugrave', 'uni00F9'],
    '\u00fa': ['uacute', 'uni00FA'],
    '\u00fb': ['ucircumflex', 'uni00FB'],
    '\u00fc': ['udieresis', 'uni00FC'],
    '\u00fd': ['yacute', 'uni00FD'],
    '\u00fe': ['thorn', 'uni00FE'],
    '\u00ff': ['ydieresis', 'uni00FF'],
    '\u2009': ['uni2009'],
    '\u2013': ['endash', 'uni2013'],
    '\u2014': ['emdash', 'uni2014'],
    '\u2018': ['quoteleft', 'uni2018'],
    '\u2019': ['quoteright', 'uni2019'],
    '\u201c': ['quotedblleft', 'uni201C'],
    '\u201d': ['quotedblright', 'uni201D'],
    '\u2022': ['bullet', 'uni2022'],
    '\u2026': ['ellipsis', 'uni2026'],
    '\u2122': ['trademark', 'uni2122'],
    '\u21d2': ['uni21D2'],
    '\u22ef': ['uni22EF'],
};
export function glyphNameCandidatesForUnicode(value: string): string[] {
    const first = Array.from(value)[0] ?? '';
    if (!first) {
        return [];
    }
    const mapped = UNICODE_TO_GLYPH_NAMES[first] ?? [];
    const codePoint = first.codePointAt(0);
    const unicodeName = typeof codePoint === 'number'
        ? `uni${codePoint.toString(16).toUpperCase().padStart(4, '0')}`
        : null;
    const literalName = first.length === 1 && /^[A-Za-z0-9]$/.test(first) ? first : null;
    return Array.from(new Set([
        ...mapped,
        ...(literalName ? [literalName] : []),
        ...(unicodeName ? [unicodeName] : []),
    ]));
}
