import type { PdfFontDefinition } from '../pdfTypes.js';
import type { PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
// Font metrics adapted into TypeScript from Mozilla PDF.js (Apache-2.0).
// See LICENSES/third-party/datasets/pdf-tables.txt for the upstream notices.
import { pdfArrayValue as arrayValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
const TIMES_ROMAN_WIDTHS: Record<string, number> = {
    space: 250,
    exclam: 333,
    quotedbl: 408,
    numbersign: 500,
    dollar: 500,
    percent: 833,
    ampersand: 778,
    quoteright: 333,
    parenleft: 333,
    parenright: 333,
    asterisk: 500,
    plus: 564,
    comma: 250,
    hyphen: 333,
    period: 250,
    slash: 278,
    zero: 500,
    one: 500,
    two: 500,
    three: 500,
    four: 500,
    five: 500,
    six: 500,
    seven: 500,
    eight: 500,
    nine: 500,
    colon: 278,
    semicolon: 278,
    less: 564,
    equal: 564,
    greater: 564,
    question: 444,
    at: 921,
    A: 722,
    B: 667,
    C: 667,
    D: 722,
    E: 611,
    F: 556,
    G: 722,
    H: 722,
    I: 333,
    J: 389,
    K: 722,
    L: 611,
    M: 889,
    N: 722,
    O: 722,
    P: 556,
    Q: 722,
    R: 667,
    S: 556,
    T: 611,
    U: 722,
    V: 722,
    W: 944,
    X: 722,
    Y: 722,
    Z: 611,
    bracketleft: 333,
    backslash: 278,
    bracketright: 333,
    asciicircum: 469,
    underscore: 500,
    quoteleft: 333,
    a: 444,
    b: 500,
    c: 444,
    d: 500,
    e: 444,
    f: 333,
    g: 500,
    h: 500,
    i: 278,
    j: 278,
    k: 500,
    l: 278,
    m: 778,
    n: 500,
    o: 500,
    p: 500,
    q: 500,
    r: 333,
    s: 389,
    t: 278,
    u: 500,
    v: 500,
    w: 722,
    x: 500,
    y: 500,
    z: 444,
    braceleft: 480,
    bar: 200,
    braceright: 480,
    asciitilde: 541,
};
const HELVETICA_WIDTHS: Record<string, number> = {
    space: 278,
    exclam: 278,
    quotedbl: 355,
    numbersign: 556,
    dollar: 556,
    percent: 889,
    ampersand: 667,
    quoteright: 222,
    parenleft: 333,
    parenright: 333,
    asterisk: 389,
    plus: 584,
    comma: 278,
    hyphen: 333,
    period: 278,
    slash: 278,
    zero: 556,
    one: 556,
    two: 556,
    three: 556,
    four: 556,
    five: 556,
    six: 556,
    seven: 556,
    eight: 556,
    nine: 556,
    colon: 278,
    semicolon: 278,
    less: 584,
    equal: 584,
    greater: 584,
    question: 556,
    at: 1015,
    A: 667,
    B: 667,
    C: 722,
    D: 722,
    E: 667,
    F: 611,
    G: 778,
    H: 722,
    I: 278,
    J: 500,
    K: 667,
    L: 556,
    M: 833,
    N: 722,
    O: 778,
    P: 667,
    Q: 778,
    R: 722,
    S: 667,
    T: 611,
    U: 722,
    V: 667,
    W: 944,
    X: 667,
    Y: 667,
    Z: 611,
    bracketleft: 278,
    backslash: 278,
    bracketright: 278,
    asciicircum: 469,
    underscore: 556,
    quoteleft: 222,
    a: 556,
    b: 556,
    c: 500,
    d: 556,
    e: 556,
    f: 278,
    g: 556,
    h: 556,
    i: 222,
    j: 222,
    k: 500,
    l: 222,
    m: 833,
    n: 556,
    o: 556,
    p: 556,
    q: 556,
    r: 333,
    s: 500,
    t: 278,
    u: 556,
    v: 500,
    w: 722,
    x: 500,
    y: 500,
    z: 500,
    braceleft: 334,
    bar: 260,
    braceright: 334,
    asciitilde: 584,
};
// Helvetica advance widths for WinAnsi codes 127–255, in glyph space units.
// Source: Adobe Helvetica AFM metrics, as tabulated by Mozilla PDF.js (Apache-2.0).
const HELVETICA_EXTENDED_WIN_ANSI_WIDTHS = [
    350,
    556, 350, 222, 556, 333, 1000, 556, 556, 333, 1000, 667, 333, 1000, 350, 611, 350,
    350, 222, 222, 333, 333, 350, 556, 1000, 333, 1000, 500, 333, 944, 350, 500, 667,
    278, 333, 556, 556, 556, 556, 260, 556, 333, 737, 370, 556, 584, 333, 737, 333,
    400, 584, 333, 333, 333, 556, 537, 278, 333, 333, 365, 556, 834, 834, 834, 611,
    667, 667, 667, 667, 667, 667, 1000, 722, 667, 667, 667, 667, 278, 278, 278, 278,
    722, 722, 778, 778, 778, 778, 778, 584, 778, 722, 722, 722, 722, 667, 667, 611,
    556, 556, 556, 556, 556, 556, 889, 500, 556, 556, 556, 556, 278, 278, 278, 278,
    556, 556, 556, 556, 556, 556, 556, 584, 611, 556, 556, 556, 556, 500, 556, 500,
];

export function pdfHelveticaWinAnsiWidths(encodingGlyphNames: readonly string[]) {
    const printable = Array.from({length:95},(_, index)=>{
        const glyph = encodingGlyphNames[32 + index];
        if (glyph === 'quotesingle') return 191;
        if (glyph === 'grave') return 333;
        return glyph === undefined ? undefined : HELVETICA_WIDTHS[glyph];
    });
    return [...printable,...HELVETICA_EXTENDED_WIN_ANSI_WIDTHS];
}

// Standard Type 1 advances in thousandths of an em, independent of the
// chosen outline font. Only the differences from regular Helvetica are listed.
const HELVETICA_BOLD_WIDTHS = {
    ...HELVETICA_WIDTHS,
    A: 722,
    B: 722,
    J: 556,
    K: 722,
    L: 611,
    ampersand: 722,
    asciicircum: 584,
    at: 975,
    b: 611,
    bar: 280,
    braceleft: 389,
    braceright: 389,
    bracketleft: 333,
    bracketright: 333,
    c: 556,
    colon: 333,
    d: 611,
    exclam: 333,
    f: 333,
    g: 611,
    h: 611,
    i: 278,
    j: 278,
    k: 556,
    l: 278,
    m: 889,
    n: 611,
    o: 611,
    p: 611,
    q: 611,
    question: 611,
    quotedbl: 474,
    quoteleft: 278,
    quoteright: 278,
    r: 389,
    s: 556,
    semicolon: 333,
    t: 333,
    u: 611,
    v: 556,
    w: 778,
    x: 556,
    y: 556,
};
const STANDARD_TYPE1_WIDTHS: Record<string, Record<string, number> | number> = {
    Courier: 600,
    'Courier-Bold': 600,
    'Courier-BoldOblique': 600,
    'Courier-Oblique': 600,
    Helvetica: HELVETICA_WIDTHS,
    'Helvetica-Bold': HELVETICA_BOLD_WIDTHS,
    'Helvetica-BoldOblique': HELVETICA_BOLD_WIDTHS,
    'Helvetica-Oblique': HELVETICA_WIDTHS,
    'Times-Roman': TIMES_ROMAN_WIDTHS,
};
function standardType1Width(font: PdfFontDefinition, code: number): number | null {
    if (font.subtype !== 'Type1') {
        return null;
    }
    const widths = STANDARD_TYPE1_WIDTHS[font.displayName];
    if (typeof widths === 'number') {
        return widths;
    }
    const glyphName = font.encodingGlyphNames.get(code);
    if (!glyphName || !widths) {
        return null;
    }
    const width = widths[glyphName];
    return typeof width === 'number' && Number.isFinite(width) ? width : null;
}
function cidMetricValues<T>(value: PdfValue | undefined, components: number, metric: (values: PdfValue[]) => T | undefined) {
    const result=new Map<number, T>();
    const entries=arrayValue(value);
    const validCid=(value: unknown): value is number => typeof value==='number' && Number.isInteger(value) && value>=0 && value<=65535;
    for(let index=0;index<entries.length;){
        const first=entries[index++];
        const next=entries[index++];
        if(Array.isArray(next)){
            if (!validCid(first)) continue;
            for(let i=0;i<next.length;i+=components){
                const item=metric(next.slice(i,i+components));
                const cid=first+i/components;
                if(validCid(cid) && item !== undefined) result.set(cid,item);
            }
        }
        else {
            const item=metric(entries.slice(index,index+components));
            index+=components;
            if(!validCid(first) || !validCid(next) || first>next || item === undefined) continue;
            for(let cid=first;cid<=next;cid++) result.set(cid,item);
        }
    }
    return result;
}
export function parsePdfCidWidthArray(value: PdfValue | undefined): Map<number, number> {
    return cidMetricValues(value,1,([width])=>typeof width==='number' && Number.isFinite(width) ? width : undefined);
}
export function parsePdfCidVerticalMetrics(value: PdfValue | undefined) {
    return cidMetricValues<[number,number,number]>(value,3,([advance,x,y])=>
        typeof advance==='number' && typeof x==='number' && typeof y==='number' && [advance,x,y].every(Number.isFinite)
            ? [advance,x,y] : undefined);
}
export function parsePdfCidDefaultVerticalMetrics(value: unknown): [number,number] {
    const tuple=arrayValue(value);
    const [y,advance] = tuple;
    return tuple.length===2 && typeof y === "number" && typeof advance === "number" && Number.isFinite(y) && Number.isFinite(advance)
        ? [y,advance] : [880,-1000];
}
export function pdfGlyphVerticalMetrics(font: PdfFontDefinition,cid: number,width: number): [number,number,number] {
    const [originY,advance] = font.verticalDefault;
    return font.cidVerticalMetrics.get(cid) ?? [advance,width/2,originY];
}
export function pdfGlyphWidth(font: PdfFontDefinition, code: number, decoded?: string): number {
    const cidWidth = font.cidWidths.get(code);
    if (typeof cidWidth === 'number' && Number.isFinite(cidWidth)) {
        return cidWidth;
    }
    const width = font.widths[code - font.firstChar];
    // Type 3 widths are expressed in the glyph coordinate system. Only
    // the displacement component of FontMatrix participates in advancing.
    if (font.subtype === 'Type3') {
        const scale = font.type3FontMatrix?.[0] ?? .001;
        return (width!==undefined && Number.isFinite(width) ? width : font.defaultWidth) * (scale * 1000);
    }
    if (typeof width === 'number' && Number.isFinite(width)) {
        return width;
    }
    const standard = standardType1Width(font, code);
    if (standard !== null) return standard;
    if (font.standardOutline && font.cffFont?.advanceWidth) {
        const name = font.encodingGlyphNames.get(code);
        const point = decoded?.codePointAt(0);
        const index = (name ? font.cffFont.glyphIndexForGlyphName(name) : null)
            ?? (point === undefined ? null : font.cffFont.glyphIndexForCodePoint?.(point));
        const advance = index == null ? null : font.cffFont.advanceWidth(index);
        if (advance !== null) return advance * 1000 / font.cffFont.unitsPerEm;
    }
    if (font.subtype === 'Type1' && font.fontSource === 'standard-font' && decoded && font.trueTypeFont?.advanceWidth) {
        const point = decoded.codePointAt(0);
        if (point===undefined) return font.defaultWidth;
        const glyph = font.trueTypeFont.glyphIndexForCodePoint(point);
        const advance = glyph === null ? null : font.trueTypeFont.advanceWidth(glyph);
        if (advance !== null) return advance * 1000 / font.trueTypeFont.unitsPerEm;
    }
    return font.defaultWidth;
}
