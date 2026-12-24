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
import type { PdfFontDefinition } from '../pdfTypes.js';
import type { PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { hasKey } from '@mokrew/contracts/field-values';
import { pdfStandardWidths, pdfHelveticaExtendedWidths } from './pdfStandardEncodingTables.js';
import { pdfArrayValue as arrayValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
export function pdfHelveticaWinAnsiWidths(encodingGlyphNames: readonly string[]) {
    const printable = Array.from({length:95},(_, index)=>{
        const glyph = encodingGlyphNames[32 + index];
        if (glyph === 'quotesingle') return 191;
        if (glyph === 'grave') return 333;
        return hasKey(pdfStandardWidths.helvetica, glyph) ? pdfStandardWidths.helvetica[glyph] : undefined;
    });
    return [...printable,...pdfHelveticaExtendedWidths];
}

const STANDARD_TYPE1_WIDTHS: Record<string, Record<string, number> | number> = {
    Courier: 600,
    'Courier-Bold': 600,
    'Courier-BoldOblique': 600,
    'Courier-Oblique': 600,
    Helvetica: pdfStandardWidths.helvetica,
    'Helvetica-Bold': pdfStandardWidths.helveticaBold,
    'Helvetica-BoldOblique': pdfStandardWidths.helveticaBold,
    'Helvetica-Oblique': pdfStandardWidths.helvetica,
    'Times-Roman': pdfStandardWidths.timesRoman,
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
