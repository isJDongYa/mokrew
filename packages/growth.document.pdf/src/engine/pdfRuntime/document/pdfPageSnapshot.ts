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
import { itemAt } from '@mokrew/contracts/field-values';
import type { PdfPageKind, PdfPageTextItemLike } from '../pdfTypes.js';
export function classifyPdfPage(hasText: boolean, imageCount: number): PdfPageKind {
    if (hasText && imageCount > 0)
        return 'mixed';
    if (hasText)
        return 'text';
    if (imageCount > 0)
        return 'image-heavy';
    return 'empty';
}
export function composePdfPageText<T extends PdfPageTextItemLike>(textItems: T[], visit?: (item:T,index:number,start:number)=>void): string {
    let output = '';
    let previous: PdfPageTextItemLike | null = null;
    for (const [index, item] of textItems.entries()) {
        if (!item.text) {
            continue;
        }
        const layout=item.layoutBreak;
        const continuous=layout && previous?.layoutBreak?.group===layout.group && previous.layoutBreak.index+1===layout.index;
        if (continuous) output+=layout.before;
        else if (previous) {
            const lineThreshold = Math.max(2, Math.min(previous.height || 0, item.height || 0) * 0.6);
            const differentLine = Number.isInteger(previous.readingLine) && Number.isInteger(item.readingLine)
                ? previous.readingLine!==item.readingLine : Math.abs(item.y-previous.y)>lineThreshold;
            if (differentLine) {
                output += '\n';
            } else if (item.spaceBefore) output += ' ';
        }
        if(layout?.index===0)output+=layout.before;
        visit?.(item,index,output.length);
        output += item.text;
        if(layout?.after)output+=layout.after;
        previous = item;
    }
    return visit ? output : output.trim();
}

export function searchPdfPageText(textItems: PdfPageTextItemLike[], pattern: RegExp, limit: number) {
    const segments: {index:number;start:number;end:number;source:"ocr"|"native"}[] = [];
    const text = composePdfPageText(textItems,(item,index: number,start)=>{
        segments.push({ index,start,end:start+item.text.length,source:item.source==='ocr' ? 'ocr' : 'native' });
    });
    const hits:{range:[number,number,number,number];source:'native'|'ocr'|'mixed';excerpt:string}[] = [];
    let first = 0;
    for (const match of text.matchAll(pattern)) {
        if (hits.length>=limit) return { hits,truncated:true };
        const start = match.index, end = start+match[0].length;
        while ((segments[first]?.end ?? Infinity)<=start) first++;
        const from = segments[first];
        if (!from || from.start>start) continue;
        let last = first;
        let ocr = from.source==='ocr', native = from.source==='native';
        while (itemAt(segments, last).end<end && last+1<segments.length) {
            const segment=itemAt(segments, ++last);
            ocr ||= segment.source==='ocr';
            native ||= segment.source==='native';
        }
        const to=itemAt(segments, last);
        if (to.end<end || to.start>=end) continue;
        hits.push({ range:[from.index,start-from.start,to.index,end-to.start], source:ocr ? native ? 'mixed' : 'ocr' : 'native',
            excerpt:text.slice(Math.max(0,start-24),end+40).replace(/\s+/gu,' ') });
    }
    return { hits,truncated:false };
}
