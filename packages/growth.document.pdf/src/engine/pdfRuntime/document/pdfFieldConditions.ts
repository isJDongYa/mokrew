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
import type { PdfValue, PdfDictValue } from '@mokrew/document/pdf/syntax/pdfValues';
import type { PdfDocumentModel } from './pdfDocumentModel.js';
import { isPdfDict, isPdfName, isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';

export type PdfFieldCondition =
    | {all: readonly PdfFieldCondition[]}
    | {any: readonly PdfFieldCondition[]}
    | {not: PdfFieldCondition}
    | {version: 'exact' | 'before' | 'since'; number: number}
    | {standardFont: boolean}
    | {nonEmptyDictionary: string}
    | {key: string; compare: 'ge'|'le'; value: number}
    | {key: string; equals?: string | number | boolean}
    | {tagged: boolean};

const baseFonts=new Set([
    'Times-Roman','Times-Bold','Times-Italic','Times-BoldItalic',
    'Courier','Courier-Bold','Courier-Oblique','Courier-BoldOblique',
    'Helvetica','Helvetica-Bold','Helvetica-Oblique','Helvetica-BoldOblique','Symbol','ZapfDingbats',
]);

// Resolve from the dictionary that owns the entry. An adjacent dictionary
// with the same field name must not affect the decision on this revision.
export function pdfFieldContainer(value: PdfValue | undefined,path:readonly (string|number)[]) {
    for (const part of path.slice(0,-1)) {
        const members=Array.isArray(value)?value:isPdfStream(value)?value.dict.entries:isPdfDict(value)?value.entries:undefined;
        if (!members || !Object.hasOwn(members,part)) return;
        value=Array.isArray(members) ? (typeof part==='number'?members[part]:undefined) : members[part];
    }
    return Array.isArray(value)?value:isPdfStream(value)?value.dict.entries:isPdfDict(value)?value.entries:undefined;
}

export function matchesPdfFieldCondition(model: PdfDocumentModel, entries:PdfDictValue['entries'], version:number, rule:PdfFieldCondition):boolean {
    const matches=(item:PdfFieldCondition)=>matchesPdfFieldCondition(model,entries,version,item);
    if ('all' in rule) return rule.all.every(matches);
    if ('any' in rule) return rule.any.some(matches);
    if ('not' in rule) return !matches(rule.not);
    if ('version' in rule) return rule.version==='exact' ? version===rule.number :
        rule.version==='before' ? version<rule.number : version>=rule.number;
    if ('tagged' in rule) {
        const info=model.resolve(model.catalog.entries.MarkInfo);
        return (isPdfDict(info) && model.resolve(info.entries.Marked)===true)===rule.tagged;
    }
    const get=(key:string)=>Object.hasOwn(entries,key)?model.resolve(entries[key]):undefined;
    if ('nonEmptyDictionary' in rule) {
        const v=get(rule.nonEmptyDictionary);
        return isPdfDict(v) && Object.values(v.entries).some(entry=>model.resolve(entry)!=null);
    }
    if ('standardFont' in rule) {
        const type=get('Subtype'),base=get('BaseFont');
        return (isPdfName(type) && type.value==='Type1' && isPdfName(base) && baseFonts.has(base.value))===rule.standardFont;
    }
    const value=get(rule.key);
    if ('compare' in rule) return typeof value==='number' && (rule.compare==='ge' ? value>=rule.value : value<=rule.value);
    if (rule.equals===undefined) return value!=null;
    return typeof rule.equals==='string' ? isPdfName(value) && value.value===rule.equals : rule.equals===value;
}
