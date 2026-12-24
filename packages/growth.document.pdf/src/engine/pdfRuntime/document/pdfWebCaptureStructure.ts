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
import { optionalField } from '@mokrew/contracts/field-values';
import {
    collectPdfNameTree, pdfStructureResolvedArray, pdfStructureResolvedDict, pdfStructureResolvedValue, pdfStructureStringValue,
} from './pdfDocumentStructureHelpers.js';
import { pdfNameValue, pdfNumericValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { type PdfDictValue, type PdfValue, isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';

export function extractPdfWebCapture(document: import('./pdfDocumentModel.js').PdfDocumentModel) {
    const info = pdfStructureResolvedDict(document,document.catalog.entries.SpiderInfo);
    if (!info) return undefined;
    const names = pdfStructureResolvedDict(document,document.catalog.entries.Names);
    const get = (value: PdfValue | undefined) => pdfStructureResolvedValue(document,value);
    const text = (value: PdfValue | undefined) => pdfStructureStringValue(get(value));
    const recordSource = (value: PdfValue | undefined) => {
        const source = pdfStructureResolvedDict(document,value);
        if (!source) return [];
        const alias = pdfStructureResolvedDict(document,source.entries.AU);
        const url = alias ? text(alias.entries.U) : text(source.entries.AU);
        if (!url) return [];
        const chains = pdfStructureResolvedArray(document,alias?.entries.C).flatMap((value: PdfValue | undefined) => {
            const chain = pdfStructureResolvedArray(document,value).map(text).filter(Boolean);
            return chain.length ? [chain] : [];
        });
        return [{url,chains,retrieved:text(source.entries.TS),expires:text(source.entries.E)}];
    };
    type CaptureSet = {
        subtype: 'SPS' | 'SIS'; title?: string; contentType?: string; captured?: string;
        objectCount: number; sources: ReturnType<typeof recordSource>;
    };
    const sets = new Map<PdfDictValue, CaptureSet>();
    for (const {value} of collectPdfNameTree(document,names?.entries.URLS).entries) {
        const resolved = get(value);
        for (const item of Array.isArray(resolved) ? resolved : [value]) {
            const set = pdfStructureResolvedDict(document,item);
            if (!set || sets.has(set)) continue;
            const subtype = pdfNameValue(get(set.entries.S));
            if (subtype!=='SPS' && subtype!=='SIS') continue;
            const source = get(set.entries.SI);
            sets.set(set,{
                subtype,...optionalField('title', text(set.entries.T)),...optionalField('contentType', text(set.entries.CT)),...optionalField('captured', text(set.entries.TS)),
                objectCount:pdfStructureResolvedArray(document,set.entries.O).length,
                sources:(Array.isArray(source) ? source : [set.entries.SI]).flatMap(recordSource),
            });
        }
    }
    const commands = pdfStructureResolvedArray(document,info.entries.C).flatMap((value: PdfValue | undefined) => {
        const command = pdfStructureResolvedDict(document,value);
        if(!command)return [];
        const url = text(command?.entries.URL);
        if (!url) return [];
        const posted = get(command.entries.P);
        const post = typeof posted==='string' ? 'inline' : isPdfStream(posted) ? 'stream' : undefined;
        const contentType = text(command.entries.CT) ?? 'application/x-www-form-urlencoded';
        return [{url,levels:pdfNumericValue(get(command.entries.L)) ?? 1,
            ...(post ? {method:'POST',contentType,payloadStorage:post} : {})}];
    });
    return {version:pdfNumericValue(get(info.entries.V)),commands,sets:[...sets.values()]};
}
