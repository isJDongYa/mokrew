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
import type { PdfFilterDict } from '../pdfTypes.js';
import { isPdfDict, isPdfName, isPdfStream, type PdfIndirectObject, type PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { resolvePdfValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { decodePdfStreamData, type PdfStreamDecodeOptions } from './pdfFilters.js';

type ObjectTable = Parameters<typeof resolvePdfValue>[0];
type Stream = Extract<Parameters<typeof resolvePdfValue>[1], {kind:'stream'}>;

const embeddedLimit = 24 * 1024 * 1024;
const emptyObjects = new Map<string, PdfIndirectObject>();

function normalizedDictionary(objects: ObjectTable, dict: PdfFilterDict, options: PdfStreamDecodeOptions, withoutLastFilter = false) {
    const resolve = (value: PdfValue | undefined) => resolvePdfValue(objects, value);
    const resolveArray = (value: PdfValue | undefined) => {
        const entry = resolve(value);
        return Array.isArray(entry) ? entry.map(item=>resolve(item) ?? null) : entry;
    };
    const selected = (value: PdfValue | undefined) => withoutLastFilter
        ? (Array.isArray(value) ? value.slice(0,-1) : []) : value;
    const filters = selected(resolveArray(dict.entries.Filter));
    const params = selected(resolve(dict.entries.DecodeParms ?? dict.entries.DP));
    const normalParams = (value: PdfValue | undefined, index: number) => {
        const entry = resolve(value);
        if (!isPdfDict(entry)) return entry;
        const entries = Object.fromEntries(Object.entries(entry.entries).map(([key,item])=>[key,resolveArray(item) ?? null]));
        const filter = Array.isArray(filters) ? filters[index] : filters;
        const globals = entries.JBIG2Globals;
        // The symbol dictionary can have its own filter pipeline. Decode it once before parsing its header.
        if (isPdfName(filter) && filter.value === 'JBIG2Decode' && isPdfStream(globals) && globals.dict.entries.Filter != null) {
            const source = globals.dict.entries;
            const resolved = { kind:'dict' as const, entries:{ ...source, Filter:resolveArray(source.Filter),
                DecodeParms:resolveArray(source.DecodeParms ?? source.DP) } };
            entries.JBIG2Globals = { ...globals, data:decodePdfStreamData(globals.data,resolved,options) };
        }
        return { kind:'dict' as const, entries };
    };
    return { kind:'dict' as const, entries:{
        ...dict.entries,
        Width:resolve(dict.entries.Width),
        Height:resolve(dict.entries.Height),
        Filter:filters,
        DecodeParms:Array.isArray(params) ? params.map((item,index)=>normalParams(item,index) ?? null) : normalParams(params,0),
    } };
}

// Table 5 selects the file's filter pipeline whenever /F supplies the bytes.
export function pdfStreamStorageDictionary(dict: Stream['dict']) {
    return dict.entries.F == null ? dict : { kind:'dict' as const, entries:{
        ...dict.entries, Filter:dict.entries.FFilter, DecodeParms:dict.entries.FDecodeParms, DP:undefined,
    } };
}

export function resolvePdfStreamStorage(objects: ObjectTable, stream: Stream, options: PdfStreamDecodeOptions = {}) {
    if (stream.dict.entries.F == null) return { data:stream.data, dict:stream.dict, options };

    // The reader resolves only PDF-embedded files. A path or URL in /F is never opened here.
    const resolve = (value: Parameters<typeof resolvePdfValue>[1]) => resolvePdfValue(objects, value);
    const file = resolve(stream.dict.entries.F);
    const attachments = isPdfDict(file) ? resolve(file.entries.EF) : undefined;
    if (!isPdfDict(attachments)) throw new Error('PDF external stream has no embedded data');
    const payload = ['UF','F','Unix','DOS','Mac'].map(key=>resolve(attachments.entries[key])).find(isPdfStream);
    if (!payload || payload === stream || payload.dict.entries.F != null) {
        throw new Error('PDF external stream must resolve to a standalone embedded file');
    }
    const bounded = { ...options, limits:{
        ...options.limits,
        maxDecodedBytes:Math.min(options.limits?.maxDecodedBytes ?? embeddedLimit, embeddedLimit),
    } };
    const data = decodePdfStreamData(payload.data, normalizedDictionary(objects,payload.dict,bounded), bounded);
    return { data, dict:pdfStreamStorageDictionary(stream.dict), options:bounded };
}

export function decodePdfEmbeddedStreamData(objects: ObjectTable = emptyObjects, stream: Stream,
    options: PdfStreamDecodeOptions & { withoutLastFilter?: boolean } = {}) {
    const source = resolvePdfStreamStorage(objects,stream,options);
    const dict = normalizedDictionary(objects,source.dict,source.options,options.withoutLastFilter);
    return decodePdfStreamData(source.data,dict,source.options);
}
