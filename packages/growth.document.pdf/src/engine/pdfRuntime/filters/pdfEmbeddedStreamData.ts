import type { PdfEnvironment } from '../pdfTypes.js';
import { isPdfDict, isPdfStream, type PdfIndirectObject } from '@mokrew/document/pdf/syntax/pdfValues';
import { resolvePdfValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { decodePdfStreamData } from './pdfFilters.js';

type ObjectTable = Parameters<typeof resolvePdfValue>[0];
type Stream = Extract<Parameters<typeof resolvePdfValue>[1], {kind:'stream'}>;
type DecodeOptions = {
    environmentBonds?: PdfEnvironment;
    limits?: {
        maxDecodedBytes?: number;
        maxFilterCount?: number;
        maxExpansionRatio?: number;
        minimumExpansionBytes?: number;
    };
};

const embeddedLimit = 24 * 1024 * 1024;
const emptyObjects = new Map<string, PdfIndirectObject>();

function normalizedDictionary(objects: ObjectTable, dict: import("../pdfTypes.js").PdfFilterDict) {
    const resolve = (value: Parameters<typeof resolvePdfValue>[1]) => resolvePdfValue(objects, value);
    const resolveArray = (value: Parameters<typeof resolvePdfValue>[1]) => {
        const entry = resolve(value);
        return Array.isArray(entry) ? entry.map(item=>resolve(item) ?? null) : entry;
    };
    const normalParams = (value: Parameters<typeof resolvePdfValue>[1]) => {
        const entry = resolve(value);
        return isPdfDict(entry) ? { kind:'dict' as const, entries:Object.fromEntries(
            Object.entries(entry.entries).map(([key,item])=>[key,resolveArray(item) ?? null]),
        ) } : entry;
    };
    const params = resolve(dict.entries.DecodeParms ?? dict.entries.DP);
    return { kind:'dict' as const, entries:{
        ...dict.entries,
        Width:resolve(dict.entries.Width),
        Height:resolve(dict.entries.Height),
        Filter:resolveArray(dict.entries.Filter),
        DecodeParms:Array.isArray(params) ? params.map(item=>normalParams(item) ?? null) : normalParams(params),
    } };
}

// Table 5 selects the file's filter pipeline whenever /F supplies the bytes.
export function pdfStreamStorageDictionary(dict: Stream['dict']) {
    return dict.entries.F == null ? dict : { kind:'dict' as const, entries:{
        ...dict.entries, Filter:dict.entries.FFilter, DecodeParms:dict.entries.FDecodeParms, DP:undefined,
    } };
}

export function resolvePdfStreamStorage(objects: ObjectTable, stream: Stream, options: DecodeOptions = {}) {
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
    const data = decodePdfStreamData(payload.data, normalizedDictionary(objects,payload.dict), bounded);
    return { data, dict:pdfStreamStorageDictionary(stream.dict), options:bounded };
}

export function decodePdfEmbeddedStreamData(objects: ObjectTable = emptyObjects, stream: Stream, options: DecodeOptions = {}) {
    const source = resolvePdfStreamStorage(objects,stream,options);
    return decodePdfStreamData(source.data,normalizedDictionary(objects,source.dict),source.options);
}
