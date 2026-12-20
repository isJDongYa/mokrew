// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/codec/ccitt/pdfCcittParams.mjs
import { isPdfDict, } from '@mokrew/document/pdf/syntax/pdfValues';
function numericParam(dict, key, fallback) {
    const value = dict.entries[key];
    return typeof value === 'number' && Number.isFinite(value) ? value : fallback;
}
function booleanParam(dict, key, fallback) {
    const value = dict.entries[key];
    return typeof value === 'boolean' ? value : fallback;
}
export function decodePdfCcittParams(dict) {
    const raw = dict.entries.DecodeParms ?? dict.entries.DP;
    const params = Array.isArray(raw) ? raw[0] : raw;
    const paramsDict = isPdfDict(params) ? params : { kind: 'dict', entries: {} };
    return {
        columns: Math.max(1, Math.floor(numericParam(paramsDict, 'Columns', 1728))),
        rows: Math.max(0, Math.floor(numericParam(paramsDict, 'Rows', 0))),
        k: Math.floor(numericParam(paramsDict, 'K', 0)),
        blackIs1: booleanParam(paramsDict, 'BlackIs1', false),
        encodedByteAlign: booleanParam(paramsDict, 'EncodedByteAlign', false),
        endOfLine: booleanParam(paramsDict, 'EndOfLine', false),
        endOfBlock: booleanParam(paramsDict, 'EndOfBlock', true),
        // Keep the historical end-of-data fallback for senders that omit this key.
        requiresEndOfBlock: paramsDict.entries.EndOfBlock === true,
        damagedRowsBeforeError: Math.max(0, Math.floor(numericParam(paramsDict, 'DamagedRowsBeforeError', 0))),
    };
}
