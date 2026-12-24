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
import { omitUndefined } from '@mokrew/contracts/field-values';
import type { PdfFilterDict, PdfStreamDecodeResult } from '../pdfTypes.js';
import { brotliDecompressSync, inflateSync, constants as zlibConstants } from 'node:zlib';
import { decodePdfAscii85, decodePdfAsciiHex, decodePdfRunLength, } from './pdfAsciiFilters.js';
import { decodePdfCcittFaxData } from '../codec/ccitt/pdfCcitt.js';
import { decodePdfDctData } from '../codec/pdfDct.js';
import { decodePdfJbig2Data } from '../codec/pdfJbig2.js';
import { decodePdfJpxData } from '../codec/pdfJpx.js';
import { decodePdfLzw } from './pdfLzwFilter.js';
import { applyPdfPredictor } from './pdfPredictors.js';
import { isPdfDict, isPdfName, isPdfStream, } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfCryptParameterName } from '../document/pdfCryptParameters.js';
import { PDF_STREAM_DECODE_LIMITS, pdfStreamOutputLimit } from '@mokrew/document/pdf/filters/pdfStreamLimits';
export { PDF_STREAM_DECODE_LIMITS };
function numericFilterValue(value: unknown): number | null {
    return typeof value === 'number' && Number.isFinite(value) ? value : null;
}
export function canonicalPdfStreamFilterName(filter: string): string {
    const aliases: Record<string, string> = {
        AHx: 'ASCIIHexDecode',
        A85: 'ASCII85Decode',
        LZW: 'LZWDecode',
        Fl: 'FlateDecode',
        RL: 'RunLengthDecode',
        CCF: 'CCITTFaxDecode',
        DCT: 'DCTDecode',
    };
    return aliases[filter] ?? filter;
}
export function isPdfStreamFilterDecoded(filter: string): boolean {
    return [
        'ASCIIHexDecode',
        'ASCII85Decode',
        'LZWDecode',
        'FlateDecode',
        'BrotliDecode',
        'RunLengthDecode',
        'DCTDecode',
        'CCITTFaxDecode',
        'JPXDecode',
        'JBIG2Decode',
        'Crypt',
    ].includes(canonicalPdfStreamFilterName(filter));
}
export function getPdfStreamFilters(dict: PdfFilterDict): string[] {
    const filter = dict.entries.Filter;
    if (isPdfName(filter)) {
        return [filter.value];
    }
    if (Array.isArray(filter)) {
        return filter.filter(isPdfName).map((entry) => entry.value);
    }
    return [];
}
export function getPdfStreamDecodeParams(dict: PdfFilterDict): Array<PdfFilterDict | null> {
    const params = dict.entries.DecodeParms ?? dict.entries.DP;
    if (isPdfDict(params)) {
        return [params];
    }
    if (Array.isArray(params)) {
        return params.map((entry) => (isPdfDict(entry) ? entry : null));
    }
    return [];
}
function ccittFaxKValue(params: PdfFilterDict | null | undefined): number {
    const value = params?.entries.K;
    return typeof value === 'number' && Number.isFinite(value) ? Math.floor(value) : 0;
}
function isCcittFaxDecodeSupported(params: PdfFilterDict | null | undefined): boolean {
    return Number.isFinite(ccittFaxKValue(params));
}
function isIdentityCryptFilter(dict: PdfFilterDict,index: number): boolean {
    const raw=dict.entries.DecodeParms ?? dict.entries.DP;
    const params=Array.isArray(raw)?raw[index]:raw;
    if (index!==0) return false;
    try { return pdfCryptParameterName(params)==='Identity'; }
    catch { return false; }
}
function jbig2Globals(params: PdfFilterDict | null | undefined): Buffer | undefined {
    const globals = params?.entries.JBIG2Globals;
    return isPdfStream(globals) ? globals.data : undefined;
}
export function getUnsupportedPdfStreamFilters(dict: PdfFilterDict): string[] {
    const filters = getPdfStreamFilters(dict);
    const decodeParams = getPdfStreamDecodeParams(dict);
    return filters.flatMap((filter, index) => {
        const canonicalFilter = canonicalPdfStreamFilterName(filter);
        if (!isPdfStreamFilterDecoded(canonicalFilter)) {
            return [canonicalFilter];
        }
        if (canonicalFilter === 'CCITTFaxDecode' && !isCcittFaxDecodeSupported(decodeParams[index])) {
            return [canonicalFilter];
        }
        if (canonicalFilter === 'Crypt' && !isIdentityCryptFilter(dict,index)) {
            return [canonicalFilter];
        }
        return [];
    });
}
type DecodeLimits = { [K in keyof typeof PDF_STREAM_DECODE_LIMITS]:number };
export type PdfStreamDecodeOptions = {
    limits?:Partial<DecodeLimits>;
    strict?:boolean;
};
export function decodePdfStreamDataWithDiagnostics(data: Buffer, dict: PdfFilterDict, options: PdfStreamDecodeOptions = {}): PdfStreamDecodeResult {
    const rawFilters = dict.entries.Filter;
    const list=Array.isArray(rawFilters) ? rawFilters : rawFilters==null ? [] : [rawFilters];
    const invalid=list.findIndex(item=>!isPdfName(item));
    // Never compact the list ahead of DecodeParms. That changes the decoder
    // receiving each parameter dictionary after a malformed name.
    if (invalid!==-1) throw Object.assign(new TypeError('Invalid PDF filter at index '+invalid),
        {code:'pdf-filter.invalid-name',filterIndex:invalid});
    const diagnostics: NonNullable<PdfStreamDecodeResult["diagnostics"]>=[];
    const filters = getPdfStreamFilters(dict);
    const decodeParams = getPdfStreamDecodeParams(dict);
    const limits = pdfStreamDecodeLimits(options.limits);
    if (filters.length > limits.maxFilterCount) {
        throw new RangeError(`PDF stream filter count exceeds the resource budget (${filters.length} > ${limits.maxFilterCount})`);
    }
    const outputLimit = pdfStreamOutputLimit(data.length, limits);
    assertPdfStreamOutputBudget(data.length, outputLimit, limits);
    let decoded = data;
    const appliedFilters: string[] = [];
    const unsupportedFilters: string[] = [];
    for (const [index, filter] of filters.entries()) {
        const canonicalFilter = canonicalPdfStreamFilterName(filter);
        const params = decodeParams[index];
        const report=(reason: string,offset: number)=>{
            const diagnostic={code:'pdf-filter.'+reason,filter:canonicalFilter,filterIndex:index,offset};
            if (options.strict) throw Object.assign(new Error('Invalid '+canonicalFilter+' at byte '+offset+' ('+reason+')'),diagnostic);
            diagnostics.push(diagnostic);
        };
        if (canonicalFilter === 'FlateDecode') {
            decoded = applyPdfPredictor(decodePdfCompressed(decoded, outputLimit, 'Flate', inflateSync), params);
        }
        else if (canonicalFilter === 'BrotliDecode') {
            decoded = applyPdfPredictor(decodePdfCompressed(decoded, outputLimit, 'Brotli', brotliDecompressSync, {
                [zlibConstants.BROTLI_DECODER_PARAM_LARGE_WINDOW]: 1,
            }), params);
        }
        else if (canonicalFilter === 'ASCIIHexDecode') {
            decoded = decodePdfAsciiHex(decoded, report);
        }
        else if (canonicalFilter === 'ASCII85Decode') {
            decoded = decodePdfAscii85(decoded, outputLimit.maximum, report);
        }
        else if (canonicalFilter === 'RunLengthDecode') {
            decoded = decodePdfRunLength(decoded, outputLimit.maximum, report);
        }
        else if (canonicalFilter === 'LZWDecode') {
            const early=params?.entries.EarlyChange ?? 1;
            if (early!==0 && early!==1) report('early-change',0);
            decoded = applyPdfPredictor(decodePdfLzw(decoded, early === 0 ? 0 : 1, outputLimit.maximum), params);
        }
        else if (canonicalFilter === 'DCTDecode') {
            decoded = decodePdfDctData(decoded, outputLimit.maximum, numericFilterValue(params?.entries.ColorTransform));
        }
        else if (canonicalFilter === 'JPXDecode') {
            decoded = decodePdfJpxData(decoded, outputLimit.maximum);
        }
        else if (canonicalFilter === 'JBIG2Decode') {
            assertPdfStreamOutputBudget(Math.ceil((numericFilterValue(dict.entries.Width) ?? 0) / 8)
                * (numericFilterValue(dict.entries.Height) ?? 0), outputLimit, limits);
            decoded = decodePdfJbig2Data(decoded, omitUndefined({
                width: numericFilterValue(dict.entries.Width) ?? 0,
                height: numericFilterValue(dict.entries.Height) ?? 0,
                globals: jbig2Globals(params),
            }));
        }
        else if (canonicalFilter === 'CCITTFaxDecode' && isCcittFaxDecodeSupported(params)) {
            decoded = decodePdfCcittFaxData(decoded, {
                kind: 'dict' as const, entries: { Height: dict.entries.Height ?? null, DecodeParms: isPdfDict(params) ? params : null },
            }, outputLimit.maximum);
        }
        else if (canonicalFilter !== 'Crypt' || !isIdentityCryptFilter(dict,index)) {
            unsupportedFilters.push(canonicalFilter);
            break;
        }
        assertPdfStreamOutputBudget(decoded.length, outputLimit, limits);
        appliedFilters.push(canonicalFilter);
    }
    return { data: decoded, appliedFilters, unsupportedFilters, ...(diagnostics.length ? {diagnostics} : {}) };
}

function pdfStreamDecodeLimits(value: Partial<DecodeLimits> = {}) {
    const limits = { ...PDF_STREAM_DECODE_LIMITS, ...value };
    if (!Number.isSafeInteger(limits.maxFilterCount) || limits.maxFilterCount < 0) {
        throw new TypeError('PDF stream maxFilterCount resource budget must be a non-negative safe integer');
    }
    if (!Number.isSafeInteger(limits.maxDecodedBytes) || limits.maxDecodedBytes < 1) {
        throw new TypeError('PDF stream maxDecodedBytes resource budget must be a positive safe integer');
    }
    if (!Number.isFinite(limits.maxExpansionRatio) || limits.maxExpansionRatio <= 0) {
        throw new TypeError('PDF stream maxExpansionRatio resource budget must be positive and finite');
    }
    if (!Number.isSafeInteger(limits.minimumExpansionBytes) || limits.minimumExpansionBytes < 0) {
        throw new TypeError('PDF stream minimumExpansionBytes resource budget must be a non-negative safe integer');
    }
    return limits;
}

function assertPdfStreamOutputBudget(length: number, outputLimit: { maximum: number; reason: string; }, limits: DecodeLimits) {
    if (length <= outputLimit.maximum) return;
    if (outputLimit.reason === 'expansion ratio') {
        throw new RangeError(`PDF stream expansion ratio exceeds the resource budget (${length} bytes; ratio ${limits.maxExpansionRatio})`);
    }
    throw new RangeError(`PDF stream decoded bytes exceed the resource budget (${length} > ${limits.maxDecodedBytes})`);
}

function decodePdfCompressed(data: Buffer, outputLimit: { maximum: number; reason: string; }, name: string, decompress: typeof inflateSync | typeof brotliDecompressSync, params?: Record<number,number>) {
    try {
        const decoded = decompress(data, {
            info: true, maxOutputLength: outputLimit.maximum,
            ...(params ? { params } : {}),
        });
        if (!decoded || typeof decoded!=='object' || !Buffer.isBuffer(decoded.buffer) || !('engine' in decoded)
            || !decoded.engine || typeof decoded.engine!=='object' || !('bytesWritten' in decoded.engine)) {
            throw new Error('PDF ' + name + ' stream decoder did not report input size');
        }
        if (decoded.engine.bytesWritten !== data.length) throw new Error('PDF ' + name + ' stream has trailing bytes');
        return decoded.buffer;
    }
    catch (error) {
        if (error instanceof Error && 'code' in error && error.code === 'ERR_BUFFER_TOO_LARGE') throw new RangeError('PDF ' + name + ' stream exceeds the resource budget', { cause: error });
        throw error;
    }
}
export function decodePdfStreamData(data: Buffer, dict: PdfFilterDict, options: PdfStreamDecodeOptions = {}): Buffer {
    const decoded = decodePdfStreamDataWithDiagnostics(data, dict, options);
    if (decoded.unsupportedFilters.length > 0) {
        throw new Error(`Unsupported PDF stream filters: ${decoded.unsupportedFilters.join(', ')}`);
    }
    return decoded.data;
}
