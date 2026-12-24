import { optionalField } from '@mokrew/contracts/field-values';
import type { PdfEnvironment } from '../pdfTypes.js';
import type { PdfColorContext, PdfFunctionContext, PdfFunctionStream, PdfImageEncodingContext } from '../pdfTypes.js';
import type { PdfDictValue, PdfIndirectObject, PdfStreamValue, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { decodePdfEmbeddedStreamData, pdfStreamStorageDictionary, resolvePdfStreamStorage } from '../filters/pdfEmbeddedStreamData.js';
import { decodePdfStreamData } from '../filters/pdfFilters.js';
import { evaluatePdfFunctionValue, } from '../functions/pdfFunctions.js';
import { resolvePdfValue as resolveValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfDict, isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';
export function decodePdfStream(stream: PdfStreamValue, objects: Map<string, PdfIndirectObject> | undefined = undefined): Buffer {
    return decodePdfEmbeddedStreamData(objects, stream);
}
export function createPdfFunctionContext(objects: Map<string, PdfIndirectObject>): PdfFunctionContext {
    return {
        resolveValue(value: PdfValue | undefined) {
            return typeof value === 'undefined' ? undefined : resolveValue(objects, value);
        },
        decodeStream(stream: PdfFunctionStream) {
            return decodePdfStream(stream, objects);
        },
    };
}
export function createPdfColorContext(objects: Map<string, PdfIndirectObject>, environmentBonds?: PdfEnvironment | undefined, renderingIntent?: string): PdfColorContext {
    const functionContext = createPdfFunctionContext(objects);
    return {
        ...functionContext,
        ...optionalField('environmentBonds', environmentBonds),
        ...optionalField('renderingIntent', renderingIntent),
        ...optionalField('proofSpace', environmentBonds?.pdfProofSpace),
        decodeStream(stream: PdfFunctionStream) {
            return decodePdfStream(stream, objects);
        },
        evaluateFunction(value: PdfValue | undefined, inputs: number[]) {
            return evaluatePdfFunctionValue(functionContext, value, inputs);
        },
    };
}
export function createPdfImageEncodingContext(objects: Map<string, PdfIndirectObject>, environmentBonds?: PdfEnvironment | undefined, resources?: PdfDictValue): PdfImageEncodingContext {
    const resolve = (value: PdfValue | undefined) => value === undefined ? undefined : resolveValue(objects, value);
    const resolveValues = (value: PdfValue | undefined) => {
        const direct = resolve(value);
        return Array.isArray(direct) ? direct.map(item => resolve(item) ?? null) : direct;
    };
    const filterDictionary = (dict: import('../pdfTypes.js').PdfFilterDict) => {
        const normalizeParams = (value: PdfValue | undefined) => {
            const params = resolve(value);
            if (!isPdfDict(params)) return params;
            const entries = Object.fromEntries(Object.entries(params.entries).map(([key, item]) => [key,resolveValues(item) ?? null]));
            const globals = entries.JBIG2Globals;
            if (isPdfStream(globals) && globals.dict.entries.Filter !== undefined) {
                const resolvedFilter = resolveValues(globals.dict.entries.Filter);
                const resolvedDict = { kind:'dict' as const, entries:{...globals.dict.entries,Filter:resolvedFilter,
                    DecodeParms:resolveValues(globals.dict.entries.DecodeParms ?? globals.dict.entries.DP)} };
                entries.JBIG2Globals = { ...globals, data:decodePdfStreamData(globals.data,resolvedDict,{...optionalField('environmentBonds', environmentBonds)}) };
            }
            return { kind:'dict' as const, entries };
        };
        const rawParams = resolve(dict.entries.DecodeParms ?? dict.entries.DP);
        return { kind:'dict' as const, entries:{ ...dict.entries,
            Width:resolve(dict.entries.Width), Height:resolve(dict.entries.Height), Filter:resolveValues(dict.entries.Filter),
            DecodeParms:Array.isArray(rawParams) ? rawParams.map(item=>normalizeParams(item) ?? null) : normalizeParams(rawParams),
        } };
    };
    const imageFilters = (dict: PdfDictValue) => resolveValues(pdfStreamStorageDictionary(dict).entries.Filter);
    const decodeStream = (stream: PdfFunctionStream, options: {withoutLastFilter?: boolean} = {}) => {
        const source = resolvePdfStreamStorage(objects, stream, { ...optionalField('environmentBonds', environmentBonds) });
        const dict = filterDictionary(source.dict);
        if (options.withoutLastFilter) {
            const rawFilters = dict.entries.Filter;
            dict.entries.Filter = (Array.isArray(rawFilters) ? rawFilters : rawFilters === undefined ? [] : [rawFilters]).slice(0,-1);
            const params = dict.entries.DecodeParms;
            dict.entries.DecodeParms = (Array.isArray(params) ? params : params===undefined ? [] : [params]).slice(0,-1);
        }
        return decodePdfStreamData(source.data,dict,source.options);
    };
    return { objects, ...(resources !== undefined && { resources }), resolve, resolveValues, imageFilters, decodeStream, colorContext: createPdfColorContext(objects,environmentBonds) };
}
