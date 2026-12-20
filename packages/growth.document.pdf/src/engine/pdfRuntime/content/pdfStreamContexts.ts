// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/content/pdfStreamContexts.mjs
import { decodePdfEmbeddedStreamData, pdfStreamStorageDictionary, resolvePdfStreamStorage } from '../filters/pdfEmbeddedStreamData.js';
import { decodePdfStreamData } from '../filters/pdfFilters.js';
import { evaluatePdfFunctionValue, } from '../functions/pdfFunctions.js';
import { resolvePdfValue as resolveValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfDict, isPdfStream } from '@mokrew/document/pdf/syntax/pdfValues';
export function decodePdfStream(stream, objects = undefined) {
    return decodePdfEmbeddedStreamData(objects, stream);
}
export function createPdfFunctionContext(objects) {
    return {
        resolveValue(value) {
            return typeof value === 'undefined' ? undefined : resolveValue(objects, value);
        },
        decodeStream(stream) {
            return decodePdfStream(stream, objects);
        },
    };
}
export function createPdfColorContext(objects, environmentBonds, renderingIntent) {
    const functionContext = createPdfFunctionContext(objects);
    return {
        ...functionContext,
        environmentBonds,
        renderingIntent,
        proofSpace:environmentBonds?.pdfProofSpace,
        decodeStream(stream) {
            return decodePdfStream(stream, objects);
        },
        evaluateFunction(value, inputs) {
            return evaluatePdfFunctionValue(functionContext, value, inputs);
        },
    };
}
export function createPdfImageEncodingContext(objects, environmentBonds, resources) {
    const resolve = value => value === undefined ? undefined : resolveValue(objects, value);
    const resolveValues = value => {
        const direct = resolve(value);
        return Array.isArray(direct) ? direct.map(resolve) : direct;
    };
    const filterDictionary = dict => {
        const normalizeParams = value => {
            const params = resolve(value);
            if (!isPdfDict(params)) return params;
            const entries = Object.fromEntries(Object.entries(params.entries).map(([key, item]) => [key,resolveValues(item)]));
            const globals = entries.JBIG2Globals;
            if (isPdfStream(globals) && globals.dict.entries.Filter !== undefined) {
                const resolvedFilter = resolveValues(globals.dict.entries.Filter);
                const resolvedDict = { kind:'dict', entries:{...globals.dict.entries,Filter:resolvedFilter,
                    DecodeParms:resolveValues(globals.dict.entries.DecodeParms ?? globals.dict.entries.DP)} };
                entries.JBIG2Globals = { ...globals, data:decodePdfStreamData(globals.data,resolvedDict,{environmentBonds}) };
            }
            return { kind:'dict', entries };
        };
        const rawParams = resolve(dict.entries.DecodeParms ?? dict.entries.DP);
        return { kind:'dict', entries:{ ...dict.entries,
            Width:resolve(dict.entries.Width), Height:resolve(dict.entries.Height), Filter:resolveValues(dict.entries.Filter),
            DecodeParms:Array.isArray(rawParams) ? rawParams.map(normalizeParams) : normalizeParams(rawParams),
        } };
    };
    const imageFilters = dict => resolveValues(pdfStreamStorageDictionary(dict).entries.Filter);
    const decodeStream = (stream, options = {}) => {
        const source = resolvePdfStreamStorage(objects, stream, { environmentBonds });
        const dict = filterDictionary(source.dict);
        if (options.withoutLastFilter) {
            const rawFilters = dict.entries.Filter;
            dict.entries.Filter = (Array.isArray(rawFilters) ? rawFilters : [rawFilters]).slice(0,-1);
            const params = dict.entries.DecodeParms;
            dict.entries.DecodeParms = (Array.isArray(params) ? params : [params]).slice(0,-1);
        }
        return decodePdfStreamData(source.data,dict,source.options);
    };
    return { objects, resources, resolve, resolveValues, imageFilters, decodeStream, colorContext: createPdfColorContext(objects,environmentBonds) };
}
