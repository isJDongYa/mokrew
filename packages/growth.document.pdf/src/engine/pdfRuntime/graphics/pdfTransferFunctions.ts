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
import type { PdfFunctionStream, PdfScalarTransferFunctionSnapshot, PdfTransferFunctionSnapshot } from '../pdfTypes.js';
import type { PdfIndirectObject, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { decodePdfEmbeddedStreamData } from '../filters/pdfEmbeddedStreamData.js';
import { evaluatePdfFunctionValue, } from '../functions/pdfFunctions.js';
import { pdfNameValue, resolvePdfValue, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfRef, objectKey, } from '@mokrew/document/pdf/syntax/pdfValues';
function sourceSnapshot(value: PdfValue | undefined): string | undefined {
    return isPdfRef(value) ? objectKey(value.objectNumber, value.generationNumber).replace(' ', ':') : undefined;
}
function sampledPdfTransferFunction(objects: Map<string, PdfIndirectObject>, value: PdfValue, minimum: number): PdfScalarTransferFunctionSnapshot | null {
    const context = {
        resolveValue(input: PdfValue | undefined) {
            return typeof input === 'undefined' ? undefined : resolvePdfValue(objects, input);
        },
        decodeStream(stream: PdfFunctionStream) {
            const pdfStream = stream;
            return decodePdfEmbeddedStreamData(objects,pdfStream);
        },
    };
    const samples: number[] = [];
    for (let index = 0; index < 256; index += 1) {
        const output = evaluatePdfFunctionValue(context, value, [index / 255]);
        if (!output) {
            return null;
        }
        const sample = output[0];
        if (sample===undefined || !Number.isFinite(sample)) return null;
        samples.push(Math.max(minimum, Math.min(1, sample)));
    }
    return {
        kind: 'lookup',
        samples,
        ...(sourceSnapshot(value) ? { ...optionalField('source', sourceSnapshot(value)) } : {}),
    };
}
function transferCurve(objects: Map<string, PdfIndirectObject>, value: PdfValue, resolved: PdfValue | undefined, options: { allowDefault?: boolean; minimum?: number; }) {
    const name = pdfNameValue(resolved);
    if (name === 'Identity') {
        return { kind: 'identity' as const };
    }
    if (name === 'Default') {
        return options.allowDefault === false ? null : { kind: 'default' as const };
    }
    if (resolved == null || Array.isArray(resolved)) {
        return null;
    }
    return sampledPdfTransferFunction(objects, value, options.minimum ?? 0);
}

export function resolvePdfTransferFunction(objects: Map<string, PdfIndirectObject>, value: PdfValue | undefined, options: { allowDefault?: boolean; minimum?: number } = {}): PdfTransferFunctionSnapshot | null | undefined {
    if (value === undefined) return undefined;
    const resolved = resolvePdfValue(objects,value);
    if (!Array.isArray(resolved)) return transferCurve(objects,value,resolved,options);
    if (resolved.length!==4) return null;
    const components=resolved.map(entry=>transferCurve(objects,entry,resolvePdfValue(objects,entry),options));
    return components.every(component=>component!=null) ? {kind:'component',components: components} : null;
}
