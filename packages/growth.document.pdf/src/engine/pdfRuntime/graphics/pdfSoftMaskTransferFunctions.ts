import type { PdfSoftMaskTransferFunctionSnapshot } from '../pdfTypes.js';
import type { PdfIndirectObject, PdfValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { resolvePdfTransferFunction } from './pdfTransferFunctions.js';
export function resolvePdfSoftMaskTransferFunction(objects: Map<string, PdfIndirectObject>, value: PdfValue | undefined): PdfSoftMaskTransferFunctionSnapshot | null | undefined {
    const transferFunction = resolvePdfTransferFunction(objects, value, { allowDefault: false });
    if (typeof transferFunction === 'undefined' || transferFunction === null) {
        return transferFunction;
    }
    return transferFunction.kind === 'component' || transferFunction.kind === 'default'
        ? null
        : transferFunction;
}
