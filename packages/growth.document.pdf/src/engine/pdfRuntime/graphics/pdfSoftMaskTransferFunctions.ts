// @ts-nocheck
import { resolvePdfTransferFunction } from './pdfTransferFunctions.js';
export function resolvePdfSoftMaskTransferFunction(objects, value) {
    const transferFunction = resolvePdfTransferFunction(objects, value, { allowDefault: false });
    if (typeof transferFunction === 'undefined' || transferFunction === null) {
        return transferFunction;
    }
    return transferFunction.kind === 'component' || transferFunction.kind === 'default'
        ? null
        : transferFunction;
}
