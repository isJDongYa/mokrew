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
