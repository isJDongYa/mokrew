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
import { setOptionalField } from '@mokrew/contracts/field-values';
import type { PdfRenderOpSnapshot, PdfSoftMaskGroupCommandContext } from '../pdfTypes.js';
import type { PdfStreamValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { multiplyPdfMatrix as multiplyMatrix, } from '../geometry/pdfGeometry.js';
import { pdfDictFromValue as dictFromValue, pdfDictValue as dictValue, pdfNumberArray as numberArray, } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { restorePdfGraphicsState, snapshotPdfGraphicsState, } from './pdfGraphicsStateOperations.js';
import { clearPdfPathState, } from './pdfPathOperations.js';
export function interpretPdfSoftMaskGroupCommands(context: PdfSoftMaskGroupCommandContext, stream: PdfStreamValue): PdfRenderOpSnapshot[] {
    if (context.resourceStack.length > 16) {
        return [];
    }
    const previousGraphicsState = snapshotPdfGraphicsState(context.graphicsState);
    const previousPathState = { ...context.pathState };
    const previousResourceStackLength = context.resourceStack.length;
    const commands: PdfRenderOpSnapshot[] = [];
    try {
        context.withRenderOps(commands, () => {
            context.graphicsState.blendMode = 'Normal';
            context.graphicsState.fillAlpha = 1;
            context.graphicsState.strokeAlpha = 1;
            context.graphicsState.softMask = null;
            const formMatrix = numberArray(stream.dict.entries.Matrix);
            if (formMatrix && formMatrix.length >= 6) {
                const matrix = formMatrix.slice(0, 6);
                context.graphicsState.ctm = multiplyMatrix(context.graphicsState.ctm, matrix);
                commands.push({ type: 'transform', matrix: [...matrix] });
            }
            const bbox = numberArray(stream.dict.entries.BBox);
            if (bbox && bbox.length >= 4) {
                const [x1 = 0, y1 = 0, x2 = 0, y2 = 0] = bbox;
                commands.push({ type: 'beginPath' }, {
                    type: 'rectangle',
                    x: Math.min(x1, x2),
                    y: Math.min(y1, y2),
                    width: Math.abs(x2 - x1),
                    height: Math.abs(y2 - y1),
                }, { type: 'clip', rule: 'nonzero' }, { type: 'endPath' });
                clearPdfPathState(context.pathState);
            }
            const ownResources = dictFromValue(dictValue(context.document.objects, stream.dict, 'Resources'));
            const sourceResources = ownResources ?? context.currentResources();
            context.resourceStack.push(sourceResources);
            clearPdfPathState(context.pathState);
            context.processContent(stream, undefined, {
                kind: 'soft-mask',
                ownsResources: Boolean(ownResources),
            });
        });
        return commands;
    }
    finally {
        context.resourceStack.length = previousResourceStackLength;
        restorePdfGraphicsState(context.graphicsState, previousGraphicsState);
        context.pathState.pathOpen = previousPathState.pathOpen;
        context.pathState.currentPathPoint = previousPathState.currentPathPoint;
        context.pathState.currentSubpathStart = previousPathState.currentSubpathStart;
        setOptionalField(context.pathState, 'pendingClip', previousPathState.pendingClip);
    }
}
