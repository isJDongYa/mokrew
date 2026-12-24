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
import type { PdfPageGraphicsStateStackContext } from '../pdfTypes.js';
import { restorePdfGraphicsState, snapshotPdfGraphicsState, } from './pdfGraphicsStateOperations.js';
export function applyPdfPageGraphicsStateStackOperator(context: PdfPageGraphicsStateStackContext, operator: string): boolean {
    if (operator === 'q') {
        context.graphicsStack.push({
            graphicsState: snapshotPdfGraphicsState(context.graphicsState),
            textState: { ...context.textOperationState.textState },
            ...(context.textOperationState.inTextObject ? {
                textMatrix: [...context.textOperationState.textMatrix],
                textLineMatrix: [...context.textOperationState.textLineMatrix],
            } : {}),
        });
        context.renderOps.push({ type: 'save' });
        return true;
    }
    if (operator === 'Q') {
        const previous = context.graphicsStack.pop();
        if (previous) {
            restorePdfGraphicsState(context.graphicsState, previous.graphicsState);
            context.textOperationState.textState = { ...previous.textState };
            if (previous.textMatrix && previous.textLineMatrix) {
                context.textOperationState.textMatrix = previous.textMatrix;
                context.textOperationState.textLineMatrix = previous.textLineMatrix;
            }
        }
        if (previous) context.renderOps.push({ type: 'restore' });
        return true;
    }
    return false;
}
