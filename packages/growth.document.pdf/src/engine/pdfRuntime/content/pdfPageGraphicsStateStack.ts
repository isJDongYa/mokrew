// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/content/pdfPageGraphicsStateStack.mjs
import { restorePdfGraphicsState, snapshotPdfGraphicsState, } from './pdfGraphicsStateOperations.js';
export function applyPdfPageGraphicsStateStackOperator(context, operator) {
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
            if (previous.textMatrix) {
                context.textOperationState.textMatrix = previous.textMatrix;
                context.textOperationState.textLineMatrix = previous.textLineMatrix;
            }
        }
        if (previous) context.renderOps.push({ type: 'restore' });
        return true;
    }
    return false;
}
