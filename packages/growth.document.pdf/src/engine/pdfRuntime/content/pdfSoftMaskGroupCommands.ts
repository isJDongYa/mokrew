// @ts-nocheck
// Ported from Echo Ink Studio echoink.growth.document.pdf/src/pdfRuntime/content/pdfSoftMaskGroupCommands.mjs
import { multiplyPdfMatrix as multiplyMatrix, } from '../geometry/pdfGeometry.js';
import { pdfDictFromValue as dictFromValue, pdfDictValue as dictValue, pdfNumberArray as numberArray, } from '../syntax/pdfValueAccessors.js';
import { restorePdfGraphicsState, snapshotPdfGraphicsState, } from './pdfGraphicsStateOperations.js';
import { clearPdfPathState, } from './pdfPathOperations.js';
import { decodePdfStream } from './pdfStreamContexts.js';
export function interpretPdfSoftMaskGroupCommands(context, stream) {
    if (context.resourceStack.length > 16) {
        return [];
    }
    const previousGraphicsState = snapshotPdfGraphicsState(context.graphicsState);
    const previousPathState = { ...context.pathState };
    const previousResourceStackLength = context.resourceStack.length;
    const commands = [];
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
            context.processContent(decodePdfStream(stream, context.document.objects).toString('latin1'), undefined, {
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
        context.pathState.pendingClip = previousPathState.pendingClip;
    }
}
