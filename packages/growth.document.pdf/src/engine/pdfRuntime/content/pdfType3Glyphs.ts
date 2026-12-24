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
import type {
  PdfDecodedTextRun, PdfRenderOpSnapshot, PdfFontDefinition, PdfMatrix, PdfPathState,
  PdfType3GlyphContext,
} from '../pdfTypes.js';
import { multiplyPdfMatrix as multiplyMatrix, } from '../geometry/pdfGeometry.js';
import { restorePdfGraphicsState, snapshotPdfGraphicsState, } from './pdfGraphicsStateOperations.js';
import { clearPdfPathState, } from './pdfPathOperations.js';
import { type3PdfGlyphHit } from './pdfGlyphHitGeometry.js';
const paintingCommands = new Set(['fill', 'stroke', 'fillStroke', 'drawImage', 'drawImageMask', 'drawInlineImage', 'paintShading']);
function paintsGlyph(command: PdfRenderOpSnapshot) {
    return paintingCommands.has(command.type)
        || command.type === 'showGlyphRun' && command.renderingMode !== 3 && command.renderingMode !== 7;
}
function restorePathState(target: PdfPathState, source: PdfPathState): void {
    target.pathOpen = source.pathOpen;
    target.currentPathPoint = source.currentPathPoint;
    target.currentSubpathStart = source.currentSubpathStart;
    setOptionalField(target, 'pendingClip', source.pendingClip);
}
export function appendPdfType3Glyphs(context: PdfType3GlyphContext, font: PdfFontDefinition, decoded: PdfDecodedTextRun, glyphHits?: import('../pdfTypes.js').PdfGlyphHits) {
    if (font.subtype !== 'Type3' || font.type3CharProcs.size === 0 || decoded.glyphs.length === 0) {
        return { handled: false, painted: false };
    }
    let handled = false;
    let painted = false;
    let glyphTextMatrix = [...context.textOperationState.textMatrix];
    const fontScaleMatrix: PdfMatrix = [
        context.textOperationState.textState.fontSize * (context.textOperationState.textState.horizontalScale / 100),
        0,
        0,
        context.textOperationState.textState.fontSize,
        0,
        0,
    ];
    for (const [glyphIndex,glyph] of decoded.glyphs.entries()) {
        const glyphProcedure = font.type3CharProcs.get(glyph.glyphName);
        if (glyphProcedure) {
            const { stream: glyphStream, reference } = glyphProcedure;
            handled = true;
            if (context.activeType3Glyphs.has(glyphStream) || context.activeType3Glyphs.size >= 32) {
                glyphTextMatrix = multiplyMatrix(glyphTextMatrix, [1, 0, 0, 1, glyph.advance, 0]);
                continue;
            }
            const textRenderingMatrix = context.textOperationState.textState.textRise === 0
                ? glyphTextMatrix
                : multiplyMatrix(glyphTextMatrix, [1, 0, 0, 1, 0, context.textOperationState.textState.textRise]);
            const previousGraphicsState = snapshotPdfGraphicsState(context.graphicsState);
            const previousTextMatrix: typeof context.textOperationState.textMatrix = [...context.textOperationState.textMatrix];
            const previousTextLineMatrix: typeof context.textOperationState.textLineMatrix = [...context.textOperationState.textLineMatrix];
            const previousTextState = { ...context.textOperationState.textState };
            const previousInTextObject = context.textOperationState.inTextObject;
            const previousPathState = { ...context.pathState };
            const previousGraphicsStackLength = context.graphicsStack.length;
            const previousResourceStackLength = context.resourceStack.length;
            context.renderOps.push({ type: 'save' }, { type: 'transform', matrix: [...textRenderingMatrix] }, { type: 'transform', matrix: [...fontScaleMatrix] }, { type: 'transform', matrix: [...font.type3FontMatrix] });
            context.graphicsState.ctm = multiplyMatrix(context.graphicsState.ctm, textRenderingMatrix);
            context.graphicsState.ctm = multiplyMatrix(context.graphicsState.ctm, fontScaleMatrix);
            context.graphicsState.ctm = multiplyMatrix(context.graphicsState.ctm, font.type3FontMatrix);
            const glyphCtm=context.graphicsState.ctm;
            if (font.type3Resources) {
                context.resourceStack.push(font.type3Resources);
            }
            clearPdfPathState(context.pathState);
            context.textOperationState.inTextObject = false;
            context.activeType3Glyphs.add(glyphStream);
            try {
                const firstGlyphCommand = context.renderOps.length;
                context.processContent(glyphStream, undefined, {
                    kind: 'type3-glyph',
                    name: glyph.glyphName,
                    ownsResources: Boolean(font.type3Resources),
                    ...(reference ? { objectNumber: reference.objectNumber, generationNumber: reference.generationNumber } : {}),
                }, reference, undefined, font.widths?.[glyph.code-font.firstChar]);
                const commands=context.renderOps.slice(firstGlyphCommand);
                const paints=commands.some(paintsGlyph);
                painted ||= paints;
                if (glyphHits && paints) glyphHits[glyphIndex]=type3PdfGlyphHit(commands,glyphCtm);
            }
            finally {
                context.activeType3Glyphs.delete(glyphStream);
                context.resourceStack.length = previousResourceStackLength;
                context.graphicsStack.length = previousGraphicsStackLength;
                restorePdfGraphicsState(context.graphicsState, previousGraphicsState);
                context.textOperationState.textMatrix = previousTextMatrix;
                context.textOperationState.textLineMatrix = previousTextLineMatrix;
                context.textOperationState.textState = previousTextState;
                setOptionalField(context.textOperationState, 'inTextObject', previousInTextObject);
                restorePathState(context.pathState, previousPathState);
                context.renderOps.push({ type: 'restore' });
            }
        }
        glyphTextMatrix = multiplyMatrix(glyphTextMatrix, [1, 0, 0, 1, glyph.advance, 0]);
    }
    return { handled, painted };
}
