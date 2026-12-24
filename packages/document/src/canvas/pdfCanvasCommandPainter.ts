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
import type { PdfCanvasCommandEnvironment } from './canvasTypes.js';
import type { PdfRenderOp } from './renderTypes.js';
import { composePdfTransparencyGroupSurfaceWithAlpha, createPdfTransparencyGroupSurface, multiplyPdfCanvasMatrix, } from './pdfCanvasTransparencyGroups.js';
import { clampPdfAlpha, pdfBlendModeToCanvasOperation, } from './canvasBasics.js';
import { unsupportedRenderOpError } from './canvasGlyphs.js';
import { applyPdfMatrixToContext } from './canvasMatrix.js';
import { appendPdfCanvasCubic } from './pdfCanvasPath.js';
import { createPdfCanvasGradient, isPdfCanvasGradientShading, paintPdfCanvasShading, setPdfCanvasQuartzShadow } from './canvasShading.js';
import { createPdfCanvasTilingPattern } from './canvasPatterns.js';
import { drawImageMaskData, drawPdfImageUnitSquare, drawRgbaImageData, } from './canvasImages.js';
const maskedPaintTypes = new Set([
    'fill','stroke','fillStroke','paintShading','showGlyphRun','drawImage','drawInlineImage','drawImageMask','endTransparencyGroup',
]);
export async function paintPdfCanvasCommands(commands: PdfRenderOp[], environment: PdfCanvasCommandEnvironment): Promise<void> {
    for (const command of commands) {
        if (environment.signal?.aborted)
            return;
        const context = environment.context;
        switch (command.type) {
            case 'save':
                environment.graphicsStateStack.push({
                    fillAlpha: environment.fillAlpha,
                    strokeAlpha: environment.strokeAlpha,
                    alphaIsShape: environment.alphaIsShape,
                    flatnessTolerance: environment.flatnessTolerance,
                    fillMeshShading: environment.fillMeshShading,
                    strokeMeshShading: environment.strokeMeshShading,
                    activeMatrix: environment.activeMatrix,
                    softMask: environment.activeSoftMask,
                });
                context.save();
                break;
            case 'restore': {
                const state = environment.graphicsStateStack.pop();
                const restoredSoftMask = state?.softMask ?? null;
                if (environment.activeSoftMaskSurface
                    && environment.activeSoftMask !== restoredSoftMask) {
                    environment.activeSoftMaskSurface.parentContext.restore();
                }
                else {
                    context.restore();
                }
                environment.restoreGraphicsSnapshot((state ?? environment.defaultGraphicsSnapshot()));
                await environment.setActiveSoftMask(restoredSoftMask, true);
                break;
            }
            case 'transform':
                applyPdfMatrixToContext(context, command.matrix);
                environment.activeMatrix = multiplyPdfCanvasMatrix(environment.activeMatrix, command.matrix);
                break;
            case 'setLineWidth':
                context.lineWidth = command.width;
                break;
            case 'setLineCap':
                context.lineCap = command.style;
                break;
            case 'setLineJoin':
                context.lineJoin = command.style;
                break;
            case 'setMiterLimit':
                context.miterLimit = command.limit;
                break;
            case 'setDash':
                context.setLineDash(command.dashArray);
                context.lineDashOffset = command.phase;
                break;
            case 'setStrokeColor':
                environment.strokeMeshShading = null;
                context.strokeStyle = `rgb(${command.color.map((channel) => Math.max(0, Math.min(255, Math.round(channel * 255)))).join(', ')})`;
                break;
            case 'setFillColor':
                environment.fillMeshShading = null;
                context.fillStyle = `rgb(${command.color.map((channel) => Math.max(0, Math.min(255, Math.round(channel * 255)))).join(', ')})`;
                break;
            case 'setStrokeShading':
                if (!command.shading.patternPaint && isPdfCanvasGradientShading(command.shading)) {
                    environment.strokeMeshShading = null;
                    context.strokeStyle = createPdfCanvasGradient(context, command.shading);
                }
                else {
                    environment.strokeMeshShading = command.shading;
                }
                break;
            case 'setFillShading':
                if (!command.shading.patternPaint && isPdfCanvasGradientShading(command.shading)) {
                    environment.fillMeshShading = null;
                    context.fillStyle = createPdfCanvasGradient(context, command.shading);
                }
                else {
                    environment.fillMeshShading = command.shading;
                }
                break;
            case 'paintShading': {
                const paint = () => paintPdfCanvasShading(context, command.shading, environment.browserRuntime);
                environment.paintElement(environment.fillAlpha, paint);
                break;
            }
            case 'setStrokeTilingPattern': {
                environment.strokeMeshShading = null;
                const pattern = await createPdfCanvasTilingPattern(context, command.pattern, environment.browserRuntime,
                    environment.loadImageResource, environment.signal);
                if (pattern)
                    context.strokeStyle = pattern;
                break;
            }
            case 'setFillTilingPattern': {
                environment.fillMeshShading = null;
                const pattern = await createPdfCanvasTilingPattern(context, command.pattern, environment.browserRuntime,
                    environment.loadImageResource, environment.signal);
                if (pattern)
                    context.fillStyle = pattern;
                break;
            }
            case 'setGraphicsAlpha':
                environment.fillAlpha = clampPdfAlpha(command.fillAlpha);
                environment.strokeAlpha = clampPdfAlpha(command.strokeAlpha);
                break;
            case 'setGraphicsBlendMode':
                context.globalCompositeOperation =
                    pdfBlendModeToCanvasOperation(command.mode);
                break;
            case 'setQuartzShadow':
                setPdfCanvasQuartzShadow(context,command.shadow,environment.initialMatrix[0],environment.initialMatrix[3]);
                break;
            case 'setRenderingIntent':
            case 'setSmoothnessTolerance':
            case 'setStrokeAdjustment':
            case 'setOverprint':
            case 'setTextKnockout':
            case 'setTransferFunction':
            case 'setBlackGeneration':
            case 'setUndercolorRemoval':
            case 'setHalftone':
            case 'setBlackPointCompensation':
                break;
            case 'setFlatnessTolerance':
                environment.flatnessTolerance=command.flatness;
                break;
            case 'setAlphaSource':
                environment.alphaIsShape=command.enabled;
                break;
            case 'setSoftMask':
                await environment.setActiveSoftMask(command.softMask);
                break;
            case 'beginTransparencyGroup': {
                const surface = createPdfTransparencyGroupSurface(context, environment.page, environment.bitmapSize, environment.activeMatrix, command.group, environment.browserRuntime);
                const outerAlpha = environment.fillAlpha;
                const outerStrokeAlpha = environment.strokeAlpha;
                const outerAlphaIsShape = environment.alphaIsShape;
                environment.fillAlpha=1;
                environment.strokeAlpha=1;
                environment.transparencyGroups.push({
                    ...surface, outerAlpha, outerStrokeAlpha, outerAlphaIsShape,
                    outerSoftMask: environment.suspendSoftMask(),
                });
                environment.context = surface.context;
                break;
            }
            case 'endTransparencyGroup': {
                const surface = environment.transparencyGroups.pop();
                if (surface) {
                    await environment.setActiveSoftMask(null);
                    environment.context = surface.parentContext;
                    if (surface.outerSoftMask) environment.resumeSoftMask(surface.outerSoftMask);
                    environment.fillAlpha=surface.outerAlpha;
                    environment.strokeAlpha=surface.outerStrokeAlpha;
                    environment.alphaIsShape=surface.outerAlphaIsShape;
                    composePdfTransparencyGroupSurfaceWithAlpha(surface, surface.outerAlpha);
                }
                break;
            }
            case 'showGlyphRun':
                environment.paintGlyphRun(command);
                break;
            case 'beginText':
                environment.beginText();
                break;
            case 'endText':
                environment.endText();
                break;
            case 'beginPath':
                context.beginPath();
                break;
            case 'moveTo':
                context.moveTo(command.x, command.y);
                break;
            case 'lineTo':
                context.lineTo(command.x, command.y);
                break;
            case 'curveTo':
                appendPdfCanvasCubic(context,command,environment.flatnessTolerance);
                break;
            case 'closePath':
                context.closePath();
                break;
            case 'rectangle':
                context.rect(command.x, command.y, command.width, command.height);
                break;
            case 'fill':
                environment.fillCurrentPath(command.rule === 'evenodd' ? 'evenodd' : 'nonzero');
                break;
            case 'stroke':
                environment.strokeCurrentPath();
                break;
            case 'fillStroke':
                environment.fillCurrentPath(command.rule === 'evenodd' ? 'evenodd' : 'nonzero');
                environment.strokeCurrentPath();
                break;
            case 'clip':
                context.clip(command.rule === 'evenodd' ? 'evenodd' : 'nonzero');
                break;
            case 'endPath':
                context.beginPath();
                break;
            case 'drawImage': {
                const image = await environment.loadImageResource(command.resourceId);
                if (environment.signal?.aborted)
                    return;
                environment.paintElement(environment.fillAlpha, () => drawPdfImageUnitSquare(context,image,command.interpolate));
                break;
            }
            case 'drawInlineImage':
                environment.paintElement(environment.fillAlpha, () => drawRgbaImageData(context,command,undefined,environment.browserRuntime));
                break;
            case 'drawImageMask':
                environment.paintElement(environment.fillAlpha, () => drawImageMaskData(context,command,undefined,environment.browserRuntime));
                break;
            default:
                throw unsupportedRenderOpError(command);
        }
        if (environment.activeSoftMask && maskedPaintTypes.has(command.type)) {
            // An image's own soft mask replaces the graphics-state mask for this paint.
            const overridesSoftMask=command.type==='drawImageMask' && Boolean(command.softMask);
            await environment.commitMaskedPaint(!overridesSoftMask);
        }
    }
    await environment.setActiveSoftMask(null);
}
