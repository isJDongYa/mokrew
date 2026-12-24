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
import type { PdfCanvasImage, PdfPaintContext, PdfPattern, PdfCanvasRuntime } from './canvasSurface.js';
interface PatternState { flatness: number; strokeAlpha: number }
interface PatternGraphics extends PatternState { saved: PatternState[] }
import type { PdfRenderOp, PdfTilingPattern } from './renderTypes.js';
import { clampPdfAlpha, pdfBlendModeToCanvasOperation } from './canvasBasics.js';
import { unsupportedRenderOpError } from './canvasGlyphs.js';
import { drawImageMaskData, drawPdfImageUnitSquare, drawRgbaImageData } from './canvasImages.js';
import { averagePdfMeshColor, createPdfCanvasGradient, isPdfCanvasGradientShading, paintPdfCanvasShading, pdfColorToCss, setPdfCanvasQuartzShadow } from './canvasShading.js';
import { applyPdfMatrixToContext } from './canvasMatrix.js';
import { appendPdfCanvasCubic } from './pdfCanvasPath.js';
export const patternTileSize = (pattern: PdfTilingPattern, ctm?: Pick<DOMMatrix, 'a' | 'b' | 'c' | 'd'>) => {
    const [a,b,c,d]=pattern.matrix;
    const {a:u,b:v,c:w,d:z}=ctm ?? {a:1,b:0,c:0,d:1};
    const dx=Math.max(Math.abs(pattern.xStep),Math.abs(pattern.bbox[2]-pattern.bbox[0]));
    const dy=Math.max(Math.abs(pattern.yStep),Math.abs(pattern.bbox[3]-pattern.bbox[1]));
    if (![dx,dy].every(n=>Number.isFinite(n)&&n>0)) throw new Error('Invalid PDF pattern repeat distance');
    // Rasterize a cell at the painted resolution and undo *only* the cell
    // sampling scale in pattern space. Integer bitmap rounding must not
    // change the repeat period or the default-space origin while panning.
    const size=(step: number,scale: number)=>Math.max(1,Math.min(2048,Math.round(step*Math.max(1,Math.ceil(scale)))));
    const width=size(dx,Math.hypot(a*u+b*w,a*v+b*z));
    const height=size(dy,Math.hypot(c*u+d*w,c*v+d*z));
    return {width,height,sx:width/dx,sy:height/dy};
};
export const applyPdfPatternMatrix = (canvasPattern: PdfPattern, matrix: PdfTilingPattern['matrix'], bbox: PdfTilingPattern['bbox'], sx=1, sy=1) => {
    if (typeof canvasPattern.setTransform !== 'function') return;
    const [a,b,c,d,e,f] = matrix;
    const [x,y] = bbox;
    canvasPattern.setTransform({a:a/sx,b:b/sx,c:c/sy,d:d/sy,e:e+a*x+c*y,f:f+b*x+d*y});
};
function strokeTilePath(context: PdfPaintContext, graphics: PatternGraphics) {
    const fillAlpha=context.globalAlpha;
    context.globalAlpha=graphics.strokeAlpha;
    context.stroke();
    context.globalAlpha=fillAlpha;
}
export const paintPdfTilingPatternCommand = (context: PdfPaintContext, command: PdfRenderOp, browserRuntime: PdfCanvasRuntime, graphics: PatternGraphics) => {
    switch (command.type) {
        case 'save':
            graphics.saved.push({flatness:graphics.flatness,strokeAlpha:graphics.strokeAlpha});
            context.save();
            break;
        case 'restore':
            Object.assign(graphics,graphics.saved.pop() ?? {flatness:0,strokeAlpha:1});
            context.restore();
            break;
        case 'transform':
            applyPdfMatrixToContext(context, command.matrix);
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
            context.strokeStyle = pdfColorToCss(command.color);
            break;
        case 'setFillColor':
            context.fillStyle = pdfColorToCss(command.color);
            break;
        case 'setStrokeShading':
            context.strokeStyle = isPdfCanvasGradientShading(command.shading)
                ? createPdfCanvasGradient(context, command.shading)
                : pdfColorToCss(averagePdfMeshColor(command.shading));
            break;
        case 'setFillShading':
            context.fillStyle = isPdfCanvasGradientShading(command.shading)
                ? createPdfCanvasGradient(context, command.shading)
                : pdfColorToCss(averagePdfMeshColor(command.shading));
            break;
        case 'paintShading':
            paintPdfCanvasShading(context, command.shading, browserRuntime);
            break;
        case 'setFlatnessTolerance':
            graphics.flatness=command.flatness;
            break;
        case 'setGraphicsAlpha':
            context.globalAlpha = clampPdfAlpha(command.fillAlpha);
            graphics.strokeAlpha=clampPdfAlpha(command.strokeAlpha);
            break;
        case 'setGraphicsBlendMode':
            context.globalCompositeOperation = pdfBlendModeToCanvasOperation(command.mode);
            break;
        case 'setQuartzShadow':
            setPdfCanvasQuartzShadow(context,command.shadow,1,1);
            break;
        case 'setRenderingIntent':
        case 'setSmoothnessTolerance':
        case 'setStrokeAdjustment':
        case 'setOverprint':
        case 'setAlphaSource':
        case 'setTextKnockout':
        case 'setSoftMask':
        case 'setTransferFunction':
        case 'setBlackGeneration':
        case 'setUndercolorRemoval':
        case 'setHalftone':
        case 'setBlackPointCompensation':
            break;
        case 'beginTransparencyGroup':
            context.save();
            break;
        case 'endTransparencyGroup':
            context.restore();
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
            appendPdfCanvasCubic(context,command,graphics.flatness);
            break;
        case 'closePath':
            context.closePath();
            break;
        case 'rectangle':
            context.rect(command.x, command.y, command.width, command.height);
            break;
        case 'fill':
            context.fill(command.rule === 'evenodd' ? 'evenodd' : 'nonzero');
            break;
        case 'stroke':
            strokeTilePath(context,graphics);
            break;
        case 'fillStroke':
            context.fill(command.rule === 'evenodd' ? 'evenodd' : 'nonzero');
            strokeTilePath(context,graphics);
            break;
        case 'clip':
            context.clip(command.rule === 'evenodd' ? 'evenodd' : 'nonzero');
            break;
        case 'endPath':
            context.beginPath();
            break;
        case 'drawInlineImage':
            drawRgbaImageData(context, command, undefined, browserRuntime);
            break;
        case 'drawImageMask':
            drawImageMaskData(context, command, undefined, browserRuntime);
            break;
        default:
            throw unsupportedRenderOpError(command);
    }
};
export const createPdfCanvasTilingPattern = async (context: PdfPaintContext, pattern: PdfTilingPattern, browserRuntime: PdfCanvasRuntime | undefined, loadImageResource: (resourceId: string) => Promise<PdfCanvasImage>, signal: AbortSignal | undefined) => {
    if (!browserRuntime?.document) {
        return null;
    }
    const { width, height, sx, sy } = patternTileSize(pattern,context.getTransform?.());
    const tileCanvas = browserRuntime.document.createElement('canvas');
    tileCanvas.width = width;
    tileCanvas.height = height;
    const tileContext = tileCanvas.getContext('2d');
    if (!tileContext) {
        return null;
    }
    tileContext.setTransform(sx, 0, 0, sy, -pattern.bbox[0]*sx, -pattern.bbox[1]*sy);
    const graphics={ flatness:0,strokeAlpha:1,saved:[] };
    for (const command of pattern.commands) {
        if (command.type === 'drawImage') {
            const image = await loadImageResource(command.resourceId);
            signal?.throwIfAborted();
            drawPdfImageUnitSquare(tileContext, image, command.interpolate);
        } else {
            paintPdfTilingPatternCommand(tileContext, command, browserRuntime, graphics);
        }
    }
    const canvasPattern = context.createPattern(tileCanvas, 'repeat');
    if (canvasPattern) {
        applyPdfPatternMatrix(canvasPattern, pattern.matrix, pattern.bbox,sx,sy);
    }
    return canvasPattern;
};
