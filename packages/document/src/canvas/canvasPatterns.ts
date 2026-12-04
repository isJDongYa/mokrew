// @ts-nocheck
// Ported from the Echo Ink Studio PDF canvas renderer.
import { clampPdfAlpha, pdfBlendModeToCanvasOperation } from './canvasBasics.js';
import { unsupportedRenderOpError } from './canvasGlyphs.js';
import { drawImageMaskData, drawPdfImageUnitSquare, drawRgbaImageData } from './canvasImages.js';
import { averagePdfMeshColor, createPdfCanvasGradient, isPdfCanvasGradientShading, paintPdfCanvasShading, pdfColorToCss, setPdfCanvasQuartzShadow } from './canvasShading.js';
import { applyPdfMatrixToContext } from './canvasMatrix.js';
import { appendPdfCanvasCubic } from './pdfCanvasPath.js';
export const patternTileSize = (pattern) => {
    const bboxWidth = Math.abs(pattern.bbox[2] - pattern.bbox[0]);
    const bboxHeight = Math.abs(pattern.bbox[3] - pattern.bbox[1]);
    return {
        width: Math.max(1, Math.ceil(Math.max(Math.abs(pattern.xStep), bboxWidth))),
        height: Math.max(1, Math.ceil(Math.max(Math.abs(pattern.yStep), bboxHeight))),
    };
};
export const applyPdfPatternMatrix = (canvasPattern, matrix, bbox) => {
    if (typeof canvasPattern.setTransform !== 'function') return;
    const [a,b,c,d,e,f] = matrix;
    const [x,y] = bbox;
    canvasPattern.setTransform({a,b,c,d,e:e+a*x+c*y,f:f+b*x+d*y});
};
function strokeTilePath(context, graphics) {
    const fillAlpha=context.globalAlpha;
    context.globalAlpha=graphics.strokeAlpha;
    context.stroke();
    context.globalAlpha=fillAlpha;
}
export const paintPdfTilingPatternCommand = (context, command, browserRuntime, graphics) => {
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
export const createPdfCanvasTilingPattern = async (context, pattern, browserRuntime, loadImageResource, signal) => {
    if (!browserRuntime?.document) {
        return null;
    }
    const { width, height } = patternTileSize(pattern);
    const tileCanvas = browserRuntime.document.createElement('canvas');
    tileCanvas.width = width;
    tileCanvas.height = height;
    const tileContext = tileCanvas.getContext('2d');
    if (!tileContext) {
        return null;
    }
    tileContext.setTransform(1, 0, 0, 1, -pattern.bbox[0], -pattern.bbox[1]);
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
        applyPdfPatternMatrix(canvasPattern, pattern.matrix, pattern.bbox);
    }
    return canvasPattern;
};
