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
import { itemAt } from '@mokrew/contracts/field-values';
import type { PdfCanvas, PdfPaintContext, PdfCanvasRuntime } from './canvasSurface.js';
import type { PdfCanvasGradientShading, PdfCanvasMatrix } from './canvasTypes.js';
import type { PdfShading } from './renderTypes.js';
import { decodeBase64Bytes, drawRgbaImageData } from './canvasImages.js';
import { applyPdfMatrixToContext } from './canvasMatrix.js';
import { multiplyPdfCanvasMatrix } from './pdfCanvasTransparencyGroups.js';
export const pdfColorToCss = (color: readonly number[],alpha?: number) => {
    const [red, green, blue] = color.map((channel) => Math.max(0, Math.min(255, Math.round(channel * 255))));
    return alpha===undefined ? `rgb(${red}, ${green}, ${blue})` : `rgba(${red}, ${green}, ${blue}, ${alpha})`;
};
export function setPdfCanvasQuartzShadow(context: PdfPaintContext,shadow: Extract<import('./renderTypes.js').PdfRenderOp, { type: 'setQuartzShadow' }>['shadow'],scaleX: number,scaleY: number) {
    context.shadowColor=shadow ? pdfColorToCss(shadow.color,shadow.alpha) : 'transparent';
    context.shadowOffsetX=shadow ? (shadow.offset[0] ?? 0)*scaleX : 0;
    context.shadowOffsetY=shadow ? (shadow.offset[1] ?? 0)*scaleY : 0;
    context.shadowBlur=shadow ? Math.min(512,shadow.radius*Math.abs(scaleX)) : 0;
}
export const clampPdfGradientStopOffset = (offset: number) => (Number.isFinite(offset) ? Math.min(1, Math.max(0, offset)) : 0);
export const isPdfCanvasGradientShading = (shading: PdfShading) => (shading.kind === 'axial' || shading.kind === 'radial');
export const createPdfCanvasGradient = (context: PdfPaintContext, shading: PdfCanvasGradientShading) => {
    const gradient = shading.kind === 'axial'
        ? context.createLinearGradient(shading.coords[0], shading.coords[1], shading.coords[2], shading.coords[3])
        : context.createRadialGradient(shading.coords[0], shading.coords[1], Math.max(0, shading.coords[2]), shading.coords[3], shading.coords[4], Math.max(0, shading.coords[5]));
    for (const stop of shading.stops) {
        gradient.addColorStop(clampPdfGradientStopOffset(stop.offset), pdfColorToCss(stop.color));
    }
    return gradient;
};
function paintPdfMeshShading(context: PdfPaintContext, shading: Extract<PdfShading, { kind: 'mesh' }>, browserRuntime: PdfCanvasRuntime | undefined) {
    const { a,b,c,d,e,f } = context.getTransform();
    const transform = ([x,y]: readonly [number, number]): [number, number] => [a*x + c*y + e, b*x + d*y + f];
    const triangles = shading.triangles.map(({ points, colors }) => ({
        points: [transform(points[0]), transform(points[1]), transform(points[2])] as const,
        colors,
    }));
    const bounds = (entries: readonly [number, number][], limitX: number, limitY: number): [number, number, number, number] => {
        let minX=limitX, minY=limitY, maxX=0, maxY=0;
        for (const [x,y] of entries) {
            minX = Math.min(minX,x);
            minY = Math.min(minY,y);
            maxX = Math.max(maxX,x);
            maxY = Math.max(maxY,y);
        }
        return [Math.max(0,Math.floor(minX)),Math.max(0,Math.floor(minY)),
            Math.min(limitX,Math.ceil(maxX)),Math.min(limitY,Math.ceil(maxY))];
    };
    const [left,top,right,bottom] = bounds(triangles.flatMap(triangle=>triangle.points),context.canvas.width,context.canvas.height);
    if (right<=left || bottom<=top) return;
    const width = right-left;
    const height = bottom-top;
    if (!browserRuntime) throw new Error('PDF mesh shading requires a canvas surface');
    const bitmap = browserRuntime.document.createElement('canvas');
    bitmap.width = width;
    bitmap.height = height;
    const raster = bitmap.getContext('2d');
    if (!raster) throw new Error('Failed to create PDF mesh shading context');
    const offsetPoint = ([x,y]: [number, number]): [number, number] => [x-left,y-top];
    const pixels = raster.createImageData(width,height);
    for (const { points: original, colors } of triangles) {
        const points = [offsetPoint(original[0]), offsetPoint(original[1]), offsetPoint(original[2])] as const;
        const [[x0,y0],[x1,y1],[x2,y2]] = points;
        const denominator = (y1-y2)*(x0-x2)+(x2-x1)*(y0-y2);
        if (Math.abs(denominator) < 1e-9) continue;
        const [fromX,fromY,toX,toY] = bounds(points,width,height);
        for (let y = fromY; y < toY; y++) {
            for (let x = fromX; x < toX; x++) {
                const dx=x+.5-x2;
                const dy=y+.5-y2;
                const w0=((y1-y2)*dx+(x2-x1)*dy)/denominator;
                const w1=((y2-y0)*dx+(x0-x2)*dy)/denominator;
                const w2=1-w0-w1;
                if (Math.min(w0,w1,w2) < -1e-9) continue;
                const offset = (y*width+x)*4;
                for (const channel of [0,1,2] as const) {
                    pixels.data[offset+channel]=255*(w0*colors[0][channel]+w1*colors[1][channel]+w2*colors[2][channel]);
                }
                pixels.data[offset+3]=255;
            }
        }
    }
    raster.putImageData(pixels,0,0);
    context.setTransform(1,0,0,1,0,0);
    context.drawImage(bitmap,left,top);
}
function canvasUserBounds(context: PdfPaintContext) {
    const { a,b,c,d,e,f } = context.getTransform();
    const determinant = a*d - b*c;
    if (determinant === 0) return [];
    return ([[0,0],[context.canvas.width,0],[context.canvas.width,context.canvas.height],[0,context.canvas.height]] as const)
        .map(([x,y]): [number, number] => [(d*(x-e)-c*(y-f))/determinant, (a*(y-f)-b*(x-e))/determinant]);
}
function clipAxialDomain(context: PdfPaintContext, shading: Extract<PdfShading, {kind: 'axial'}>, points: [number, number][]) {
    const [x0,y0,x1,y1] = shading.coords;
    const length = Math.hypot(x1-x0,y1-y0);
    if (length === 0) return false;
    const ux = (x1-x0)/length;
    const uy = (y1-y0)/length;
    const longitudinal = points.map(([x,y]) => (x-x0)*ux + (y-y0)*uy);
    const transverse = points.map(([x,y]) => (y-y0)*ux - (x-x0)*uy);
    const start = shading.extend[0] ? Math.min(...longitudinal) - 1 : 0;
    const end = shading.extend[1] ? Math.max(...longitudinal) + 1 : length;
    if (start >= end) return false;
    const low = Math.min(...transverse) - 1;
    const high = Math.max(...transverse) + 1;
    context.beginPath();
    for (const [index,[along,across]] of ([[start,low],[end,low],[end,high],[start,high]] as const).entries()) {
        context[index===0 ? 'moveTo' : 'lineTo'](x0+along*ux-across*uy,y0+along*uy+across*ux);
    }
    context.closePath();
    context.clip();
    return true;
}
function clipContainedRadialDomain(context: PdfPaintContext, shading: Extract<PdfShading, {kind: 'radial'}>, points: [number, number][]) {
    const [x0,y0,r0,x1,y1,r1] = shading.coords;
    if (Math.hypot(x1-x0,y1-y0) > Math.abs(r1-r0)) return;
    const growing = r1 >= r0;
    const outer: [number, number, number, boolean] = growing ? [x1,y1,r1,shading.extend[1]] : [x0,y0,r0,shading.extend[0]];
    const inner: [number, number, number, boolean] = growing ? [x0,y0,r0,shading.extend[0]] : [x1,y1,r1,shading.extend[1]];
    context.beginPath();
    if (!outer[3]) {
        context.arc(outer[0],outer[1],Math.max(0,outer[2]),0,Math.PI*2);
    }
    else {
        context.moveTo(...itemAt(points, 0));
        for (const point of points.slice(1)) context.lineTo(...point);
        context.closePath();
    }
    if (!inner[3] && inner[2] > 0) {
        context.moveTo(inner[0]+inner[2],inner[1]);
        context.arc(inner[0],inner[1],inner[2],0,Math.PI*2);
    }
    context.clip('evenodd');
}
export function paintPdfCanvasShading(context: PdfPaintContext, shading: PdfShading, browserRuntime: PdfCanvasRuntime | undefined) {
    context.save();
    try {
        if (shading.bbox) {
            const [x1,y1,x2,y2] = shading.bbox;
            context.beginPath();
            context.rect(x1,y1,x2-x1,y2-y1);
            context.clip();
        }
        if (shading.patternPaint?.background) {
            const points=canvasUserBounds(context);
            if (points.length) {
                context.fillStyle=pdfColorToCss(shading.patternPaint.background);
                context.beginPath();
                context.moveTo(...itemAt(points, 0));
                for (const point of points.slice(1)) context.lineTo(...point);
                context.closePath();
                context.fill();
            }
        }
        if (shading.kind === 'function') {
            const [x1,x2,y1,y2] = shading.domain;
            applyPdfMatrixToContext(context, shading.matrix);
            context.translate(x1,y1);
            context.scale(x2-x1,y2-y1);
            drawRgbaImageData(context, shading, undefined, browserRuntime);
        }
        else if (shading.kind === 'mesh') {
            paintPdfMeshShading(context, shading, browserRuntime);
        }
        else {
            const points = canvasUserBounds(context);
            if (!points.length || shading.kind === 'axial' && !clipAxialDomain(context, shading, points)) return;
            if (shading.kind === 'radial') clipContainedRadialDomain(context, shading, points);
            context.fillStyle = createPdfCanvasGradient(context, shading);
            context.beginPath();
            context.moveTo(...itemAt(points, 0));
            for (const point of points.slice(1)) context.lineTo(...point);
            context.closePath();
            context.fill();
        }
    }
    finally {
        context.restore();
    }
}
function inverseShadingMatrix([a,b,c,d,e,f]: PdfCanvasMatrix): PdfCanvasMatrix | null {
    const determinant=a*d-b*c;
    if (!Number.isFinite(determinant) || determinant===0) return null;
    return [d/determinant,-b/determinant,-c/determinant,a/determinant,
        (c*f-d*e)/determinant,(b*e-a*f)/determinant];
}
export function makePdfCanvasShadingPattern(context: PdfPaintContext, shading: PdfShading, pageMatrix: PdfCanvasMatrix, browserRuntime: PdfCanvasRuntime | undefined, cache: { bitmap?: PdfCanvas; shading?: PdfShading; width?: number; height?: number }) {
    const {a,b,c,d,e,f}=context.getTransform();
    const inverseActual=inverseShadingMatrix([a,b,c,d,e,f]);
    if (!inverseActual || !browserRuntime?.document) return null;
    const {width,height}=context.canvas;
    let {bitmap}=cache;
    if (!bitmap || cache.shading!==shading || cache.width!==width || cache.height!==height) {
        const scale=Math.min(1,4096/width,4096/height,Math.sqrt(4_194_304/(width*height)));
        if (!Number.isFinite(scale) || scale<=0) return null;
        bitmap=browserRuntime.document.createElement('canvas');
        bitmap.width=Math.max(1,Math.floor(width*scale));
        bitmap.height=Math.max(1,Math.floor(height*scale));
        const bitmapContext=bitmap.getContext('2d');
        if (!bitmapContext) return null;
        const rasterScale: PdfCanvasMatrix = [bitmap.width/width,0,0,bitmap.height/height,0,0];
        // The pattern uses the initial user space of its content stream, independent of later path transforms.
        const projection=multiplyPdfCanvasMatrix(pageMatrix,shading.patternPaint?.ctm ?? [1,0,0,1,0,0]);
        bitmapContext.setTransform(...multiplyPdfCanvasMatrix(rasterScale,projection));
        paintPdfCanvasShading(bitmapContext,shading,browserRuntime);
        Object.assign(cache,{shading,width,height,bitmap});
    }
    const xScale=bitmap.width/width,yScale=bitmap.height/height;
    const pattern=context.createPattern(bitmap,'no-repeat');
    if (!pattern || typeof pattern.setTransform!=='function') return null;
    const [pa,pb,pc,pd,pe,pf]=multiplyPdfCanvasMatrix(inverseActual,[1/xScale,0,0,1/yScale,0,0]);
    pattern.setTransform({a:pa,b:pb,c:pc,d:pd,e:pe,f:pf});
    return pattern;
}
export const averagePdfMeshColor = (shading: Extract<PdfShading, { kind: 'mesh' | 'function' }>): [number, number, number] => {
    if (shading.kind === 'function') {
        const bytes = decodeBase64Bytes(shading.rgba);
        const index = 4 * (Math.floor(shading.height/2) * shading.width + Math.floor(shading.width/2));
        return [itemAt(bytes, index) / 255, itemAt(bytes, index + 1) / 255, itemAt(bytes, index + 2) / 255];
    }
    const colors = shading.triangles.flatMap((triangle) => triangle.colors);
    if (colors.length === 0) {
        return [0, 0, 0];
    }
    const total = colors.reduce((sum, color) => [
        sum[0] + color[0],
        sum[1] + color[1],
        sum[2] + color[2],
    ], [0, 0, 0]);
    return [total[0] / colors.length, total[1] / colors.length, total[2] / colors.length];
};
