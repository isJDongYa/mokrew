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
import type { PdfCanvasMatrix, PdfSoftMaskSurface, PdfTransparencyGroupSurface } from './canvasTypes.js';
import type { PdfPreviewPage, PdfSoftMask, PdfTransparencyGroup } from './renderTypes.js';
export const initialPdfCanvasMatrix = (bitmapHeight: number, scale: number, devicePixelRatio: number): PdfCanvasMatrix => [
    scale * devicePixelRatio,
    0,
    0,
    -scale * devicePixelRatio,
    0,
    bitmapHeight,
];
export function multiplyPdfCanvasMatrix(left: PdfCanvasMatrix, right: number[]): PdfCanvasMatrix {
    const [a1, b1, c1, d1, e1, f1] = left;
    const [a2 = 1, b2 = 0, c2 = 0, d2 = 1, e2 = 0, f2 = 0] = right;
    return [
        a1 * a2 + c1 * b2,
        b1 * a2 + d1 * b2,
        a1 * c2 + c1 * d2,
        b1 * c2 + d1 * d2,
        a1 * e2 + c1 * f2 + e1,
        b1 * e2 + d1 * f2 + f1,
    ];
}
export function copyPdfCanvasState(source: PdfPaintContext, target: PdfPaintContext) {
    const copy = <Key extends keyof PdfPaintContext>(key: Key) => { target[key] = source[key]; };
    for (const property of [
        'fillStyle',
        'strokeStyle',
        'globalAlpha',
        'globalCompositeOperation',
        'imageSmoothingEnabled',
        'lineWidth',
        'lineCap',
        'lineJoin',
        'miterLimit',
        'lineDashOffset',
        'font',
        'textAlign',
        'textBaseline',
        'direction',
    ] as const) {
        copy(property);
    }
    if (typeof source.getLineDash === 'function' && typeof target.setLineDash === 'function') {
        target.setLineDash(source.getLineDash());
    }
}
function createCanvasContext(bitmapSize: { width: number; height: number }, errorMessage: string, browserRuntime: PdfCanvasRuntime | undefined): { canvas: PdfCanvas; context: PdfPaintContext } {
    if (!browserRuntime?.document) {
        throw new Error(errorMessage);
    }
    const canvas = browserRuntime.document.createElement('canvas');
    canvas.width = bitmapSize.width;
    canvas.height = bitmapSize.height;
    const context = canvas.getContext('2d');
    if (!context) {
        throw new Error(errorMessage);
    }
    return { canvas, context };
}
function transparencyGroupBounds(group: PdfTransparencyGroup, page: Pick<PdfPreviewPage, 'width' | 'height'>): [number, number, number, number] {
    const [x1, y1, x2, y2] = group.bbox ?? [0, 0, page.width, page.height];
    const x = Math.min(x1, x2);
    const y = Math.min(y1, y2);
    return [x, y, Math.abs(x2 - x1), Math.abs(y2 - y1)];
}
export function createPdfTransparencyGroupSurface(parentContext: PdfPaintContext, page: Pick<PdfPreviewPage, 'width' | 'height'>, bitmapSize: { width: number; height: number }, activeMatrix: PdfCanvasMatrix, group: PdfTransparencyGroup, browserRuntime: PdfCanvasRuntime | undefined): PdfTransparencyGroupSurface {
    const { canvas, context } = createCanvasContext(bitmapSize, 'PDF transparency group rendering requires a 2D canvas surface.', browserRuntime);
    copyPdfCanvasState(parentContext, context);
    context.globalAlpha = 1;
    context.globalCompositeOperation = 'source-over';
    if (!group.isolated) {
        context.setTransform(1, 0, 0, 1, 0, 0);
        context.drawImage(parentContext.canvas, 0, 0);
    }
    context.setTransform(...activeMatrix);
    const [x, y, width, height] = transparencyGroupBounds(group, page);
    context.beginPath();
    context.rect(x, y, width, height);
    context.clip('nonzero');
    context.beginPath();
    const devicePoints = ([[x,y],[x+width,y],[x,y+height],[x+width,y+height]] as const).map(([px,py]): [number, number] => [
        activeMatrix[0]*px+activeMatrix[2]*py+activeMatrix[4],
        activeMatrix[1]*px+activeMatrix[3]*py+activeMatrix[5],
    ]);
    const left=Math.max(0,Math.floor(Math.min(...devicePoints.map(point=>point[0]))));
    const top=Math.max(0,Math.floor(Math.min(...devicePoints.map(point=>point[1]))));
    const right=Math.min(canvas.width,Math.ceil(Math.max(...devicePoints.map(point=>point[0]))));
    const bottom=Math.min(canvas.height,Math.ceil(Math.max(...devicePoints.map(point=>point[1]))));
    const rasterBounds: [number, number, number, number] | null=right>left && bottom>top ? [left,top,right-left,bottom-top] : null;
    const backdrop=group.knockout && rasterBounds ? context.getImageData(...rasterBounds) : null;
    const empty=backdrop ? context.createImageData(backdrop.width,backdrop.height) : null;
    return { canvas, context, parentContext, group, rasterBounds, backdrop, empty };
}
export function paintPdfKnockoutObject(surface: PdfTransparencyGroupSurface, alpha: number, alphaIsShape: boolean, paint: () => void) {
    const {context,backdrop,rasterBounds,empty}=surface;
    if (!backdrop || !rasterBounds || !empty) return;
    const [x,y]=rasterBounds;
    const previous=context.getImageData(...rasterBounds);
    context.save();
    context.putImageData(backdrop,x,y);
    context.globalAlpha=clampCanvasAlpha(alpha);
    paint();
    const painted=context.getImageData(...rasterBounds);

    context.putImageData(empty,x,y);
    context.globalCompositeOperation='source-over';
    context.globalAlpha=alphaIsShape ? clampCanvasAlpha(alpha) : 1;
    paint();
    const shape=context.getImageData(...rasterBounds);
    context.restore();

    for (let pixel=0;pixel<previous.data.length;pixel+=4) {
        const remainder=1-(shape.data[pixel+3] ?? 0)/255;
        const oldAlpha=(previous.data[pixel+3] ?? 0)/255;
        const newAlpha=(painted.data[pixel+3] ?? 0)/255;
        const backdropAlpha=(backdrop.data[pixel+3] ?? 0)/255;
        const outputAlpha=Math.max(0,Math.min(1,newAlpha+remainder*(oldAlpha-backdropAlpha)));
        for(let channel=0;channel<3;channel++) {
            const offset=pixel+channel;
            const premultiplied=(painted.data[offset] ?? 0)*newAlpha
                + remainder*((previous.data[offset] ?? 0)*oldAlpha-(backdrop.data[offset] ?? 0)*backdropAlpha);
            previous.data[offset]=outputAlpha>0 ? premultiplied/outputAlpha : 0;
        }
        previous.data[pixel+3]=255*outputAlpha;
    }
    context.putImageData(previous,x,y);
}
function clampCanvasAlpha(alpha: number): number {
    return Number.isFinite(alpha) ? Math.max(0, Math.min(1, alpha)) : 1;
}
export function composePdfTransparencyGroupSurfaceWithAlpha(surface: PdfTransparencyGroupSurface, alpha: number): void {
    const previousAlpha = surface.parentContext.globalAlpha;
    surface.parentContext.save();
    surface.parentContext.setTransform(1, 0, 0, 1, 0, 0);
    surface.parentContext.globalAlpha = clampCanvasAlpha(alpha);
    if (!surface.group.isolated && alpha === 1 && surface.parentContext.globalCompositeOperation === 'source-over') {
        surface.parentContext.globalCompositeOperation='copy';
    }
    surface.parentContext.drawImage(surface.canvas, 0, 0);
    surface.parentContext.restore();
    surface.parentContext.globalAlpha = previousAlpha;
}
export function createPdfSoftMaskSurface(parentContext: PdfPaintContext, bitmapSize: { width: number; height: number }, activeMatrix: PdfCanvasMatrix, softMask: PdfSoftMask, browserRuntime: PdfCanvasRuntime | undefined): PdfSoftMaskSurface {
    const contentSurface = createCanvasContext(bitmapSize, 'PDF soft-mask rendering requires a 2D content canvas surface.', browserRuntime);
    const maskSurface = createCanvasContext(bitmapSize, 'PDF soft-mask rendering requires a 2D mask canvas surface.', browserRuntime);
    copyPdfCanvasState(parentContext, contentSurface.context);
    copyPdfCanvasState(parentContext, maskSurface.context);
    maskSurface.context.globalAlpha = 1;
    maskSurface.context.globalCompositeOperation = 'source-over';
    contentSurface.context.setTransform(...activeMatrix);
    maskSurface.context.setTransform(...activeMatrix);
    return {
        canvas: contentSurface.canvas,
        context: contentSurface.context,
        maskCanvas: maskSurface.canvas,
        maskContext: maskSurface.context,
        parentContext,
        activeMatrix: [...activeMatrix],
        softMask,
    };
}
function clampUnit(value: number): number {
    return Number.isFinite(value) ? Math.max(0, Math.min(1, value)) : 0;
}
function transferSoftMaskAlpha(surface: PdfSoftMaskSurface, alpha: number): number {
    const transferFunction = surface.softMask.transferFunction;
    if (transferFunction?.kind !== 'lookup') {
        return alpha;
    }
    const sampleIndex = Math.max(0, Math.min(255, Math.round(alpha)));
    return Math.round(clampUnit(transferFunction.samples[sampleIndex] ?? (alpha / 255)) * 255);
}
export function normalizeSoftMaskAlpha(surface: PdfSoftMaskSurface): void {
    const applyLuminosity = surface.softMask.subtype === 'Luminosity';
    const applyTransfer = surface.softMask.transferFunction?.kind === 'lookup';
    if (!applyLuminosity && !applyTransfer) {
        return;
    }
    const { width, height } = surface.maskCanvas;
    const [r=0,g=r,b=g,k=0]=surface.softMask.backdropColor??[];
    const backdropLuma=surface.softMask.group?.colorSpace==='DeviceCMYK'
        ? 1-(.3*Math.min(1,r+k)+.59*Math.min(1,g+k)+.11*Math.min(1,b+k))
        : .3*r + .59*g + .11*b;
    const imageData = surface.maskContext.getImageData(0, 0, width, height);
    const { data } = imageData;
    for (let index = 0; index < data.length; index += 4) {
        let alpha = data[index + 3] ?? 0;
        if (applyLuminosity) {
            const luminosity=itemAt(data, index)*.3 + itemAt(data, index+1)*.59 + itemAt(data, index+2)*.11;
            alpha = Math.round(luminosity*(alpha/255)+backdropLuma*(255-alpha));
            data[index] = 255;
            data[index + 1] = 255;
            data[index + 2] = 255;
        }
        data[index + 3] = transferSoftMaskAlpha(surface, alpha);
    }
    surface.maskContext.putImageData(imageData, 0, 0);
}
export function composePdfSoftMaskSurface(surface: PdfSoftMaskSurface,applySoftMask=true): void {
    if (applySoftMask) {
        surface.context.save();
        surface.context.setTransform(1, 0, 0, 1, 0, 0);
        surface.context.globalCompositeOperation = 'destination-in';
        surface.context.globalAlpha = 1;
        surface.context.drawImage(surface.maskCanvas, 0, 0);
        surface.context.restore();
    }
    surface.parentContext.save();
    surface.parentContext.setTransform(1, 0, 0, 1, 0, 0);
    surface.parentContext.globalAlpha = 1;
    surface.parentContext.globalCompositeOperation = surface.context.globalCompositeOperation;
    surface.parentContext.drawImage(surface.canvas, 0, 0);
    surface.parentContext.restore();
    surface.context.save();
    surface.context.setTransform(1,0,0,1,0,0);
    surface.context.clearRect(0,0,surface.canvas.width,surface.canvas.height);
    surface.context.restore();
}
