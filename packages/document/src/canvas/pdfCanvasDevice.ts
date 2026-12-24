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
import { omitUndefined, optionalField, itemAt } from '@mokrew/contracts/field-values';
import type { PdfCanvasImage, PdfPaintContext } from './canvasSurface.js';
import type { PdfCanvasCommandEnvironment, PdfCanvasGraphicsStackEntry, PdfTransparencyGroupEntry, PdfCanvasGraphicsSnapshot, PdfCanvasMatrix, PdfCanvasRenderRequest, PdfSoftMaskSurface } from './canvasTypes.js';
import type { PdfRenderOp, PdfShading, PdfSoftMask } from './renderTypes.js';
import { composePdfSoftMaskSurface, copyPdfCanvasState, createPdfSoftMaskSurface, initialPdfCanvasMatrix, normalizeSoftMaskAlpha, paintPdfKnockoutObject, } from './pdfCanvasTransparencyGroups.js';
import { clampPdfAlpha, PdfCanvasRenderError, resolvePdfCanvasBitmapSize } from './canvasBasics.js';
import { averagePdfMeshColor, makePdfCanvasShadingPattern, paintPdfCanvasShading, pdfColorToCss } from './canvasShading.js';
import { appendPdfGlyphPathToContext, missingGlyphResourceError } from './canvasGlyphs.js';
import { standardGlyphPainter } from './pdfStandardGlyph.js';
import { applyPdfMatrixToContext } from './canvasMatrix.js';
import { paintPdfCanvasCommands } from './pdfCanvasCommandPainter.js';
import { loadPdfImageResource } from './canvasImages.js';
import { pdfTileReplayBounds } from './pdfTileReplay.js';
export { pdfTileReplayBounds };
export { PdfCanvasRenderError, pdfBlendModeToCanvasOperation, resolvePdfCanvasBitmapSize } from './canvasBasics.js';
export async function renderPdfPageToCanvas({ canvas, page, renderResources, scale, devicePixelRatio = 1, signal, browserRuntime,
    rasterTile,
    sharedImageCache = new Map<string, Promise<PdfCanvasImage>>(), }: PdfCanvasRenderRequest): Promise<void> {
    const rootContext = canvas.getContext('2d');
    if (!rootContext) {
        throw new PdfCanvasRenderError('pdf-render-canvas.context-unavailable', 'PDF canvas rendering requires a 2D canvas context.');
    }
    const pageBitmap = resolvePdfCanvasBitmapSize(page, scale, devicePixelRatio);
    if (rasterTile && (![rasterTile.x,rasterTile.y,rasterTile.width,rasterTile.height].every(Number.isSafeInteger)
        || rasterTile.x<0 || rasterTile.y<0 || rasterTile.width<1 || rasterTile.height<1
        || rasterTile.x+rasterTile.width>pageBitmap.width || rasterTile.y+rasterTile.height>pageBitmap.height)) {
        throw new PdfCanvasRenderError('pdf-render-canvas.invalid-tile','PDF raster tile lies outside the destination bitmap.');
    }
    if (rasterTile) {
        const clip = pdfTileReplayBounds(page.renderOps, pageBitmap, rasterTile);
        if (clip !== rasterTile) {
            signal?.throwIfAborted?.();
            const scratch = browserRuntime?.document.createElement('canvas');
            const scratchContext = scratch?.getContext('2d');
            if (!scratch || !scratchContext) throw new PdfCanvasRenderError('pdf-render-canvas.invalid-tile','Missing tile canvas context');
            try {
                await paintPdfRegion(omitUndefined({canvas:scratch,page,renderResources,scale,devicePixelRatio,signal,
                    browserRuntime,rasterTile:clip,sharedImageCache}),scratchContext,pageBitmap);
                signal?.throwIfAborted?.();
                canvas.width=rasterTile.width;
                canvas.height=rasterTile.height;
                rootContext.drawImage(scratch, clip.x-rasterTile.x, clip.y-rasterTile.y);
            } finally {
                scratch.width=scratch.height=0;
            }
            return;
        }
    }
    return paintPdfRegion(omitUndefined({canvas,page,renderResources,scale,devicePixelRatio,signal,browserRuntime,rasterTile,
        sharedImageCache}),rootContext,pageBitmap);
}

async function paintPdfRegion({canvas,page,renderResources,scale,devicePixelRatio,signal,browserRuntime,rasterTile,
    sharedImageCache}: PdfCanvasRenderRequest & Required<Pick<PdfCanvasRenderRequest,'sharedImageCache'|'devicePixelRatio'>>,rootContext: PdfPaintContext,pageBitmap: ReturnType<typeof resolvePdfCanvasBitmapSize>) {
    const bitmapSize = rasterTile ? {width:rasterTile.width,height:rasterTile.height} : pageBitmap;
    canvas.width = bitmapSize.width;
    canvas.height = bitmapSize.height;
    rootContext.setTransform(1, 0, 0, 1, 0, 0);
    rootContext.clearRect(0, 0, bitmapSize.width, bitmapSize.height);
    rootContext.save();
    let context = rootContext;
    try {
        const glyphPaths = renderResources.glyphPaths;
        const imageResourceUrls = new Map(page.images.map((image) => [image.resourceId, image.imageUrl]));
        const loadImage = (resourceId: string) => {
            const current = sharedImageCache.get(resourceId);
            if (current) {
                return current;
            }
            const imageUrl = imageResourceUrls.get(resourceId);
            if (!imageUrl) {
                return Promise.reject(new PdfCanvasRenderError('pdf-render-canvas.image-resource-missing', `PDF image resource is unavailable: ${resourceId}`));
            }
            const pending = loadPdfImageResource(imageUrl, signal, browserRuntime);
            sharedImageCache.set(resourceId, pending);
            return pending;
        };
        // Canvas allocation rounds outwards, but the PDF baseline is relative
        // to the mathematical page edge, including when rendering a tile.
        const initialMatrix = initialPdfCanvasMatrix(page.height * scale * devicePixelRatio, scale, devicePixelRatio);
        if (rasterTile) {
            initialMatrix[4] -= rasterTile.x;
            initialMatrix[5] -= rasterTile.y;
        }
        let activeMatrix = initialMatrix;
        context.setTransform(...initialMatrix);
        let fillAlpha = 1;
        let strokeAlpha = 1;
        let alphaIsShape = false;
        let flatnessTolerance=0;
        let fillMeshShading: PdfShading | null = null;
        let strokeMeshShading: PdfShading | null = null;
        let transparencyGroups: PdfTransparencyGroupEntry[] = [];
        let graphicsStateStack: PdfCanvasGraphicsStackEntry[] = [];
        let activeSoftMask: PdfSoftMask | null = null;
        let activeSoftMaskSurface: PdfSoftMaskSurface | null = null;
        let activeSoftMaskGraphics: PdfCanvasGraphicsSnapshot | null = null;
        let textClipStack: {matrix: PdfCanvasMatrix; path: number[]}[][] = [];
        const shadingPatternCache = {};
        let environment: PdfCanvasCommandEnvironment;
        const currentGraphicsSnapshot = (): PdfCanvasGraphicsSnapshot => ({
            fillAlpha,
            strokeAlpha,
            alphaIsShape,
            flatnessTolerance,
            fillMeshShading,
            strokeMeshShading,
            activeMatrix: [...activeMatrix],
        });
        const withAlpha = (alpha: number, paint: () => void) => {
            const previousAlpha = context.globalAlpha;
            context.globalAlpha = clampPdfAlpha(alpha);
            paint();
            context.globalAlpha = previousAlpha;
        };
        const activeKnockoutGroup = () => {
            const surface = transparencyGroups[transparencyGroups.length - 1] ?? null;
            return surface?.group.knockout && context === surface.context ? surface : null;
        };
        const paintElement = (alpha: number, paint: () => void) => {
            const group = activeKnockoutGroup();
            if (group) paintPdfKnockoutObject(group, alpha, alphaIsShape, paint);
            else withAlpha(alpha, paint);
        };
        const paintWithShadingPattern=(shading: PdfShading,stroke: boolean,paint: () => void)=>{
            const canvasPattern=makePdfCanvasShadingPattern(context,shading,initialMatrix,browserRuntime,shadingPatternCache);
            if (!canvasPattern) return;
            const {alpha=1}=shading.patternPaint ?? {};
            context.save();
            try {
                context[stroke ? 'strokeStyle' : 'fillStyle']=canvasPattern;
                paintElement((stroke ? strokeAlpha : fillAlpha)*alpha,paint);
            }
            finally { context.restore(); }
        };
        const fillCurrentPath = (rule: CanvasFillRule) => {
            const shading = fillMeshShading;
            if (shading?.patternPaint) return paintWithShadingPattern(shading,false,()=>context.fill(rule));
            if (shading) {
                paintElement(fillAlpha, () => {
                    context.save();
                    context.clip(rule);
                    paintPdfCanvasShading(context, shading, browserRuntime);
                    context.restore();
                });
                return;
            }
            paintElement(fillAlpha, () => context.fill(rule));
        };
        const strokeCurrentPath = () => {
            if (strokeMeshShading?.patternPaint) return paintWithShadingPattern(strokeMeshShading,true,()=>context.stroke());
            if (strokeMeshShading?.kind === 'function' || strokeMeshShading?.kind === 'mesh') {
                const previousStrokeStyle = context.strokeStyle;
                context.strokeStyle = pdfColorToCss(averagePdfMeshColor(strokeMeshShading));
                paintElement(strokeAlpha, () => context.stroke());
                context.strokeStyle = previousStrokeStyle;
                return;
            }
            paintElement(strokeAlpha, () => context.stroke());
        };
        const paintGlyphPath = (renderingMode: Extract<PdfRenderOp, { type: 'showGlyphRun' }>['renderingMode']) => {
            const paintMode = renderingMode & 3;
            if (paintMode === 0) {
                fillCurrentPath('nonzero');
            }
            else if (paintMode === 1) {
                strokeCurrentPath();
            }
            else if (paintMode === 2) {
                fillCurrentPath('nonzero');
                strokeCurrentPath();
            }
        };
        const matrixSnapshot = (): PdfCanvasMatrix => {
            const { a, b, c, d, e, f } = context.getTransform();
            return [a, b, c, d, e, f];
        };
        const beginText = () => { textClipStack.push([]); };
        const endText = () => {
            const paths = textClipStack.pop();
            if (!paths?.length) return;
            const restoreTransform = matrixSnapshot();
            context.beginPath();
            for (const { matrix, path } of paths) {
                context.setTransform(...matrix);
                appendPdfGlyphPathToContext(context, path);
            }
            context.setTransform(...restoreTransform);
            context.clip('nonzero');
            context.beginPath();
        };
        const paintStandard = standardGlyphPainter(() => {
                if (!browserRuntime) throw new PdfCanvasRenderError('pdf-render-canvas.image-surface-unavailable', 'PDF glyphs require a canvas surface');
                return browserRuntime.document.createElement('canvas');
            });
        const paintGlyphRun = (command: Extract<PdfRenderOp, { type: 'showGlyphRun' }> & Partial<{ standardEm: number }>) => {
            if (command.renderingMode === 3) {
                return;
            }
            const textSpace = matrixSnapshot();
            for (let cursor = 0; cursor + 6 < command.glyphs.length; cursor += 7) {
                const glyphIndex = itemAt(command.glyphs, cursor);
                const path = glyphPaths[glyphIndex];
                if (!path) {
                    throw missingGlyphResourceError(glyphIndex);
                }
                if (path.length === 0) {
                    continue;
                }
                context.save();
                applyPdfMatrixToContext(context, command.glyphs.slice(cursor + 1, cursor + 7));
                if (command.standardEm && command.renderingMode === 0 && !fillMeshShading && !activeKnockoutGroup()
                    && browserRuntime?.document?.createElement
                    && paintStandard(context, path, glyphIndex, command.standardEm, clampPdfAlpha(fillAlpha))) {
                    context.restore();
                    continue;
                }
                if (command.renderingMode >= 4) {
                    textClipStack.at(-1)?.push({ matrix: matrixSnapshot(), path });
                }
                if (command.renderingMode !== 7) {
                    context.beginPath();
                    appendPdfGlyphPathToContext(context, path);
                    // Glyph outlines use the font matrix, while line width and paint use page user space.
                    context.setTransform(...textSpace);
                    paintGlyphPath(command.renderingMode);
                }
                context.restore();
            }
        };
        const restoreGraphicsSnapshot = (snapshot: PdfCanvasGraphicsSnapshot) => {
            fillAlpha = snapshot.fillAlpha;
            strokeAlpha = snapshot.strokeAlpha;
            alphaIsShape = snapshot.alphaIsShape;
            flatnessTolerance = snapshot.flatnessTolerance;
            fillMeshShading = snapshot.fillMeshShading;
            strokeMeshShading = snapshot.strokeMeshShading;
            activeMatrix = [...snapshot.activeMatrix];
        };
        const defaultGraphicsSnapshot = (): PdfCanvasGraphicsSnapshot => ({
            fillAlpha: 1,
            strokeAlpha: 1,
            alphaIsShape: false,
            flatnessTolerance: 0,
            fillMeshShading: null,
            strokeMeshShading: null,
            activeMatrix: [...initialMatrix],
        });
        const paintSoftMaskGroupCommands = async (surface: PdfSoftMaskSurface, graphicsSnapshot: PdfCanvasGraphicsSnapshot, commands: PdfRenderOp[]) => {
            const previousContext = context;
            const previousGraphics = currentGraphicsSnapshot();
            const previousTransparencyGroups = transparencyGroups;
            const previousGraphicsStateStack = graphicsStateStack;
            const previousSoftMask = activeSoftMask;
            const previousSoftMaskSurface = activeSoftMaskSurface;
            const previousSoftMaskGraphics = activeSoftMaskGraphics;
            const previousTextClipStack = textClipStack;
            context = surface.maskContext;
            transparencyGroups = [];
            graphicsStateStack = [];
            activeSoftMask = null;
            activeSoftMaskSurface = null;
            activeSoftMaskGraphics = null;
            textClipStack = [];
            restoreGraphicsSnapshot({ ...graphicsSnapshot, fillAlpha: 1, strokeAlpha: 1, alphaIsShape: false });
            try {
                await paintPdfCanvasCommands(commands, environment);
            }
            finally {
                context = previousContext;
                transparencyGroups = previousTransparencyGroups;
                graphicsStateStack = previousGraphicsStateStack;
                activeSoftMask = previousSoftMask;
                activeSoftMaskSurface = previousSoftMaskSurface;
                activeSoftMaskGraphics = previousSoftMaskGraphics;
                textClipStack = previousTextClipStack;
                restoreGraphicsSnapshot(previousGraphics);
            }
        };
        const commitMaskedPaint = async (applySoftMask: boolean) => {
            const surface=activeSoftMaskSurface;
            if (!surface || context!==surface.context || !activeSoftMask || !activeSoftMaskGraphics) return;
            if (applySoftMask && !surface.maskReady) {
                await paintSoftMaskGroupCommands(surface, activeSoftMaskGraphics, activeSoftMask.group?.commands ?? []);
                if (signal?.aborted) return;
                normalizeSoftMaskAlpha(surface);
                surface.maskReady = true;
            }
            composePdfSoftMaskSurface(surface,applySoftMask);
        };
        const suspendSoftMask = () => {
            const snapshot={ definition:activeSoftMask, surface:activeSoftMaskSurface, graphics:activeSoftMaskGraphics };
            activeSoftMask=null;
            activeSoftMaskSurface=null;
            activeSoftMaskGraphics=null;
            return snapshot;
        };
        const resumeSoftMask = (snapshot: ReturnType<typeof suspendSoftMask>) => {
            activeSoftMask=snapshot.definition;
            activeSoftMaskSurface=snapshot.surface;
            activeSoftMaskGraphics=snapshot.graphics;
        };
        const finishActiveSoftMask = (keepGraphics: boolean) => {
            const surface=activeSoftMaskSurface;
            if (!surface) return;
            if (context===surface.context) {
                context=surface.parentContext;
                if (keepGraphics) {
                    copyPdfCanvasState(surface.context,context);
                    context.setTransform(...activeMatrix);
                }
            }
            activeSoftMask = null;
            activeSoftMaskSurface = null;
            activeSoftMaskGraphics = null;
        };
        const startActiveSoftMask = (softMask: PdfSoftMask) => {
            activeSoftMask = softMask;
            activeSoftMaskGraphics = currentGraphicsSnapshot();
            activeSoftMaskSurface = createPdfSoftMaskSurface(context, bitmapSize, activeMatrix, softMask, browserRuntime);
            context = activeSoftMaskSurface.context;
        };
        const setActiveSoftMask = async (softMask: PdfSoftMask | null, graphicsWereRestored = false) => {
            if (activeSoftMask === softMask) {
                return;
            }
            finishActiveSoftMask(!graphicsWereRestored);
            if (softMask && !signal?.aborted) {
                startActiveSoftMask(softMask);
            }
        };
        environment = {
            get context() { return context; },
            set context(value) { context = value; },
            page,
            bitmapSize,
            initialMatrix,
            ...optionalField('browserRuntime', browserRuntime),
            ...(signal ? { signal } : {}),
            get fillAlpha() { return fillAlpha; },
            set fillAlpha(value) { fillAlpha = value; },
            get strokeAlpha() { return strokeAlpha; },
            set strokeAlpha(value) { strokeAlpha = value; },
            get alphaIsShape() { return alphaIsShape; },
            set alphaIsShape(value) { alphaIsShape = value; },
            get flatnessTolerance() { return flatnessTolerance; },
            set flatnessTolerance(value) { flatnessTolerance = value; },
            get fillMeshShading() { return fillMeshShading; },
            set fillMeshShading(value) { fillMeshShading = value; },
            get strokeMeshShading() { return strokeMeshShading; },
            set strokeMeshShading(value) { strokeMeshShading = value; },
            get activeMatrix() { return activeMatrix; },
            set activeMatrix(value) { activeMatrix = value; },
            get activeSoftMask() { return activeSoftMask; },
            set activeSoftMask(value) { activeSoftMask = value; },
            get activeSoftMaskSurface() { return activeSoftMaskSurface; },
            set activeSoftMaskSurface(value) { activeSoftMaskSurface = value; },
            get graphicsStateStack() { return graphicsStateStack; },
            get transparencyGroups() { return transparencyGroups; },
            restoreGraphicsSnapshot,
            defaultGraphicsSnapshot,
            setActiveSoftMask,
            fillCurrentPath,
            strokeCurrentPath,
            paintGlyphRun,
            beginText,
            endText,
            loadImageResource: loadImage,
            paintElement,
            commitMaskedPaint,
            suspendSoftMask,
            resumeSoftMask,
        };
        await paintPdfCanvasCommands(page.renderOps, environment);
    }
    finally {
        rootContext.restore();
    }
}
