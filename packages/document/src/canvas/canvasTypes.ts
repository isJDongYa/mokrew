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
import type { PdfCanvas, PdfCanvasImage, PdfPaintContext, PdfPixelBuffer, PdfCanvasRuntime } from './canvasSurface.js';
import type { PdfPreviewPage, PdfRenderOp, PdfRenderResources, PdfShading, PdfSoftMask, PdfTransparencyGroup } from './renderTypes.js';
export type PdfCanvasGradientShading = Extract<PdfShading, { kind: 'axial' }> | Extract<PdfShading, { kind: 'radial' }>;

export interface PdfCanvasCommandEnvironment {
  context: PdfPaintContext;
  readonly page: PdfPreviewPage;
  readonly bitmapSize: { readonly width: number; readonly height: number };
  readonly signal?: AbortSignal;
  fillAlpha: number;
  strokeAlpha: number;
  fillMeshShading: PdfShading | null;
  strokeMeshShading: PdfShading | null;
  activeMatrix: PdfCanvasMatrix;
  activeSoftMask: PdfSoftMask | null;
  activeSoftMaskSurface: PdfSoftMaskSurface | null;
  readonly graphicsStateStack: PdfCanvasGraphicsStackEntry[];
  readonly transparencyGroups: PdfTransparencyGroupEntry[];
  readonly restoreGraphicsSnapshot: (
    snapshot: PdfCanvasGraphicsSnapshot,
  ) => void;
  readonly defaultGraphicsSnapshot: () => PdfCanvasGraphicsSnapshot;
  readonly setActiveSoftMask: (
    softMask: PdfSoftMask | null,
    graphicsWereRestored?: boolean,
  ) => Promise<void>;
  readonly fillCurrentPath: (rule: CanvasFillRule) => void;
  readonly strokeCurrentPath: () => void;
  readonly paintGlyphRun: (
    command: Extract<PdfRenderOp, { type: 'showGlyphRun' }>,
  ) => void;
  readonly loadImageResource: (
    resourceId: string,
  ) => Promise<PdfCanvasImage>;
  alphaIsShape: boolean;
  flatnessTolerance: number;
  browserRuntime?: PdfCanvasRuntime;
  paintElement: (alpha: number, paint: () => void) => void;
  initialMatrix: PdfCanvasMatrix;
  suspendSoftMask: () => SoftMaskSnapshot;
  resumeSoftMask: (snapshot: SoftMaskSnapshot) => void;
  beginText: () => void;
  endText: () => void;
  commitMaskedPaint: (apply: boolean) => Promise<void>;
}

interface SoftMaskSnapshot {
  definition: PdfSoftMask | null;
  surface: PdfSoftMaskSurface | null;
  graphics: PdfCanvasGraphicsSnapshot | null;
}

export type PdfCanvasMatrix = [number, number, number, number, number, number];

export interface PdfSoftMaskSurface {
  canvas: PdfCanvas;
  context: PdfPaintContext;
  maskCanvas: PdfCanvas;
  maskContext: PdfPaintContext;
  parentContext: PdfPaintContext;
  activeMatrix: PdfCanvasMatrix;
  softMask: PdfSoftMask;
  maskReady?: boolean;
}

export interface PdfCanvasGraphicsStackEntry
  extends PdfCanvasGraphicsSnapshot {
  softMask: PdfSoftMask | null;
}

export interface PdfCanvasGraphicsSnapshot {
  fillAlpha: number;
  strokeAlpha: number;
  fillMeshShading: PdfShading | null;
  strokeMeshShading: PdfShading | null;
  activeMatrix: PdfCanvasMatrix;
  alphaIsShape: boolean;
  flatnessTolerance: number;
}

export interface PdfTransparencyGroupSurface {
  canvas: PdfCanvas;
  context: PdfPaintContext;
  parentContext: PdfPaintContext;
  group: PdfTransparencyGroup;
  rasterBounds?: [number, number, number, number] | null;
  backdrop?: PdfPixelBuffer | null;
  empty?: PdfPixelBuffer | null;
}

export interface PdfTransparencyGroupEntry extends PdfTransparencyGroupSurface {
  outerAlpha: number;
  outerStrokeAlpha: number;
  outerAlphaIsShape: boolean;
  outerSoftMask?: SoftMaskSnapshot;
}

export interface PdfCanvasRenderRequest {
  canvas: PdfCanvas;
  page: PdfPreviewPage;
  renderResources: PdfRenderResources;
  scale: number;
  devicePixelRatio?: number;
  signal?: AbortSignal;
  browserRuntime?: PdfCanvasRuntime;
  rasterTile?: {x: number; y: number; width: number; height: number};
  sharedImageCache?: Map<string, Promise<PdfCanvasImage>>;
}
