import type { PdfPreviewPage, PdfRenderOp, PdfRenderResources, PdfShading, PdfSoftMask, PdfTransparencyGroup } from './renderTypes.js';
export type PdfCanvasGradientShading = Extract<PdfShading, { kind: 'axial' }> | Extract<PdfShading, { kind: 'radial' }>;

export interface PdfCanvasCommandEnvironment {
  context: CanvasRenderingContext2D;
  readonly page: PdfPreviewPage;
  readonly bitmapSize: { readonly width: number; readonly height: number };
  readonly signal?: { aborted: boolean };
  fillAlpha: number;
  strokeAlpha: number;
  fillMeshShading: PdfShading | null;
  strokeMeshShading: PdfShading | null;
  activeMatrix: PdfCanvasMatrix;
  activeSoftMask: PdfSoftMask | null;
  activeSoftMaskSurface: PdfSoftMaskSurface | null;
  readonly graphicsStateStack: PdfCanvasGraphicsStackEntry[];
  readonly transparencyGroups: PdfTransparencyGroupSurface[];
  readonly restoreGraphicsSnapshot: (
    snapshot: PdfCanvasGraphicsSnapshot,
  ) => void;
  readonly defaultGraphicsSnapshot: () => PdfCanvasGraphicsSnapshot;
  readonly setActiveSoftMask: (
    softMask: PdfSoftMask | null,
  graphics?: unknown,) => Promise<void>;
  readonly fillCurrentPath: (rule: CanvasFillRule) => void;
  readonly strokeCurrentPath: () => void;
  readonly paintGlyphRun: (
    command: Extract<PdfRenderOp, { type: 'showGlyphRun' }>,
  ) => void;
  readonly loadImageResource: (
    resourceId: string,
  ) => Promise<CanvasImageSource>;
  readonly eraseKnockoutElement: (alpha: number, paint: () => void) => void;
  readonly withAlpha: (alpha: number, paint: () => void) => void;
  alphaIsShape?: boolean;
  flatnessTolerance?: number;
  browserRuntime?: Pick<Window, 'document' | 'window'>;
  paintElement?: (...args: any[]) => any;
  initialMatrix?: Record<string, any>;
  suspendSoftMask?: (...args: any[]) => any;
  resumeSoftMask?: (...args: any[]) => any;
  beginText?: (...args: any[]) => any;
  endText?: (...args: any[]) => any;
  commitMaskedPaint?: (...args: any[]) => any;
}

export type PdfCanvasMatrix = [number, number, number, number, number, number];

export interface PdfSoftMaskSurface {
  canvas: HTMLCanvasElement;
  context: CanvasRenderingContext2D;
  maskCanvas: HTMLCanvasElement;
  maskContext: CanvasRenderingContext2D;
  parentContext: CanvasRenderingContext2D;
  activeMatrix: PdfCanvasMatrix;
  softMask: PdfSoftMask;
}

export interface PdfCanvasGraphicsStackEntry
  extends PdfCanvasGraphicsSnapshot {
  softMask: PdfSoftMask | null;
  alphaIsShape?: boolean;
}

export interface PdfCanvasGraphicsSnapshot {
  fillAlpha: number;
  strokeAlpha: number;
  fillMeshShading: PdfShading | null;
  strokeMeshShading: PdfShading | null;
  activeMatrix: PdfCanvasMatrix;
  alphaIsShape?: boolean;
  flatnessTolerance?: number;
}

export interface PdfTransparencyGroupSurface {
  canvas: HTMLCanvasElement;
  context: CanvasRenderingContext2D;
  parentContext: CanvasRenderingContext2D;
  group: PdfTransparencyGroup;
  outerAlpha?: number;
  outerStrokeAlpha?: number;
  outerAlphaIsShape?: boolean;
  outerSoftMask?: PdfSoftMask | null;
  rasterBounds?: number[] | null;
  backdrop?: ImageData | null;
  empty?: ImageData | null;
}

export interface PdfCanvasRenderRequest {
  canvas: HTMLCanvasElement;
  page: PdfPreviewPage;
  renderResources: PdfRenderResources;
  scale: number;
  devicePixelRatio?: number;
  signal?: { aborted: boolean };
  browserRuntime?: any;
  rasterTile?: {x: number; y: number; width: number; height: number};
  sharedImageCache?: any;
}
