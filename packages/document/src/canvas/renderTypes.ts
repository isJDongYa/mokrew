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
export interface PdfPreviewPage {
  pageNumber: number;
  width: number;
  height: number;
  textItems: PdfPreviewTextItem[];
  images: PdfPreviewImage[];
  diagnostics: PdfConformanceDiagnostic[];
  renderOps: PdfRenderOp[];
}

export interface PdfPreviewTextItem {
  text: string;
  x: number;
  y: number;
  width: number;
  height: number;
  fontName?: string;
  fontSize?: number;
}

export interface PdfPreviewImage {
  resourceId: string;
  name: string;
  x: number;
  y: number;
  width: number;
  height: number;
  intrinsicWidth: number;
  intrinsicHeight: number;
  mimeType: string;
  imageUrl: string;
}

export interface PdfConformanceDiagnostic {
  code: string;
  severity: PdfConformanceDiagnosticSeverity;
  source?: string;
  message: string;
  conformanceId?: string;
  standardClauses?: string[];
  pageNumber?: number;
  objectNumber?: number;
  sourceSpan?: { start: number; end: number };
}

export type PdfConformanceDiagnosticSeverity = 'warning' | 'error';

export type PdfRenderOp =
  | { type: 'setQuartzShadow'; shadow: { offset: number[]; radius: number; color: number[]; alpha: number } | null }
  | { type: 'beginText' | 'endText' }
  | { type: 'save' }
  | { type: 'restore' }
  | { type: 'transform'; matrix: number[] }
  | { type: 'setLineWidth'; width: number }
  | { type: 'setLineCap'; style: 'butt' | 'round' | 'square' }
  | { type: 'setLineJoin'; style: 'miter' | 'round' | 'bevel' }
  | { type: 'setMiterLimit'; limit: number }
  | { type: 'setDash'; dashArray: number[]; phase: number }
  | { type: 'setStrokeColor'; color: [number, number, number] }
  | { type: 'setFillColor'; color: [number, number, number] }
  | { type: 'setStrokeShading'; shading: PdfShading }
  | { type: 'setFillShading'; shading: PdfShading }
  | { type: 'paintShading'; shading: PdfShading }
  | { type: 'setStrokeTilingPattern'; pattern: PdfTilingPattern }
  | { type: 'setFillTilingPattern'; pattern: PdfTilingPattern }
  | { type: 'setGraphicsAlpha'; fillAlpha: number; strokeAlpha: number }
  | { type: 'setGraphicsBlendMode'; mode: string }
  | { type: 'setRenderingIntent'; intent: string }
  | { type: 'setFlatnessTolerance'; flatness: number }
  | { type: 'setSmoothnessTolerance'; smoothness: number }
  | { type: 'setStrokeAdjustment'; enabled: boolean }
  | { type: 'setOverprint'; stroke: boolean; fill: boolean; mode: number }
  | { type: 'setAlphaSource'; enabled: boolean }
  | { type: 'setTextKnockout'; enabled: boolean }
  | { type: 'setSoftMask'; softMask: PdfSoftMask | null }
  | { type: 'setTransferFunction'; transferFunction: PdfTransferFunction }
  | { type: 'setBlackGeneration'; blackGeneration: PdfTransferFunction }
  | { type: 'setUndercolorRemoval'; undercolorRemoval: PdfTransferFunction }
  | { type: 'setHalftone'; halftone: PdfHalftone }
  | { type: 'setBlackPointCompensation'; value: 'ON' | 'OFF' | 'Default' }
  | { type: 'beginTransparencyGroup'; group: PdfTransparencyGroup }
  | { type: 'endTransparencyGroup' }
  | {
    type: 'showGlyphRun';
    renderingMode: 0 | 1 | 2 | 3 | 4 | 5 | 6 | 7;
    /** Repeating [glyphIndex, a, b, c, d, e, f] tuples. */
    glyphs: number[];
  }
  | { type: 'beginPath' }
  | { type: 'moveTo'; x: number; y: number }
  | { type: 'lineTo'; x: number; y: number }
  | { type: 'curveTo'; x1: number; y1: number; x2: number; y2: number; x3: number; y3: number }
  | { type: 'closePath' }
  | { type: 'rectangle'; x: number; y: number; width: number; height: number }
  | { type: 'fill'; rule: 'nonzero' | 'evenodd' }
  | { type: 'stroke' }
  | { type: 'fillStroke'; rule: 'nonzero' | 'evenodd' }
  | { type: 'clip'; rule: 'nonzero' | 'evenodd' }
  | { type: 'endPath' }
  | { type: 'drawImage'; resourceId: string; name: string; width: number; height: number; interpolate: boolean }
  | { type: 'drawImageMask'; softMask?: { width: number; height: number; interpolate: boolean; alpha: string }; width: number; height: number; interpolate: boolean; color: [number, number, number]; opaqueBit: 0 | 1; data: string }
  | { type: 'drawInlineImage'; width: number; height: number; interpolate: boolean; rgba: string };

export type PdfShading = {
    patternPaint?: { ctm?: number[]; alpha?: number; background?: [number, number, number]; matrix?: [number, number, number, number, number, number] };
    bbox?: [number, number, number, number];
  } & (
  | { kind: 'function'; rgba: string; interpolate: boolean; domain: [number, number, number, number]; matrix: [number, number, number, number, number, number]; width: number; height: number; data?: string }
  | {
    kind: 'axial';
    coords: [number, number, number, number];
    extend: [boolean, boolean];
    stops: PdfGradientStop[];
  }
  | {
    kind: 'radial';
    coords: [number, number, number, number, number, number];
    extend: [boolean, boolean];
    stops: PdfGradientStop[];
  }
  | {
    kind: 'mesh';
    meshType: 'free-form-gouraud-triangle' | 'lattice-gouraud-triangle' | 'coons-patch' | 'tensor-product-patch';
    triangles: PdfMeshTriangle[];
  });

export interface PdfGradientStop {
  offset: number;
  color: [number, number, number];
}

export interface PdfMeshTriangle {
  points: [[number, number], [number, number], [number, number]];
  colors: [[number, number, number], [number, number, number], [number, number, number]];
}

export interface PdfTilingPattern {
  patternType: 1;
  paintType: 1 | 2;
  tilingType: 1 | 2 | 3;
  bbox: [number, number, number, number];
  xStep: number;
  yStep: number;
  matrix: [number, number, number, number, number, number];
  baseColor?: [number, number, number];
  commands: PdfRenderOp[];
}

export interface PdfSoftMask {
  subtype: 'Alpha' | 'Luminosity';
  group?: PdfTransparencyGroup;
  backdropColor?: number[];
  transferFunction?: PdfSoftMaskTransferFunction;
}

export interface PdfTransparencyGroup {
  ref?: string;
  bbox?: [number, number, number, number];
  colorSpace?: string;
  isolated: boolean;
  knockout: boolean;
  commands?: PdfRenderOp[];
}

export type PdfSoftMaskTransferFunction =
  | { kind: 'identity' }
  | { kind: 'lookup'; samples: number[]; source?: string };

export type PdfTransferFunction =
  | PdfScalarTransferFunction
  | { kind: 'component'; components: PdfScalarTransferFunction[] };

export type PdfScalarTransferFunction =
  | { kind: 'identity' }
  | { kind: 'default' }
  | { kind: 'lookup'; samples: number[]; source?: string };

export type PdfHalftone =
  | { kind: 'default' }
  | {
    kind: 'screen';
    halftoneType: 1;
    frequency?: number;
    angle?: number;
    spotFunction?: string;
  }
  | {
    kind: 'dictionary';
    halftoneType?: number;
    keys: string[];
  };

export interface PdfRenderResources {
  /** First glyph index represented by glyphPaths. */
  glyphOffset: number;
  /** Total number of glyph paths known by the parsed-document session. */
  glyphVersion: number;
  /**
   * Packed glyph paths. Opcodes are followed by their numeric operands:
   * 0 moveTo, 1 lineTo, 2 curveTo, 3 closePath.
   */
  glyphPaths: number[][];
}
