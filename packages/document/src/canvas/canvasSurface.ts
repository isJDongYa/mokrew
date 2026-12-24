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
// The PDF renderer runs against both browser canvases and the native export backend.
export interface PdfCanvas {
  width: number;
  height: number;
  getContext(kind: '2d'): PdfPaintContext | null;
}

export interface PdfImage {
  width: number;
  height: number;
  src: string | Uint8Array;
  onload?: ((event: Event) => void) | null;
  onerror?: ((event: Event) => void) | null;
}

export type PdfCanvasImage = PdfCanvas | PdfImage | CanvasImageSource | PdfPixelBuffer;
export interface PdfCanvasRuntime {
  document: { createElement(tag: 'canvas'): PdfCanvas };
  window: { Image?: new () => PdfImage; DOMException?: typeof DOMException };
}

export interface PdfPattern {
  setTransform(matrix: DOMMatrix2DInit): void;
}

export interface PdfPixelBuffer {
  data: { readonly length: number; [index: number]: number; set(input: ArrayLike<number>): void };
  width: number;
  height: number;
}

type CanvasMethods = Pick<CanvasRenderingContext2D,
  | 'arc' | 'beginPath' | 'bezierCurveTo' | 'clearRect' | 'closePath' | 'createLinearGradient'
  | 'createRadialGradient' | 'fillRect' | 'globalAlpha' | 'globalCompositeOperation'
  | 'imageSmoothingEnabled' | 'lineCap' | 'lineDashOffset' | 'lineJoin' | 'lineTo'
  | 'lineWidth' | 'miterLimit' | 'moveTo' | 'rect' | 'restore' | 'save' | 'scale'
  | 'setLineDash' | 'getLineDash' | 'shadowBlur' | 'shadowColor' | 'shadowOffsetX' | 'shadowOffsetY'
  | 'transform' | 'translate' | 'font' | 'textAlign' | 'textBaseline' | 'direction'>;

export interface PdfPaintContext extends CanvasMethods {
  canvas: PdfCanvas;
  fillStyle: string | CanvasGradient | PdfPattern;
  strokeStyle: string | CanvasGradient | PdfPattern;
  clip(rule?: CanvasFillRule): void;
  stroke(): void;
  fill(rule?: CanvasFillRule): void;
  getTransform(): Pick<DOMMatrix, 'a' | 'b' | 'c' | 'd' | 'e' | 'f'>;
  setTransform(a: number, b: number, c: number, d: number, e: number, f: number): void;
  createPattern(image: PdfCanvasImage, repetition: 'repeat' | 'no-repeat'): PdfPattern | null;
  createImageData(width: number, height: number): PdfPixelBuffer;
  getImageData(x: number, y: number, width: number, height: number): PdfPixelBuffer;
  putImageData(image: PdfPixelBuffer, x: number, y: number): void;
  drawImage(image: PdfCanvasImage, x: number, y: number, width?: number, height?: number): void;
}
