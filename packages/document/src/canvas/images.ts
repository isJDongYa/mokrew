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
import { isList, isObject, numbers } from '@mokrew/contracts/field-values';
import { isBox, isMatrix, isPair } from '@mokrew/contracts/pdf-values';
import {
  type Check, choice, either, finite, flag, list, nullable, optional, reader, shape, strings, text,
} from '@mokrew/contracts/response-checks';
import type { PdfPreviewPage, PdfRenderOp, PdfRenderResources, PdfShading } from './renderTypes.js';

export type { PdfPreviewPage, PdfRenderResources } from './renderTypes.js';

function triple<T>(check: Check<T>): Check<[T, T, T]> {
  return (value): value is [T, T, T] => isList(value) && value.length === 3
    && check(value[0]) && check(value[1]) && check(value[2]);
}

const rgb = triple(finite);
const extend = (value: unknown): value is [boolean, boolean] =>
  isList(value) && value.length === 2 && flag(value[0]) && flag(value[1]);
const stops = list(shape({ offset: finite, color: rgb }));
const paint = {
  bbox: optional(isBox),
  patternPaint: optional(shape({
    ctm: optional(numbers), alpha: optional(finite), background: optional(rgb), matrix: optional(isMatrix),
  })),
};
const size = { width: finite, height: finite };
const image = { ...size, interpolate: flag };
const shading: Check<PdfShading> = either(
  shape({ ...paint, ...image, kind: choice('function'), rgba: text, domain: isBox, matrix: isMatrix, data: optional(text) }),
  shape({ ...paint, kind: choice('axial'), coords: isBox, extend, stops }),
  shape({ ...paint, kind: choice('radial'), coords: isMatrix, extend, stops }),
  shape({
    ...paint, kind: choice('mesh'),
    meshType: choice('free-form-gouraud-triangle', 'lattice-gouraud-triangle', 'coons-patch', 'tensor-product-patch'),
    triangles: list(shape({ points: triple(isPair), colors: triple(rgb) })),
  }),
);

function isOperation(value: unknown): value is PdfRenderOp {
  return isObject(value) && text(value.type) && operations.get(value.type)?.(value) === true;
}

const commands = list(isOperation);
const pattern = shape({
  patternType: choice(1), paintType: choice(1, 2), tilingType: choice(1, 2, 3), bbox: isBox,
  xStep: finite, yStep: finite, matrix: isMatrix, baseColor: optional(rgb), commands,
});
const group = shape({
  ref: optional(text), bbox: optional(isBox), colorSpace: optional(text), isolated: flag,
  knockout: flag, commands: optional(commands),
});
const maskTransfer = either(
  shape({ kind: choice('identity') }),
  shape({ kind: choice('lookup'), samples: numbers, source: optional(text) }),
);
const softMask = nullable(shape({
  subtype: choice('Alpha', 'Luminosity'), group: optional(group),
  backdropColor: optional(numbers), transferFunction: optional(maskTransfer),
}));
const defaultKind = shape({ kind: choice('default') });
const scalar = either(defaultKind, maskTransfer);
const transfer = either(scalar, shape({ kind: choice('component'), components: list(scalar) }));
const halftone = either(
  defaultKind,
  shape({ kind: choice('screen'), halftoneType: choice(1), frequency: optional(finite), angle: optional(finite), spotFunction: optional(text) }),
  shape({ kind: choice('dictionary'), halftoneType: optional(finite), keys: strings }),
);
const shadow = nullable(shape({ offset: numbers, radius: finite, color: numbers, alpha: finite }));
const rule = choice('nonzero', 'evenodd');
const point = { x: finite, y: finite };

// Validate the selected variant only. Patterns and soft masks may themselves contain commands.
const operations: ReadonlyMap<string, Check<PdfRenderOp>> = new Map(Object.entries({
  setQuartzShadow: shape({ type: choice('setQuartzShadow'), shadow }),
  beginText: shape({ type: choice('beginText') }),
  endText: shape({ type: choice('endText') }),
  save: shape({ type: choice('save') }),
  restore: shape({ type: choice('restore') }),
  transform: shape({ type: choice('transform'), matrix: isMatrix }),
  setLineWidth: shape({ type: choice('setLineWidth'), width: finite }),
  setLineCap: shape({ type: choice('setLineCap'), style: choice('butt', 'round', 'square') }),
  setLineJoin: shape({ type: choice('setLineJoin'), style: choice('miter', 'round', 'bevel') }),
  setMiterLimit: shape({ type: choice('setMiterLimit'), limit: finite }),
  setDash: shape({ type: choice('setDash'), dashArray: numbers, phase: finite }),
  setStrokeColor: shape({ type: choice('setStrokeColor'), color: rgb }),
  setFillColor: shape({ type: choice('setFillColor'), color: rgb }),
  setStrokeShading: shape({ type: choice('setStrokeShading'), shading }),
  setFillShading: shape({ type: choice('setFillShading'), shading }),
  paintShading: shape({ type: choice('paintShading'), shading }),
  setStrokeTilingPattern: shape({ type: choice('setStrokeTilingPattern'), pattern }),
  setFillTilingPattern: shape({ type: choice('setFillTilingPattern'), pattern }),
  setGraphicsAlpha: shape({ type: choice('setGraphicsAlpha'), fillAlpha: finite, strokeAlpha: finite }),
  setGraphicsBlendMode: shape({ type: choice('setGraphicsBlendMode'), mode: text }),
  setRenderingIntent: shape({ type: choice('setRenderingIntent'), intent: text }),
  setFlatnessTolerance: shape({ type: choice('setFlatnessTolerance'), flatness: finite }),
  setSmoothnessTolerance: shape({ type: choice('setSmoothnessTolerance'), smoothness: finite }),
  setStrokeAdjustment: shape({ type: choice('setStrokeAdjustment'), enabled: flag }),
  setOverprint: shape({ type: choice('setOverprint'), stroke: flag, fill: flag, mode: finite }),
  setAlphaSource: shape({ type: choice('setAlphaSource'), enabled: flag }),
  setTextKnockout: shape({ type: choice('setTextKnockout'), enabled: flag }),
  setSoftMask: shape({ type: choice('setSoftMask'), softMask }),
  setTransferFunction: shape({ type: choice('setTransferFunction'), transferFunction: transfer }),
  setBlackGeneration: shape({ type: choice('setBlackGeneration'), blackGeneration: transfer }),
  setUndercolorRemoval: shape({ type: choice('setUndercolorRemoval'), undercolorRemoval: transfer }),
  setHalftone: shape({ type: choice('setHalftone'), halftone }),
  setBlackPointCompensation: shape({ type: choice('setBlackPointCompensation'), value: choice('ON', 'OFF', 'Default') }),
  beginTransparencyGroup: shape({ type: choice('beginTransparencyGroup'), group }),
  endTransparencyGroup: shape({ type: choice('endTransparencyGroup') }),
  showGlyphRun: shape({ type: choice('showGlyphRun'), renderingMode: choice(0, 1, 2, 3, 4, 5, 6, 7), glyphs: numbers }),
  beginPath: shape({ type: choice('beginPath') }),
  moveTo: shape({ type: choice('moveTo'), ...point }),
  lineTo: shape({ type: choice('lineTo'), ...point }),
  curveTo: shape({ type: choice('curveTo'), x1: finite, y1: finite, x2: finite, y2: finite, x3: finite, y3: finite }),
  closePath: shape({ type: choice('closePath') }),
  rectangle: shape({ type: choice('rectangle'), ...point, ...size }),
  fill: shape({ type: choice('fill'), rule }),
  stroke: shape({ type: choice('stroke') }),
  fillStroke: shape({ type: choice('fillStroke'), rule }),
  clip: shape({ type: choice('clip'), rule }),
  endPath: shape({ type: choice('endPath') }),
  drawImage: shape({ type: choice('drawImage'), ...image, resourceId: text, name: text }),
  drawImageMask: shape({
    type: choice('drawImageMask'), ...image, softMask: optional(shape({ ...image, alpha: text })),
    color: rgb, opaqueBit: choice(0, 1), data: text,
  }),
  drawInlineImage: shape({ type: choice('drawInlineImage'), ...image, rgba: text }),
} satisfies Record<PdfRenderOp['type'], Check<PdfRenderOp>>));

export const isPdfRenderResources = shape<PdfRenderResources>({
  glyphOffset: finite, glyphVersion: finite, glyphPaths: list(numbers),
});
export const readPdfRenderResources = reader(isPdfRenderResources, 'PDF render resources');

export const isPdfPreviewPage = shape<PdfPreviewPage>({
  pageNumber: finite, ...size, renderOps: commands,
  textItems: list(shape({ text, ...point, ...size, fontName: optional(text), fontSize: optional(finite) })),
  images: list(shape({
    resourceId: text, name: text, ...point, ...size, intrinsicWidth: finite,
    intrinsicHeight: finite, mimeType: text, imageUrl: text,
  })),
  diagnostics: list(shape({
    code: text, severity: choice('warning', 'error'), source: optional(text), message: text,
    conformanceId: optional(text), standardClauses: optional(strings), pageNumber: optional(finite),
    objectNumber: optional(finite), sourceSpan: optional(shape({ start: finite, end: finite })),
  })),
});
const readPage = reader(isPdfPreviewPage, 'PDF preview page');

export async function replacePdfImageUrls(value: unknown, resolve: (resource: string) => Promise<string>): Promise<PdfPreviewPage> {
  const requests = new Map<string, Promise<string>>();
  async function visit(item: unknown): Promise<unknown> {
    if (typeof item === 'string' && item.startsWith('echo-resource:')) {
      const resource = item.slice('echo-resource:'.length);
      const pending = requests.get(resource) ?? resolve(resource);
      requests.set(resource, pending);
      return pending;
    }
    if (isList(item)) return Promise.all(item.map(visit));
    if (isObject(item)) return Object.fromEntries(await Promise.all(
      Object.entries(item).map(async ([key, entry]) => [key, await visit(entry)] as const),
    ));
    return item;
  }
  return readPage(await visit(value));
}
