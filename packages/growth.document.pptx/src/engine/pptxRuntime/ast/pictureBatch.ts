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
import { strings } from '@mokrew/contracts/field-values';
export const PPTX_PICTURE_BATCH_LIMIT = 16;
export const PPTX_PICTURE_PAYLOAD_LIMIT = 96 * 1024 * 1024;
export { PPTX_PICTURE_MAXIMUM_AXIS } from '@mokrew/pptx-shared/pptx-picture-effects';
export const PPTX_PICTURE_MAXIMUM_PIXELS = 32 * 1024 * 1024;

export type PictureRasterMime = 'image/png' | 'image/jpeg' | 'image/webp';
type PictureSource = { readonly resourceId?: string; readonly mimeType?: string };
type Shape = {
  readonly id: string;
  readonly name?: string;
  readonly type: string;
  readonly rotation?: number;
  readonly bounds: Readonly<{ x: number; y: number; width: number; height: number }>;
  readonly locks?: Readonly<{ noSelect?: boolean; noCrop?: boolean; noRot?: boolean; noMove?: boolean; noResize?: boolean }>;
  readonly pictureSources?: Readonly<{
    embedded?: PictureSource; vector?: PictureSource; link?: unknown; vectorLink?: unknown; original?: unknown;
  }>;
  readonly children?: readonly Shape[];
};
type Slide = { readonly id: string; readonly elements: readonly Shape[] };
type PictureSelection = { readonly slideId: unknown; readonly shapeIds: unknown };

export function resolvePptxPictureSelection(ast: { readonly presentation: { readonly slides: readonly Slide[] } },
  selector: PictureSelection, maximum = PPTX_PICTURE_BATCH_LIMIT) {
  const slide = ast.presentation.slides.find(item => item.id === selector.slideId);
  if (!slide) throw new Error('PPTX slide was not found: ' + String(selector.slideId));
  const ids = selector.shapeIds;
  if (!strings(ids) || !ids.length || ids.length > maximum
    || ids.some(id => typeof id !== 'string' || !id) || new Set(ids).size !== ids.length) {
    throw new TypeError(`Select between 1 and ${maximum} distinct pictures on one slide`);
  }
  return ids.map((id: string) => {
    const shape = findDrawing(slide.elements, id);
    if (shape?.type !== 'image') throw new Error('PPTX picture was not found: ' + id);
    return shape;
  });
}

export function pptxSelectedPictureSource(shape: Shape) {
  const source = shape.pictureSources?.vector ?? shape.pictureSources?.embedded;
  if (!source?.resourceId || !source.mimeType) {
    throw new Error('PPTX picture has no embedded source: ' + shape.id);
  }
  return { part: source.resourceId, mime: source.mimeType };
}

function findDrawing(shapes: readonly Shape[], id: string): Shape | undefined {
  for (const shape of shapes) {
    if (shape.id === id) return shape;
    const child = shape.children && findDrawing(shape.children, id);
    if (child) return child;
  }
  return undefined;
}
