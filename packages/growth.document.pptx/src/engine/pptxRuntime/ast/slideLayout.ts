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
import type { DesignPart } from '../presentation/presentationModel.js';
import type { PresentationDrawing, PresentationSlide } from '../presentationTypes.js';
import { isDeepStrictEqual } from 'node:util';
import { resolvePptxSlidePlaceholders } from '../presentation/presentationModel.js';

const projectedFields = new Set(['children', 'meta', 'placeholderSources']);
const transformFields = ['bounds', 'rotation', 'flipHorizontal', 'flipVertical', 'transformExplicit'] as const;

function drawingKey(drawing: PresentationDrawing, key: string): key is keyof PresentationDrawing {
  return Object.hasOwn(drawing, key);
}

/** Recover committed authored values while ignoring the previous layout's unchanged projection. */
export function pptxAuthoredElementsForLayout(slide: PresentationSlide, layout: DesignPart | undefined, master: DesignPart | undefined, dirtyFields: Readonly<Record<string, readonly string[]>>) {
  const previousDirect = slide.directElements ?? slide.elements;
  const previousEffective = resolvePptxSlidePlaceholders(previousDirect, layout?.elements ?? [], master?.elements ?? []);
  return authoredElements(slide.elements, previousDirect, previousEffective, slide.id, dirtyFields);
}

function authoredElements(current: readonly PresentationDrawing[], direct: readonly PresentationDrawing[], effective: readonly PresentationDrawing[], slideId: string, dirtyFields: Readonly<Record<string, readonly string[]>>): readonly PresentationDrawing[] {
  const directById = new Map(direct.map(shape => [shape.id, shape]));
  const previousById = new Map(effective.map(shape => [shape.id, shape]));
  return Object.freeze(current.map(shape => {
    const own = directById.get(shape.id);
    const previous = previousById.get(shape.id);
    const next = own && previous && shape.placeholder ? { ...own } : { ...shape };
    const assign = <K extends keyof PresentationDrawing>(key: K) => { next[key] = shape[key]; };
    if (own && previous && shape.placeholder) {
      for (const key of new Set([...Object.keys(previous), ...Object.keys(shape)])) {
        if (projectedFields.has(key) || (!drawingKey(shape, key) && !drawingKey(previous, key)) || isDeepStrictEqual(shape[key], previous[key])) continue;
        if (Object.hasOwn(shape, key)) assign(key);
        else delete next[key];
      }
      if (dirtyFields[`pptx:shape:${slideId}:${shape.id}`]?.includes('transform')) {
        for (const key of transformFields) assign(key);
      }
    }
    delete next.placeholderSources;
    if (shape.children) next.children = authoredElements(shape.children, own?.children ?? [], previous?.children ?? [], slideId, dirtyFields);
    if (shape.meta) next.meta = shape.meta;
    else delete next.meta;
    return Object.freeze(next);
  }));
}
