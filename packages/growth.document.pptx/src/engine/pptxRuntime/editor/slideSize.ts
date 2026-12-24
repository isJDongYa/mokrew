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
import type { PptxPaperSize } from '../ast/auxiliaryPaper.js';

type Drawing = import('../presentationTypes.js').PresentationDrawing;
type Plane = Readonly<{ partPath: string; elements: readonly Drawing[]; effectiveElements?: readonly Drawing[];
  directElements?: readonly Drawing[]; inheritedElements?: readonly Drawing[] }>;
type Deck = import('../presentationTypes.js').PresentationSnapshot['presentation'];

// Change outer frames once. Group child coordinates, native font sizes, notes
// paper and intrinsic artwork remain in their own original coordinate systems.
export function resizePptxFrames(deck: Deck, next: PptxPaperSize, mode: 'fit' | 'cover') {
  const old = deck.slideSize;
  const ratio = (mode === 'fit' ? Math.min : Math.max)(next.width / old.width, next.height / old.height);
  if (!Number.isFinite(ratio) || ratio <= 0) throw new RangeError('Invalid PPTX slide scale');
  const dx = (next.width - old.width * ratio) / 2, dy = (next.height - old.height * ratio) / 2;
  const mapped = new WeakMap<Drawing, Drawing>();
  const parts: string[] = [];
  function scale(shape: Drawing) {
    if (!shape.bounds || !shape.transformExplicit && !shape.bounds.width && !shape.bounds.height) return shape;
    const prior = mapped.get(shape);
    if (prior) return prior;
    const b = shape.bounds;
    const bounds = Object.freeze({ x: Math.round(b.x * ratio + dx), y: Math.round(b.y * ratio + dy),
      width: b.width === 0 ? 0 : Math.max(1, Math.round(b.width * ratio)),
      height: b.height === 0 ? 0 : Math.max(1, Math.round(b.height * ratio)) });
    if (Object.values(bounds).some(n => !Number.isSafeInteger(n) || Math.abs(n) > 27_273_042_316_900)) {
      throw new RangeError('PPTX slide resize exceeds coordinate range for ' + shape.id);
    }
    const moved = bounds.x !== b.x || bounds.y !== b.y;
    const resized = bounds.width !== b.width || bounds.height !== b.height;
    if (!moved && !resized) return shape;
    if (moved && shape.locks?.noMove || resized && shape.locks?.noResize) {
      throw new Error('PPTX locked drawing prevents slide resize: ' + shape.id);
    }
    const result = Object.freeze({ ...shape, bounds });
    mapped.set(shape, result);
    return result;
  }
  const plane = <T extends Plane>(source: T) => {
    const elements = Object.freeze(source.elements.map(scale));
    if (elements.some((el,i) => el !== source.elements[i] && el.transformExplicit)) parts.push(source.partPath);
    return Object.freeze({ ...source, elements,
      ...(source.directElements ? { directElements: Object.freeze(source.directElements.map(scale)) } : {}),
      ...(source.inheritedElements ? { inheritedElements: Object.freeze(source.inheritedElements.map(scale)) } : {}),
      ...(source.effectiveElements ? { effectiveElements: Object.freeze(source.effectiveElements.map(scale)) } : {}) });
  };
  const masters = Object.freeze(deck.masters.map(plane)), layouts = Object.freeze(deck.layouts.map(plane));
  const slides = Object.freeze(deck.slides.map(plane));
  return { projection: { masters, layouts, slides }, parts: Object.freeze(parts), ratio, dx, dy };
}
