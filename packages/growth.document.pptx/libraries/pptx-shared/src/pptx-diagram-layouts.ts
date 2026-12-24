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
// Composite layouts use identical normalized boxes for the picker, DrawingML
// layout constraints, and the editable drawing cache. Process and hierarchy
// have their own structural editors and are intentionally separate.
export const pptxDiagramComposites = {
  list: { title: 'Basic list', min: 2, max: 12 },
  cycle: { title: 'Basic cycle', min: 3, max: 8 },
  relationship: { title: 'Mutual relationship', min: 2, max: 2 },
  matrix: { title: 'Basic matrix', min: 4, max: 4 },
  pyramid: { title: 'Stepped pyramid', min: 2, max: 6 },
} as const;

export type PptxDiagramComposite = keyof typeof pptxDiagramComposites;

export function isPptxDiagramComposite(value: unknown): value is PptxDiagramComposite {
  return typeof value === 'string' && Object.hasOwn(pptxDiagramComposites, value);
}

export function pptxDiagramLayoutId(kind: PptxDiagramComposite) {
  return 'urn:mokrew:drawingml:layout/' + kind + '/1';
}

function box(preset: string, x: number, y: number, width: number, height: number) {
  return { preset, x, y, width, height };
}

export function pptxDiagramComposite(kind: PptxDiagramComposite, count: number) {
  if (!isPptxDiagramComposite(kind)) throw new TypeError('Unknown PPTX composite diagram layout');
  const { min, max, title } = pptxDiagramComposites[kind];
  if (!Number.isSafeInteger(count) || count < min || count > max) {
    throw new RangeError(title + ' requires ' + (min === max ? min : min + ' to ' + max) + ' nodes');
  }
  const backdrop = kind === 'cycle' ? box('circularArrow', .08, 0, .84, 1)
    : kind === 'relationship' ? box('leftRightArrow', .348, .31, .304, .38) : undefined;
  const cards = Array.from({ length: count }, (_, index) => {
    if (kind === 'cycle') {
      const angle = index * Math.PI * 2 / count;
      const w = count > 5 ? .22 : .28, h = count > 5 ? .215 : .27;
      return box('ellipse', .5 + (.5 - w / 2) * Math.sin(angle) - w / 2,
        .5 - (.5 - h / 2) * Math.cos(angle) - h / 2, w, h);
    }
    if (kind === 'relationship') return box('roundRect', index ? .66 : 0, .26, .34, .48);
    if (kind === 'pyramid') {
      const width = .34 + .66 * index / (count - 1);
      return box('trapezoid', (1 - width) / 2, (index + .035) / count, width, .93 / count);
    }
    const columns = kind === 'matrix' || count > 6 ? 2 : 1;
    const rows = Math.ceil(count / columns);
    const width = columns === 1 ? .78 : .47;
    return box(kind === 'matrix' ? 'rect' : 'roundRect', (index % columns + .5) / columns - width / 2,
      (Math.floor(index / columns) + .055) / rows, width, .89 / rows);
  });
  return { cards, backdrop, title, id: pptxDiagramLayoutId(kind) };
}
