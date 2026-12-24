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
import { posix } from 'node:path';

export const PPTX_HANDOUT_COUNTS = Object.freeze([1, 2, 3, 4, 6, 9]);
// PML CT_PrintProperties stores the count in prnWhat. Its extLst is the
// extension point for the paper grid direction, independent of slide order.
export const PPTX_HANDOUT_EXTENSION = 'urn:mokrew:pptx:handout-order:1';
export const PPTX_PRINT_PROPERTIES_NODE = 'pptx:presentation:print-properties';
export const PPTX_PRINT_ATTRIBUTES = Object.freeze({
  printWhat: 'prnWhat',
  colorMode: 'clrMode',
  frameSlides: 'frameSlides',
  printHiddenSlides: 'hiddenSlides',
  scaleToFitPaper: 'scaleToFitPaper',
});
export type PptxPrintProperties = Readonly<{
  printWhat: string;
  handoutOrder?: 'row' | 'column';
  colorMode: string;
  frameSlides: boolean;
  printHiddenSlides: boolean;
  scaleToFitPaper: boolean;
}>;
export const DEFAULT_PPTX_PRINT_PROPERTIES: PptxPrintProperties = Object.freeze({
  printWhat: 'slides',
  colorMode: 'clr',
  frameSlides: false,
  printHiddenSlides: false,
  scaleToFitPaper: false,
});

export function pptxHandoutPrintLayout(properties: PptxPrintProperties | undefined, partPath?: string) {
  const count = Number(properties?.printWhat.match(/^handouts([1-9])$/u)?.[1]);
  return Object.freeze({
    ...(PPTX_HANDOUT_COUNTS.includes(count) ? { count, ...(partPath ? { partPath } : {}) } : { count: 6 }),
    ...(properties?.handoutOrder ? { order: properties.handoutOrder } : {}),
  });
}

export function allocatePptxPresentationPropertiesPath(presentationPart: string, paths: Iterable<string, void, void>): string {
  const occupied = new Set(Array.from(paths, path => path.toLowerCase()));
  const directory = posix.dirname(presentationPart);
  for (let index = 0; ; index += 1) {
    const name = 'presProps' + (index || '') + '.xml';
    const part = posix.join(directory, name);
    const relationships = posix.join(directory, '_rels', name + '.rels');
    if (!occupied.has(part.toLowerCase()) && !occupied.has(relationships.toLowerCase())) return part;
  }
}
