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
import type { PdfDocumentModel } from '../document/pdfDocumentModel.js';
import { pdfTransitionStyles } from '../document/pdfPresentationStructure.js';
import { pdfNameValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import { isPdfDict } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfDict, pdfName } from '@mokrew/document/pdf/syntax/pdfObjectValues';

type Fields = import('./pdfCatalogWriter.js').Entries;
export type PresentationEdit = {
  pageNumber: number;
  duration?: number | null;
  transition?: {
    style: 'Split'|'Blinds'|'Box'|'Wipe'|'Dissolve'|'Glitter'|'R'|'Fly'|'Push'|'Cover'|'Uncover'|'Fade';
    duration?: number;
    axis?: 'H'|'V';
    motion?: 'I'|'O';
    direction?: 0|90|180|270|315|'None';
    scale?: number;
    opaque?: boolean;
  } | null;
};
type PagePresentation = { duration?: number | null; transition?: Fields | null };

const directionOptions: Record<string, readonly (number | string)[]> = {
  Wipe: [0, 90, 180, 270], Glitter: [0, 270, 315], Fly: [0, 270, 'None'], Push: [0, 270], Cover: [0, 270], Uncover: [0, 270],
};

function positive(value: unknown, label: string, minimum = 0): number {
  if (typeof value !== 'number' || !Number.isFinite(value) || value < minimum) throw new RangeError(`Invalid PDF ${label}`);
  return value;
}

export function pdfPagePresentationValues(command: PresentationEdit): PagePresentation {
  const value: PagePresentation = {};
  if (command.duration !== undefined) value.duration = command.duration === null ? null : positive(command.duration, 'page duration');
  if (command.transition === null) value.transition = null;
  else if (command.transition !== undefined) {
    if (typeof command.transition !== 'object' || Array.isArray(command.transition)) throw new TypeError('PDF transition must be a dictionary');
    const { style, duration, axis, motion, direction, scale, opaque } = command.transition;
    if (typeof style !== 'string' || !pdfTransitionStyles.has(style)) throw new RangeError('Unsupported PDF transition style');
    value.transition = { S: pdfName(style) };
    if (duration !== undefined) value.transition.D = positive(duration, 'transition duration');
    if (axis !== undefined && (style === 'Blinds' || style === 'Split')) {
      if (axis !== 'H' && axis !== 'V') throw new RangeError('Invalid PDF transition axis');
      value.transition.Dm = pdfName(axis);
    }
    if (motion !== undefined && ['Split', 'Box', 'Fly'].includes(style)) {
      if (motion !== 'I' && motion !== 'O') throw new RangeError('Invalid PDF transition motion');
      value.transition.M = pdfName(motion);
    }
    if (direction !== undefined && directionOptions[style]) {
      if ((typeof direction !== 'number' && typeof direction !== 'string') || !directionOptions[style].includes(direction)) {
        throw new RangeError('Invalid PDF transition direction');
      }
      value.transition.Di = direction === 'None' ? pdfName(direction) : direction;
    }
    if (scale !== undefined && style === 'Fly') value.transition.SS = positive(scale, 'transition scale');
    if (opaque !== undefined && style === 'Fly') {
      if (typeof opaque !== 'boolean') throw new TypeError('PDF transition opacity flag must be a boolean');
      value.transition.B = opaque;
    }
  }
  if (!Object.keys(value).length) throw new Error('A PDF page presentation change is required');
  return value;
}

export function writePdfPagePresentation(entries: Fields, values: PagePresentation, model: PdfDocumentModel) {
  if (values.duration === null) delete entries.Dur;
  else if (values.duration !== undefined) entries.Dur = values.duration;
  if (values.transition === null) delete entries.Trans;
  else if (values.transition !== undefined) {
    const source = model.resolve(entries.Trans);
    const dictionary = isPdfDict(source) ? { ...source.entries } : {};
    for (const key of ['D', 'Dm', 'M', 'Di', 'SS', 'B']) delete dictionary[key];
    entries.Trans = pdfDict({ Type: pdfName('Trans'), ...dictionary, ...values.transition });
  }
}

export function pdfOpenViewZoom(command: {zoom:number}): number {
  const zoom = positive(command.zoom, 'opening zoom');
  if (zoom === 0) throw new RangeError('PDF opening zoom must be greater than zero');
  return zoom;
}

export function pdfOpenViewDestination(model: PdfDocumentModel, catalog: Fields, pageRef: import('@mokrew/document/pdf/syntax/pdfValues').PdfRefValue, zoom: number) {
  const destination = [pageRef, pdfName('XYZ'), null, null, zoom];
  const previous = model.resolve(catalog.OpenAction);
  if (!isPdfDict(previous)) return destination;
  if (pdfNameValue(model.resolve(previous.entries.S)) === 'GoTo') return pdfDict({ ...previous.entries, D: destination });
  return pdfDict({ Type: pdfName('Action'), S: pdfName('GoTo'), D: destination, Next: catalog.OpenAction ?? previous });
}
