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
import { type PdfDictValue } from '@mokrew/document/pdf/syntax/pdfValues';
import { pdfActiveMember } from './pdfFieldUse.js';
import { pdfDictValue, pdfIntegerValue, pdfNameValue, pdfNumericValue } from '@mokrew/document/pdf/syntax/pdfValueAccessors';
import type { PdfDocumentModel } from './pdfDocumentModel.js';

export const pdfTransitionStyles = new Set(['Split', 'Blinds', 'Box', 'Wipe', 'Dissolve', 'Glitter', 'R', 'Fly', 'Push', 'Cover', 'Uncover', 'Fade']);

export function extractTransition(document: PdfDocumentModel, transition: PdfDictValue) {
  const raw = (key: string) => pdfDictValue(document.objects, transition, key);
  const get = (key: string) => pdfActiveMember('transition',key,raw);
  const style = pdfNameValue(get('S')) ?? 'R';
  const duration = pdfNumericValue(get('D'));
  const direction = pdfIntegerValue(get('Di')) ?? pdfNameValue(get('Di')) ?? 0;
  const scale = pdfNumericValue(get('SS'));
  return { style, duration: duration !== null && duration >= 0 ? duration : 1,
    axis: pdfNameValue(get('Dm')) === 'V' ? 'V' : 'H', motion: pdfNameValue(get('M')) === 'O' ? 'O' : 'I',
    direction, scale: scale !== null && scale >= 0 ? scale : 1, opaque: get('B') === true };
}
