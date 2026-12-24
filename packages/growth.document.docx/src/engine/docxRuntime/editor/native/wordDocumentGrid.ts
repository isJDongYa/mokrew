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
import { object, isObject } from '@mokrew/contracts/field-values';
const gridTypes = new Set(['default', 'lines', 'linesAndChars', 'snapToChars']);

function manuscriptSettings(value: unknown, type: string) {
  if (value === undefined) return undefined;
  const {rows, columns, color, previousOrientation, previousDirection} =
    object(value);
  if (type !== 'linesAndChars'
    || typeof rows !== 'number' || !Number.isInteger(rows) || rows < 1 || rows > 100
    || typeof columns !== 'number' || !Number.isInteger(columns) || columns < 1 || columns > 100
    || typeof color !== 'string' || !/^[0-9a-f]{6}$/iu.test(color)
    || previousOrientation !== 'portrait' && previousOrientation !== 'landscape'
    || typeof previousDirection !== 'string' || !['lrTb','tbRl','tbRlV','btLr','tbLrV','lrTbV'].includes(previousDirection)) {
    throw new TypeError('Invalid DOCX manuscript grid');
  }
  return { rows, columns, color, previousOrientation, previousDirection };
}

export function normalizeWordDocumentGrid(value: unknown) {
  if (!isObject(value)) throw new TypeError('DOCX document grid settings must be an object');
  const { type, linePitch, characterSpace } = value;
  if (typeof type !== 'string' || !gridTypes.has(type)) throw new TypeError('Invalid DOCX document grid type');
  const twips = typeof linePitch === 'number' ? Math.round(linePitch * 20) : 0;
  if (linePitch !== undefined && (!Number.isSafeInteger(twips) || twips <= 0 || twips > 2_147_483_647)) {
    throw new TypeError('DOCX document grid line pitch must fit a positive 32-bit twip value');
  }
  if (characterSpace !== undefined && (typeof characterSpace !== 'number' || !Number.isSafeInteger(characterSpace)
    || characterSpace < -2_147_483_648 || characterSpace > 2_147_483_647)) {
    throw new TypeError('DOCX document grid character space must fit a 32-bit integer');
  }
  const manuscript = manuscriptSettings(value.manuscript, type);
  return { type, ...(manuscript ? { manuscript } : {}), ...(linePitch === undefined ? {} : { linePitch: twips / 20 }),
    ...(typeof characterSpace === 'number' ? { characterSpace } : {}) };
}
