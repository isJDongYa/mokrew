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
import { isObject } from '@mokrew/contracts/field-values';
import { isList } from '../spreadsheet/array.js';
// A format operation selects exactly one input. A null patch clears formatting.
export function checkRangeStyleInput(edit: Record<string, unknown>, fail: (field: string) => never): void {
  const { source, style } = edit;
  if (source === undefined) {
    if (style !== null && (!style || typeof style !== 'object' || isList(style))) fail('style');
    return;
  }
  if (style !== undefined) fail('style');
  if (!isObject(source)) return fail('source');

  for (const name of ['cell', 'sheetId', 'range']) {
    const value = source[name];
    if ((name === 'cell' || value !== undefined) && (typeof value !== 'string' || !value)) fail('source.' + name);
  }
}
