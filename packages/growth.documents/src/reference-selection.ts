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
import type { OfficeAnchor } from '@mokrew/contracts/references';
import { object, type Fields } from '@mokrew/contracts/field-values';

type Project = (request: Fields) => Promise<unknown>;

export async function readOfficeSelection(project: Project, anchor: OfficeAnchor, materialize: boolean): Promise<string | undefined> {
  const request = anchor.format === 'xlsx'
    ? { view: 'selection-reference', sheet: anchor.sheet, ranges: anchor.ranges, materialize }
    : { view: anchor.format === 'docx' ? 'word-reference-selection' : 'selection-reference', anchor, materialize };
  const result = object(await project(request));
  if (typeof result.text !== 'string') {
    if (anchor.format === 'xlsx' && (!materialize || result.truncated === true)) return;
    throw new Error('文档选区已失效，请重新选择');
  }
  if (materialize && result.text.trim()) return result.text.slice(0, 100_000);
  return undefined;
}
