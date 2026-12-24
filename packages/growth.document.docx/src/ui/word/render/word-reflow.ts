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
import { startDocxReflow, type DocxPaginationCache, type LineGrid } from '@mokrew/docx-shared/reflow';
import type { WordTableGeometry } from './word-table-pagination.js';
import type { captureWordInlineStyles } from './word-tabs.js';

type Fields = Record<string,unknown>;
type Metrics = { lineGrid?:LineGrid; equationOverflow?:{available:number;required:number}; narrow?:{available:number;required:number}; height:number; before:number; after:number; rows:number[]; inlineStyles:ReturnType<typeof captureWordInlineStyles>;
  rowStyles:ReturnType<typeof captureWordInlineStyles>[]; tableStart?:number; tableGeometry?:WordTableGeometry };
export type WordReflowCache = DocxPaginationCache<Metrics>;

export function startWordReflow(owner:WordReflowCache, word:Fields, view:Fields) {
  return startDocxReflow(owner, word, view);
}
export type WordReflowPass=ReturnType<typeof startWordReflow>;
