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
import { writePptxModernCommentChange } from '../presentation/modernComments.js';

export function writePptxModernComments(entries: Map<string, Uint8Array>, ast: {
  readonly modernCommentEdits?: readonly Parameters<typeof writePptxModernCommentChange>[1][];
}) {
  for (const change of ast.modernCommentEdits ?? []) writePptxModernCommentChange(entries, change);
}
