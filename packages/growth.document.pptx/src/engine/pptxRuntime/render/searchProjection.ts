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
import { pptxSearchMatches } from '../ast/search.js';

export function searchPptxPresentation(presentation: Parameters<typeof pptxSearchMatches>[0], query: string, page?: number) {
  return [...pptxSearchMatches(presentation, query, page)];
}
