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
import type { PptxChartAppearance } from '../ast/chartAppearance.js';

// A series dLbls can be read as a complete set of switches. Supply the
// plot values only where an edit creates or changes the label settings.
// Existing series values and individual point exceptions keep precedence.
export function labelDefaults(plot: PptxChartAppearance['labels']) {
  return Object.freeze({
    showLegend: plot?.showLegend ?? false,
    showPercent: plot?.showPercent ?? false,
    showBubble: plot?.showBubble ?? false,
  });
}
