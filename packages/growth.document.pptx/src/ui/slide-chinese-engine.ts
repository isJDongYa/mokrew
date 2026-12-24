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
import { Converter } from 'opencc-js';
import { reviewCommand, reviewEdits, type ReviewBlock } from './slide-review-text.js';

const simplified = Converter({ from: 'tw', to: 'cn' });
const traditional = Converter({ from: 'cn', to: 'tw' });

export function slideChineseEdits(blocks:ReviewBlock[], range: { start: number; end: number } | undefined, toTraditional: boolean) {
  return blocks.flatMap(block => {
    const edits = reviewEdits(block.paragraphs, toTraditional ? traditional : simplified, range);
    return edits.length ? [reviewCommand(block,edits)] : [];
  });
}
