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
import { capturePptxTransitionMarkup, projectPptxTransitionMarkup } from '../ast/transitionMarkup.js';
import { sourcePptxSlideMarkup } from './markup.js';

export function parsePptxSlideTransition(slide: Parameters<typeof sourcePptxSlideMarkup>[0],
  partPath: string, relationships: Parameters<typeof capturePptxTransitionMarkup>[2], addResource: (part: string) => string) {
  const transitionMarkup = capturePptxTransitionMarkup(sourcePptxSlideMarkup(slide), partPath, relationships);
  return {
    transitionMarkup,
    ...(transitionMarkup.containers.length ? projectPptxTransitionMarkup(transitionMarkup, addResource) : {}),
  };
}
