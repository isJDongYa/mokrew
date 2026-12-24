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
import { basicCases } from '../../pptx-handoff-basic.mjs';
import { nativeHandoffFixtures } from '../../pptx-handoff-fixtures.mjs';
import { gridCases } from '../../pptx-handoff-grid.mjs';
import { mediaCases } from '../../pptx-handoff-media.mjs';
import { designCases, pageCases } from '../../pptx-handoff-pages.mjs';
import { referenceCases } from '../../pptx-handoff-references.mjs';
import { shapeCases } from '../../pptx-handoff-shapes.mjs';
import { smartCases } from '../../pptx-handoff-smart.mjs';
import { textCases } from '../../pptx-handoff-text.mjs';

export const slideSamples = Object.freeze({
  ...nativeHandoffFixtures, ...basicCases, ...gridCases, ...mediaCases, ...designCases,
  ...pageCases, ...referenceCases, ...shapeCases, ...smartCases, ...textCases,
});

export function changeChartPoint(deck, target) {
  const slide = deck.slides.find(item => item.id === target.slideId);
  const chart = slide.elements.find(item => item.id === target.shapeId);
  const series = chart.series.map(({index, values}) => ({
    index, values:index ? values : values.map((value, i) => i === 1 ? 71 : value),
  }));
  return {kind:'presentation.setChartData', ...target, series};
}
