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
import { chartFilterCase } from '../../pptx-chart-filter-cases.mjs';
import { applyWithHistory } from './native-edits.mjs';

export const page = doc => doc.ast().presentation.slides[0];
export const chart = doc => page(doc).elements.find(element=>element.id==='9001');
export const target = doc => ({slideId:page(doc).id,shapeId:'9001'});

export function createPlot(doc, kind) {
  applyWithHistory(doc, {
    kind:'presentation.addChart', ...target(doc), ...chartFilterCase(kind),
    bounds:{x:400000,y:700000,width:5400000,height:2800000},
  });
}
