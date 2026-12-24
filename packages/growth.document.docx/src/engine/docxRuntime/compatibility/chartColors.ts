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
type Plot = {
  type:string;
  varyColors?:boolean;
  series:readonly unknown[];
  filteredSeries?:readonly unknown[];
};

// An explicit varyColors switch is applied to a single unambiguous series.
// In combination charts and filtered groups keep the series palette.
export function varyChartPoints(plots:readonly Plot[]) {
  const [plot] = plots;
  return plots.length===1 && !!plot && plot.series.length===1 && !plot.filteredSeries?.length
    && plot.varyColors===true && ['bar','line','pie'].includes(plot.type);
}
