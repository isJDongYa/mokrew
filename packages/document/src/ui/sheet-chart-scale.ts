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
// The same transformation drives tick labels, plotted values and pointer hits.
export function sheetChartScale(axis: Record<string, unknown> | undefined, values: number[],
  low: number, high: number, autoMin: number, autoMax: number) {
  if (!axis) return;
  const base = typeof axis.logarithmicBase === 'number' && axis.logarithmicBase >= 2 && axis.logarithmicBase <= 1000
    ? axis.logarithmicBase : undefined;
  const bound = (n: unknown) => typeof n === 'number' && Number.isFinite(n) && (!base || n > 0) ? n : undefined;
  const min = bound(axis.minimum), max = bound(axis.maximum);
  const reversed = axis.reversed === true;
  if (!base && min === undefined && max === undefined && !reversed) return;
  const denominator = Math.log(base ?? Math.E);
  const logarithm = (value: number) => Math.log(value) / denominator;
  if (base) {
    let smallest = Infinity, largest = 0;
    for (const value of values) if (value > 0 && Number.isFinite(value)) {
      smallest = Math.min(smallest, value);
      largest = Math.max(largest, value);
    }
    autoMin = largest ? base ** Math.floor(logarithm(smallest) + 1e-12) || smallest : 1;
    autoMax = largest ? Math.min(Number.MAX_VALUE, base ** Math.ceil(logarithm(largest) - 1e-12)) : base;
  }
  let minimum = min ?? autoMin, maximum = max ?? autoMax;
  if (maximum <= minimum) {
    if (max !== undefined && min === undefined) minimum = base ? maximum / base : maximum - 1;
    else maximum = base ? minimum * base : minimum + 1;
  }
  if (!Number.isFinite(maximum) || maximum <= minimum || (base && minimum <= 0)) return;
  const start = base ? logarithm(minimum) : minimum;
  const span = (base ? logarithm(maximum) : maximum) - start;
  if (!(span > 0)) return;
  function number(value: number) {
    const projected = base ? logarithm(value > 0 ? value : minimum) : value;
    const ratio = (projected - start) / span;
    return low + (reversed ? 1 - ratio : ratio) * (high - low);
  }
  return {minimum, maximum, reversed, number, logarithmicBase: base,
    baseline: Math.max(minimum, Math.min(maximum, 0)),
    tick: (portion: number) => base ? base ** (start + span * portion) : start + span * portion};
}
