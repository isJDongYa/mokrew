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
import { itemAt } from '@mokrew/contracts/field-values';
export const rankFunctions = new Set(['RANK', 'RANK.EQ', 'RANK.AVG']);
export const percentileRankFunctions = new Set(['PERCENTRANK', 'PERCENTRANK.INC', 'PERCENTRANK.EXC']);
export const orderStatisticFunctions = new Set([
  'LARGE', 'SMALL', 'PERCENTILE', 'PERCENTILE.INC', 'PERCENTILE.EXC', 'QUARTILE', 'QUARTILE.INC', 'QUARTILE.EXC',
  ...rankFunctions, ...percentileRankFunctions,
]);

export function xlsxOrderStatistic(name: string, values: number[], value: number, option?: number): number | '#NUM!' | '#N/A' {
  if (rankFunctions.has(name)) {
    let ahead = 0;
    let equal = 0;
    for (const item of values) {
      if (item === value) equal++;
      else if (option ? item < value : item > value) ahead++;
    }
    return equal ? 1 + ahead + (name === 'RANK.AVG' ? (equal - 1) / 2 : 0) : '#N/A';
  }
  if (!values.length) return '#NUM!';
  values.sort((a, b) => a - b);
  const count = values.length;
  if (name === 'LARGE' || name === 'SMALL') {
    const rank = Math.trunc(value);
    return rank < 1 || rank > count ? '#NUM!' : itemAt(values, name === 'LARGE' ? count - rank : rank - 1);
  }
  const exclusive = name.endsWith('.EXC');
  if (percentileRankFunctions.has(name)) {
    const digits = Math.trunc(option ?? 3);
    if (digits < 1) return '#NUM!';
    const index = values.findIndex(item => item >= value);
    if (index < 0 || index === 0 && value < itemAt(values, 0)) return '#N/A';
    const upper = itemAt(values, index);
    let position = index;
    if (upper !== value) {
      const lower = itemAt(values, index - 1);
      const span = upper - lower;
      position = index - 1 + (Number.isFinite(span) ? (value - lower) / span : (value / 2 - lower / 2) / (upper / 2 - lower / 2));
    }
    const fraction = exclusive ? (position + 1) / (count + 1) : count === 1 ? 0 : position / (count - 1);
    if (digits >= 15) return fraction;
    const scale = 10 ** digits;
    const scaled = fraction * scale;
    return Math.trunc(scaled + Number.EPSILON * scaled) / scale;
  }
  const percentile = name.startsWith('QUARTILE') ? Math.trunc(value) / 4 : value;
  if (percentile < 0 || percentile > 1) return '#NUM!';
  const position = exclusive ? percentile * (count + 1) - 1 : percentile * (count - 1);
  if (position < 0 || position > count - 1) return '#NUM!';
  const lower = Math.floor(position);
  const fraction = position - lower;
  return fraction === 0 ? itemAt(values, lower) : itemAt(values, lower) * (1 - fraction) + itemAt(values, lower + 1) * fraction;
}
