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
import { sumNumbers } from '../ast/accumulator.js';

type NumericResult = number | '#DIV/0!' | '#NUM!' | '#N/A';
type Pair = readonly [number, number];

export const distributionStatistics = new Set(['AVEDEV', 'KURT', 'MODE', 'MODE.SNGL', 'SKEW', 'SKEW.P']);
export const regressionStatistics = new Set(['CORREL', 'COVAR', 'COVARIANCE.P', 'COVARIANCE.S', 'FORECAST',
  'FORECAST.LINEAR', 'INTERCEPT', 'PEARSON', 'RSQ', 'SLOPE', 'STEYX']);

function scaleOf(values: readonly number[]): number {
  return values.reduce((scale, value) => Math.max(scale, Math.abs(value)), 0) || 1;
}

// Work in units of the spread instead of the absolute offset. This keeps
// consecutive, large input values distinct even if their mean rounds to one
// of them, and avoids squaring an unscaled value for a standard deviation.
export function centeredSample(values: readonly number[]) {
  const first = itemAt(values, 0);
  const origin = values.every(x => Number.isFinite(x - first)) ? first : 0;
  const scale = values.reduce((m,x) => Math.max(m,Math.abs(x-origin)),0) || 1;
  const mean = values.reduce((s,x) => s+(x-origin)/scale,0)/values.length;
  const centered = (x:number) => (x-origin)/scale-mean;
  const squared = values.reduce((s,x) => s+centered(x)**2,0);
  return {origin,scale,mean,centered,squared};
}

export function varianceStatistic(values:readonly number[], population:boolean, deviation:boolean): NumericResult {
  const count = values.length - (population ? 0 : 1);
  if (count < 1) return '#DIV/0!';
  const {scale,squared} = centeredSample(values);
  const variance = squared/count;
  return deviation ? Math.sqrt(variance)*scale : variance*scale*scale;
}

export function trimmedMean(values: number[], percent: number): NumericResult {
  if (percent < 0 || percent >= 1) return '#NUM!';
  if (!values.length) return '#DIV/0!';
  const skip = Math.floor(values.length * percent / 2);
  values.sort((left, right) => left - right);
  const sample = values.slice(skip, values.length - skip);
  const scale = scaleOf(sample);
  return sample.reduce((sum, value) => sum + value / scale, 0) / sample.length * scale;
}

export function distributionStatistic(name: string, values: readonly number[]): NumericResult {
  const count = values.length;
  if (name === 'MODE' || name === 'MODE.SNGL') {
    const frequencies = new Map<number, number>();
    for (const value of values) frequencies.set(value, (frequencies.get(value) ?? 0) + 1);
    let most = 1;
    let mode: NumericResult = '#N/A';
    for (const [value, frequency] of frequencies) if (frequency > most) {
      most = frequency;
      mode = value;
    }
    return mode;
  }
  const minimum = name === 'KURT' ? 4 : name.startsWith('SKEW') ? 3 : 1;
  if (count < minimum) return '#DIV/0!';
  // Subtract a nearby origin *before* scaling. Dividing a tightly clustered
  // series by a large common offset first destroys its low-order differences.
  const origin=values.every(value=>Number.isFinite(value-itemAt(values, 0))) ? itemAt(values, 0) : 0;
  const scale=values.reduce((m,value)=>Math.max(m,Math.abs(value-origin)),0)||1;
  const mean=values.reduce((sum,value)=>sum+(value-origin)/scale,0)/count;
  const delta=(value:number)=>(value-origin)/scale-mean;
  if (name === 'AVEDEV') return values.reduce((sum, value) => sum + Math.abs(delta(value)), 0) / count * scale;
  if (values.every(value => value === values[0])) return '#DIV/0!';
  const population = name === 'SKEW.P';
  const deviation = Math.sqrt(values.reduce((sum, value) => sum + delta(value) ** 2, 0) / (population ? count : count - 1));
  if (!deviation) return '#DIV/0!';
  if (name === 'KURT') {
    const fourth = values.reduce((sum, value) => sum + (delta(value) / deviation) ** 4, 0);
    return count * (count + 1) * fourth / ((count - 1) * (count - 2) * (count - 3))
      - 3 * (count - 1) ** 2 / ((count - 2) * (count - 3));
  }
  const third = values.reduce((sum, value) => sum + (delta(value) / deviation) ** 3, 0);
  return population ? third / count : count * third / ((count - 1) * (count - 2));
}

export function regressionStatistic(name: string, pairs: readonly Pair[], forecast?: number): NumericResult {
  if (!pairs.length) return name === 'PEARSON' || name.startsWith('FORECAST') ? '#N/A' : '#DIV/0!';
  if (name === 'COVAR' || name === 'COVARIANCE.P' || name === 'COVARIANCE.S') {
    const count = pairs.length - Number(name === 'COVARIANCE.S');
    if (!count) return '#DIV/0!';
    const a = centeredSample(pairs.map(pair=>pair[0]));
    const b = centeredSample(pairs.map(pair=>pair[1]));
    const covariance = pairs.reduce((sum,[y,x])=>sum+a.centered(y)*b.centered(x),0)/count;
    return covariance*Math.max(a.scale,b.scale)*Math.min(a.scale,b.scale);
  }
  const x = centeredSample(pairs.map(pair => pair[1]));
  const y = centeredSample(pairs.map(pair => pair[0]));
  if (!x.squared) return '#DIV/0!';
  const covariance = pairs.reduce((sum, [v, u]) => sum + x.centered(u) * y.centered(v), 0);
  if (name === 'CORREL' || name === 'PEARSON' || name === 'RSQ') {
    if (!y.squared) return '#DIV/0!';
    const coefficient = Math.max(-1, Math.min(1, covariance / (Math.sqrt(x.squared) * Math.sqrt(y.squared))));
    return name === 'RSQ' ? coefficient * coefficient : coefficient;
  }
  const slope = covariance / x.squared;
  if (name === 'SLOPE') return slope * y.scale / x.scale;
  if (name === 'STEYX') {
    if (pairs.length < 3) return '#DIV/0!';
    const residual = pairs.reduce((sum, [v, u]) => sum + (y.centered(v) - slope * x.centered(u)) ** 2, 0);
    return Math.sqrt(residual / (pairs.length - 2)) * y.scale;
  }
  // Keep the large constant and the small regression residual separate. If
  // both axes are offset, an early addition would round away the intercept.
  const offset = (forecast ?? 0) - x.origin;
  const position = Number.isFinite(offset) ? offset / x.scale : (forecast ?? 0) / x.scale - x.origin / x.scale;
  return sumNumbers([y.origin, y.mean * y.scale, slope * position * y.scale, -slope * x.mean * y.scale]);
}
