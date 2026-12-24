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
import { centeredSample } from './formulaStatistics.js';
import { gammaTails, gaussianTails } from './distributionMath.js';
import { fTails, tTails } from './formulaProbability.js';

type TestResult = number | '#DIV/0!' | '#NUM!' | '#N/A';

function absoluteScale(left: readonly number[], right: readonly number[]): number {
    const maximum = (scale: number, value: number) => Math.max(scale, Math.abs(value));
    return right.reduce(maximum, left.reduce(maximum, 0)) || 1;
}

function sampleMoments(values: readonly number[], scale = 1) {
    let mean = 0;
    let squared = 0;
    let count = 0;
    for (const value of values) {
        const scaled = value / scale;
        const change = scaled - mean;
        mean += change / ++count;
        squared += change * (scaled - mean);
    }
    return { mean, variance: squared / (count - 1), count };
}

export function chiSquareTest(pairs: readonly (readonly [actual: number, expected: number])[], rows: number, columns: number): TestResult {
    const degrees = rows > 1 && columns > 1 ? (rows - 1) * (columns - 1) : rows + columns - 2;
    if (!degrees || !pairs.length) return '#N/A';
    let statistic = 0;
    for (const [actual, expected] of pairs) {
        if (expected === 0) return '#DIV/0!';
        if (expected < 0) return '#NUM!';
        statistic += ((actual - expected) / Math.sqrt(expected)) ** 2;
    }
    return gammaTails(statistic / 2, degrees / 2)[1];
}

export function fTest(first: readonly number[], second: readonly number[]): TestResult {
    if (first.length < 2 || second.length < 2) return '#DIV/0!';
    const a = centeredSample(first), b = centeredSample(second);
    if (!a.squared || !b.squared) return '#DIV/0!';
    const df1 = first.length-1, df2 = second.length-1;
    const ratio = a.scale/b.scale;
    const [below, above] = fTails((a.squared/df1)/(b.squared/df2)*ratio*ratio,df1,df2);
    return 2 * Math.min(below, above);
}

export function tTest(first: readonly number[], second: readonly number[], tails: number, kind: number): TestResult {
    if (first.length < 2 || second.length < 2) return '#DIV/0!';
    if (kind === 1) {
        const scale = first.some((x,i)=>!Number.isFinite(x-itemAt(second, i))) ? 2 : 1;
        const differences = first.map((value, index) => value / scale - itemAt(second, index) / scale);
        const { mean, variance, count } = sampleMoments(differences,absoluteScale(differences,[]));
        if (!variance) return '#DIV/0!';
        return tails * tTails(Math.abs(mean) / (Math.sqrt(variance) / Math.sqrt(count)), count - 1)[1];
    }
    const origin = itemAt(first, 0);
    if (first.every(x=>Number.isFinite(x-origin)) && second.every(x=>Number.isFinite(x-origin))) {
        first = first.map(x=>x-origin);
        second = second.map(x=>x-origin);
    }
    const scale = absoluteScale(first, second);
    const a = sampleMoments(first, scale);
    const b = sampleMoments(second, scale);
    const df = a.count + b.count - 2;
    const firstErrorVariance = a.variance / a.count;
    const secondErrorVariance = b.variance / b.count;
    const combined = firstErrorVariance + secondErrorVariance;
    if (!combined) return '#DIV/0!';
    if (kind === 2) {
        const pooled = (a.variance * (a.count - 1) + b.variance * (b.count - 1)) / df;
        return tails * tTails(Math.abs(a.mean - b.mean) / Math.sqrt(pooled * (1 / a.count + 1 / b.count)), df)[1];
    }
    const effectiveDf = 1 / ((firstErrorVariance / combined) ** 2 / (a.count - 1)
        + (secondErrorVariance / combined) ** 2 / (b.count - 1));
    return tails * tTails(Math.abs(a.mean - b.mean) / Math.sqrt(combined), effectiveDf)[1];
}

export function zTest(values: readonly number[], assumed: number, knownDeviation?: number): TestResult {
    if (!values.length) return '#N/A';
    if (knownDeviation !== undefined && knownDeviation <= 0) return '#NUM!';
    if (knownDeviation === undefined && values.length < 2) return '#DIV/0!';
    if (values.every(x=>Number.isFinite(x-assumed))) {
        values = values.map(x=>x-assumed);
        assumed = 0;
    }
    const scale = absoluteScale(values, [assumed, knownDeviation ?? 0]);
    const { variance, mean, count } = sampleMoments(values, scale);
    const deviation = knownDeviation === undefined ? Math.sqrt(variance) : knownDeviation / scale;
    if (!deviation) return '#DIV/0!';
    return gaussianTails(((mean - assumed / scale) / deviation) * Math.sqrt(count))[1];
}
