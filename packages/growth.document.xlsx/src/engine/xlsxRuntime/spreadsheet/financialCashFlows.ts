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
import { solveFinanceRate } from './formulaFinance.js';

type CashPoint = { time: number; value: number };

function periodic(values: readonly number[], startsAt = 0): CashPoint[] {
    return values.map((value, index) => ({ time: index + startsAt, value }));
}

function aggregate(points: readonly CashPoint[], logarithm: number) {
    const scale = points.reduce((best, { value }) => Math.max(Math.abs(value), best), 0);
    if (!scale) return { total: 0, magnitude: 0, logScale: 0 };
    const late = logarithm < 0;
    const pivot = points.reduce((current, point) => point.value === 0 ? current
        : late ? Math.max(current, point.time) : Math.min(current, point.time), late ? -Infinity : Infinity);
    let total = 0;
    let correction = 0;
    let magnitude = 0;
    for (const point of points) {
        if (!point.value) continue;
        const scaled = (point.value / scale) * Math.exp(-logarithm * (point.time - pivot));
        const newTerm = scaled - correction;
        const sum = total + newTerm;
        correction = (sum - total) - newTerm;
        total = sum;
        magnitude += Math.abs(scaled);
    }
    return { total, magnitude, logScale: Math.log(scale) - logarithm * pivot };
}

export function scheduledFutureValue(principal: number, rates: readonly number[]): number {
    if (!principal) return 0;
    let positive = principal > 0;
    let logarithm = Math.log(Math.abs(principal));
    for (const rate of rates) {
        if (rate === -1) return 0;
        if (rate < -1) positive = !positive;
        logarithm += rate < -1 ? Math.log(Math.abs(1 + rate)) : Math.log1p(rate);
    }
    return positive ? Math.exp(logarithm) : -Math.exp(logarithm);
}

export function netPresentValue(rate: number, values: readonly number[], dates?: readonly number[]): number {
    if (rate === -1 || (dates && rate <= 0)) return NaN;
    // NPV discounts at integer exponents. A negative discount factor
    // alternates the signs. XNPV's fractional periods have a separate domain.
    const signed = rate < -1 ? values.map((amount,i) => i%2 ? amount : -amount) : values;
    const points = dates ? values.map((value, index) => ({ value, time: (itemAt(dates, index) - itemAt(dates, 0)) / 365 })) : periodic(signed, 1);
    const { total, logScale } = aggregate(points, rate < -1 ? Math.log(-1-rate) : Math.log1p(rate));
    return total ? Math.sign(total) * Math.exp(Math.log(Math.abs(total)) + logScale) : 0;
}

export function internalRate(values: readonly number[], guess: number, dates?: readonly number[],
    observe?: (details:Record<string,string|number>)=>void): number | '#NUM!' {
    const name=dates?'XIRR':'IRR';
    const invalid=(reason:string)=>{
        observe?.({name,status:'invalid-domain',reason,iterations:0});
        return '#NUM!' as const;
    };
    if (!values.some(value => value < 0) || !values.some(value => value > 0)) return invalid('cash-flow-sign');
    const points = dates ? values.map((value, index) => ({ value, time: (itemAt(dates, index) - itemAt(dates, 0)) / 365 })) : periodic(values);
    const initialTime = points.find(point => point.value)?.time;
    if (initialTime === undefined) return invalid('cash-flow-sign');
    if (!points.some(point => point.value && point.time !== initialTime)) return invalid('same-date');
    return solveFinanceRate(logarithm => {
        const { total, magnitude } = aggregate(points, logarithm);
        return total / magnitude;
    }, guess, observe, name) as number | '#NUM!';
}

export function modifiedInternalRate(values: readonly number[], finance: number, reinvest: number): number | '#NUM!' | '#DIV/0!' {
    if (finance <= -1 || reinvest <= -1) return '#NUM!';
    const points = periodic(values);
    const credits = points.filter(({ value }) => value > 0);
    const debits = points.filter(({ value }) => value < 0);
    if (!credits.length || !debits.length) return '#DIV/0!';
    const positive = aggregate(credits, Math.log1p(reinvest));
    const negative = aggregate(debits, Math.log1p(finance));
    const periods = values.length - 1;
    const spread = (Math.log(positive.total) + positive.logScale - Math.log(-negative.total) - negative.logScale) / periods;
    return Math.expm1(spread + Math.log1p(reinvest));
}
