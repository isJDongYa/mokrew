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
const viable = (cost: number, salvage: number, life: number) => cost >= 0 && salvage >= 0 && life > 0;

export function fixedDeclining(cost: number, salvage: number, life: number, period: number, months: number): number {
    if (!viable(cost, salvage, life) || period < 1 || period > life + Number(months !== 12) || months < 1 || months > 12) return NaN;
    if (!cost) return 0;
    const rate = Math.round(-Math.expm1((Math.log(salvage) - Math.log(cost)) / life) * 1000) / 1000;
    const first = cost * (rate * (months / 12));
    if (period === 1) return first;
    const before = (cost - first) * (period === 2 ? 1 : (1 - rate) ** (period - 2));
    const fraction = period > life ? (12 - months) / 12 : 1;
    return before * (rate * fraction);
}

function balanceAt(cost: number, salvage: number, rate: number, complete: number): number {
    if (!complete) return Math.max(salvage, cost);
    return Math.max(salvage, cost * Math.exp(complete * Math.log1p(-rate)));
}

function decliningAmount(book: number, salvage: number, rate: number): number {
    return Math.min(book - salvage, book * rate);
}

export function doubleDeclining(cost: number, salvage: number, life: number, period: number, factor: number): number {
    if (!viable(cost, salvage, life) || period <= 0 || period > life || factor <= 0) return NaN;
    const rate = Math.min(1, factor / life);
    return decliningAmount(balanceAt(cost, salvage, rate, Math.max(0, period - 1)), salvage, rate);
}

function firstStraightLinePeriod(cost: number, salvage: number, life: number, rate: number): number {
    if (rate >= 1 || !cost) return Infinity;
    const logDrop = -Math.log1p(-rate);
    const straight = (period: number) => {
        const book = balanceAt(cost, salvage, rate, period);
        return (book - salvage) / (life - period) > book * rate;
    };
    if (straight(0)) return 0;
    // Compare at the minimum of rate*(life-period) - 1 + salvage/book, then search its falling branch.
    const minimum = salvage > 0 ? (Math.log(rate / logDrop) + Math.log(cost) - Math.log(salvage)) / logDrop : life;
    const last = Math.ceil(life) - 1;
    let hi = Math.max(0, Math.min(last, Math.floor(minimum)));
    if (!straight(hi)) {
        if (hi === last || !straight(hi + 1)) return Infinity;
        hi++;
    }
    let lo = 0;
    while (hi - lo > 1) {
        const mid = lo + Math.floor((hi - lo) / 2);
        if (mid <= lo) break;
        if (straight(mid)) hi = mid;
        else lo = mid;
    }
    return hi;
}

export function variableDeclining(cost: number, salvage: number, life: number, start: number, end: number, factor: number, noSwitch: number): number {
    if (!viable(cost, salvage, life) || start < 0 || end < start || end > life || factor <= 0) return NaN;
    if (cost <= salvage || start === end) return 0;
    const rate = Math.min(1, factor / life);
    const switchAt = noSwitch ? Infinity : firstStraightLinePeriod(cost, salvage, life, rate);
    const fixedBook = Number.isFinite(switchAt) ? balanceAt(cost, salvage, rate, switchAt) : 0;
    const book = (time: number) => {
        if (time >= switchAt) return salvage + (fixedBook - salvage) * ((life - time) / (life - switchAt));
        const complete = Math.floor(time);
        const before = balanceAt(cost, salvage, rate, complete);
        return before - decliningAmount(before, salvage, rate) * (time - complete);
    };
    return book(start) - book(end);
}
