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
import { xlsxDateTimeToSerial, xlsxSerialToDateTime } from './dateSerial.js';
import { days360, monthLength, type CivilDate, type DateSystem } from './formulaCalendar.js';

const couponFunctions = new Set(['COUPDAYBS', 'COUPDAYS', 'COUPDAYSNC', 'COUPNCD', 'COUPNUM', 'COUPPCD']);
export const isBondFunction = (name: string) => couponFunctions.has(name) || name === 'DURATION' || name === 'MDURATION';

export function fromMaturity(maturity: CivilDate, months: number, system: DateSystem): CivilDate {
    const monthIndex = maturity.year * 12 + maturity.month - 1 - months;
    const year = Math.floor(monthIndex / 12);
    const month = monthIndex - year * 12 + 1;
    const last = monthLength(year, month, system);
    const endsMonth = maturity.day === monthLength(maturity.year, maturity.month, system);
    return { year, month, day: endsMonth ? last : Math.min(maturity.day, last) };
}

export function couponSchedule(settlementSerial: number, maturitySerial: number, frequency: number, basis: number, system: DateSystem) {
    if (settlementSerial >= maturitySerial || ![1, 2, 4].includes(frequency) || basis < 0 || basis > 4) return;
    const settlement = xlsxSerialToDateTime(settlementSerial, system);
    const maturity = xlsxSerialToDateTime(maturitySerial, system);
    if (!('year' in settlement) || !('year' in maturity)) return;
    const cycle = 12 / frequency;
    const months = (maturity.year - settlement.year) * 12 + maturity.month - settlement.month;
    const cycles = Math.floor(months / cycle);
    const match = fromMaturity(maturity, cycles * cycle, system);
    const matchSerial = xlsxDateTimeToSerial(match, system);
    const matchIsPrevious = matchSerial <= settlementSerial;
    const previous = matchIsPrevious ? match : fromMaturity(maturity, (cycles + 1) * cycle, system);
    const next = matchIsPrevious ? fromMaturity(maturity, (cycles - 1) * cycle, system) : match;
    const previousSerial = matchIsPrevious ? matchSerial : xlsxDateTimeToSerial(previous, system);
    const nextSerial = matchIsPrevious ? xlsxDateTimeToSerial(next, system) : matchSerial;
    const count = cycles + Number(!matchIsPrevious);
    const periodDays = basis === 1 ? nextSerial - previousSerial : (basis === 3 ? 365 : 360) / frequency;
    const thirty = basis === 0 || basis === 4;
    // P1's coupon day-count table normalizes both February endpoints.
    // Adjusting only the start gave negative accrued days on a coupon date.
    const before = thirty ? days360(previous, settlement, basis === 4, true) : settlementSerial - previousSerial;
    const after = thirty ? days360(settlement, next, basis === 4, true) : nextSerial - settlementSerial;
    return { previousSerial, nextSerial, count, periodDays, before, after };
}

type CouponSchedule = NonNullable<ReturnType<typeof couponSchedule>>;

function duration(coupons: CouponSchedule, frequency: number, couponRate: number, yieldRate: number, modified: boolean): number {
    const { after, count, periodDays } = coupons;
    const rate = yieldRate / frequency;
    const firstTime = after / periodDays;
    let periods = count - 1;
    if (couponRate) {
        const interest = couponRate / frequency;
        const scale = Math.max(1, interest);
        const weight = 1 / (1 + rate);
        const constantCash = interest / scale;
        let discount = 1;
        let total = 0;
        let moment = 0;
        for (let index = 0; index < count; index++) {
            const cash = discount * (constantCash + (index === count - 1 ? 1 / scale : 0));
            total += cash;
            moment += index * cash;
            discount *= weight;
        }
        periods = moment / total;
    }
    return (firstTime + periods) / frequency / (modified ? 1 + rate : 1);
}

const couponResults: Record<string, keyof CouponSchedule> = {
    COUPDAYBS: 'before', COUPDAYS: 'periodDays', COUPDAYSNC: 'after', COUPNCD: 'nextSerial', COUPNUM: 'count', COUPPCD: 'previousSerial',
};

export function evaluateBondFunction(name: string, values: (number | undefined)[], system: DateSystem): number | '#NUM!' | '#VALUE!' {
    const couponOnly = couponFunctions.has(name);
    const minArguments = couponOnly ? 3 : 5;
    if (values.length < minArguments || values.length > minArguments + 1 || values.slice(0, minArguments).includes(undefined)) return '#VALUE!';
    const settlement = Math.trunc(itemAt(values, 0));
    const maturity = Math.trunc(itemAt(values, 1));
    const frequency = Math.trunc(itemAt(values, minArguments - 1));
    const basis = Math.trunc(values[minArguments] ?? 0);
    try {
        const coupons = couponSchedule(settlement, maturity, frequency, basis, system);
        if (!coupons) return '#NUM!';
        if (couponOnly) {
            const field = couponResults[name];
            return field ? coupons[field] : '#VALUE!';
        }
        const coupon = itemAt(values, 2);
        const annualYield = itemAt(values, 3);
        if (coupon < 0 || annualYield < 0) return '#NUM!';
        return duration(coupons, frequency, coupon, annualYield, name === 'MDURATION');
    } catch { return '#NUM!'; }
}
