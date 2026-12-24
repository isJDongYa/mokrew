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
import { couponSchedule, fromMaturity } from './bondSchedule.js';
import { xlsxDateTimeToSerial, xlsxSerialToDateTime } from './dateSerial.js';
import { days360, monthLength, type CivilDate, type DateSystem } from './formulaCalendar.js';
import { solveFinanceRate } from './formulaFinance.js';

type Result = number | '#NUM!' | '#VALUE!' | '#DIV/0!';
type SecurityDate = CivilDate & { serial: number };

const annualSecurities = new Set(['ACCRINTM', 'DISC', 'INTRATE', 'PRICEDISC', 'PRICEMAT', 'RECEIVED', 'YIELDDISC', 'YIELDMAT']);
const amorts = new Set(['AMORDEGRC', 'AMORLINC']);
const treasuryBills = new Set(['TBILLEQ', 'TBILLPRICE', 'TBILLYIELD']);
const couponBonds = new Set(['PRICE', 'YIELD', 'ODDFPRICE', 'ODDFYIELD', 'ODDLPRICE', 'ODDLYIELD']);

export function isSecurityFunction(name: string): boolean {
    return amorts.has(name) || name === 'ACCRINT' || annualSecurities.has(name) || treasuryBills.has(name) || couponBonds.has(name);
}

function securityDate(input: number, system: DateSystem): SecurityDate {
    const serial = Math.trunc(input);
    const date = xlsxSerialToDateTime(serial, system);
    if (!('year' in date)) throw new RangeError('Expected a calendar date');
    return { ...date, serial };
}

function countDays(start: SecurityDate, end: SecurityDate, basis: number, system: DateSystem): number {
    if (basis !== 0 && basis !== 4) return end.serial - start.serial;
    // These definitions use the P1 financial adjustment table for
    // 28/29 February and 31-day months, distinct from plain DAYS360.
    return days360(start, end, basis === 4, true);
}

function daysInYear(start: SecurityDate, end: SecurityDate, basis: number, system: DateSystem): number {
    if (basis !== 1) return basis === 3 ? 365 : 360;
    const firstFebruary = start.year + Number(start.month > 2);
    const lastFebruary = end.year - Number(end.month < 2 || end.month === 2 && end.day < 29);
    for (let year = firstFebruary; year <= lastFebruary; year++) {
        if (monthLength(year, 2, system) === 29) return 366;
    }
    return 365;
}

// An irregular coupon can contain several notional regular coupon periods.
function couponFraction(start: SecurityDate, end: SecurityDate, anchor: SecurityDate, frequency: number, basis: number, system: DateSystem): number {
    const cycle = 12 / frequency;
    const monthsFromAnchor = (start.year - anchor.year) * 12 + start.month - anchor.month;
    let period = Math.floor(monthsFromAnchor / cycle);
    const boundary = (index: number): SecurityDate => {
        const date = fromMaturity(anchor, -index * cycle, system);
        return { ...date, serial: xlsxDateTimeToSerial(date, system) };
    };
    let previous = boundary(period);
    if (previous.serial > start.serial) previous = boundary(--period);
    let fraction = 0;
    while (previous.serial < end.serial) {
        const next = boundary(++period);
        const overlapStart = previous.serial < start.serial ? start : previous;
        const overlapEnd = next.serial > end.serial ? end : next;
        const periodDays = basis === 1 ? next.serial - previous.serial : (basis === 3 ? 365 : 360) / frequency;
        const full = previous === overlapStart && next === overlapEnd;
        fraction += full ? 1 : countDays(overlapStart, overlapEnd, basis, system) / periodDays;
        previous = next;
    }
    return fraction;
}

type Observer = (details:Record<string,string|number>)=>void;
type Payments = { coupon: number; redemption: number; firstTime: number; count: number; firstShare: number; accrued: number; simple?: boolean };

function presentValue(payments: Payments, logarithm: number): number {
    const { coupon, redemption, firstTime, count, firstShare } = payments;
    const firstDiscount = Math.exp(-firstTime * logarithm);
    const last = redemption * Math.exp(-(firstTime + count - 1) * logarithm);
    if (!coupon || !firstDiscount && logarithm > 0) return last;
    const remaining = count - 1;
    const couponSum = logarithm === 0 ? remaining
        : Math.exp(-logarithm) * Math.expm1(-remaining * logarithm) / Math.expm1(-logarithm);
    return last + coupon * firstDiscount * (firstShare + couponSum);
}

function priceOrYield(payments: Payments, quote: number, frequency: number, name:string, observe?:Observer): Result {
    const yieldRequested=name.endsWith('YIELD');
    const { coupon, redemption, firstShare, firstTime, accrued, simple } = payments;
    if (simple) {
        const cash = redemption + coupon * firstShare;
        return yieldRequested ? (cash / (quote + accrued) - 1) * frequency / firstTime
            : cash / (1 + quote / frequency * firstTime) - accrued;
    }
    if (!yieldRequested) return presentValue(payments, Math.log1p(quote / frequency)) - accrued;
    const dirtyPrice = quote + accrued;
    const periodic = solveFinanceRate(logarithm => {
        const discounted = presentValue(payments, logarithm);
        return discounted === Infinity ? 1 : (discounted - dirtyPrice) / Math.max(discounted, dirtyPrice);
    }, Math.min(.25, coupon / redemption), observe, name);
    return typeof periodic === 'number' ? periodic * frequency : periodic;
}

function couponSecurity(name: string, numbers: (number | undefined)[], system: DateSystem, observe?:Observer): Result {
    const oddFirst = name.startsWith('ODDF');
    const oddLast = name.startsWith('ODDL');
    const frequencyIndex = oddFirst ? 7 : oddLast ? 6 : 5;
    if (numbers.length < frequencyIndex + 1 || numbers.length > frequencyIndex + 2 || numbers.slice(0, frequencyIndex + 1).includes(undefined)) return '#VALUE!';
    const settlement = securityDate(itemAt(numbers, 0), system);
    const maturity = securityDate(itemAt(numbers, 1), system);
    const frequency = Math.trunc(itemAt(numbers, frequencyIndex));
    const basis = Math.trunc(numbers[frequencyIndex + 1] ?? 0);
    const couponRate = itemAt(numbers, frequencyIndex - 3);
    const quote = itemAt(numbers, frequencyIndex - 2);
    const redemption = itemAt(numbers, frequencyIndex - 1);
    const yieldRequested = name.endsWith('YIELD');
    if (settlement.serial >= maturity.serial || ![1, 2, 4].includes(frequency) || basis < 0 || basis > 4
        || couponRate < 0 || quote < 0 || yieldRequested && quote === 0 || redemption <= 0) return '#NUM!';
    const coupon = 100 * couponRate / frequency;
    if (oddLast) {
        const last = securityDate(itemAt(numbers, 2), system);
        if (last.serial >= settlement.serial) return '#NUM!';
        const accrued = coupon * couponFraction(last, settlement, last, frequency, basis, system);
        const firstShare = couponFraction(last, maturity, last, frequency, basis, system);
        const firstTime = couponFraction(settlement, maturity, last, frequency, basis, system);
        return priceOrYield({ coupon, redemption, firstShare, firstTime, accrued, count: 1, simple: true }, quote, frequency, name, observe);
    }
    const regular = couponSchedule(settlement.serial, maturity.serial, frequency, basis, system);
    if (!regular) return '#NUM!';
    if (oddFirst) {
        const issue = securityDate(itemAt(numbers, 2), system);
        const first = securityDate(itemAt(numbers, 3), system);
        if (issue.serial >= settlement.serial || settlement.serial >= first.serial || first.serial >= maturity.serial) return '#NUM!';
        const remaining = couponSchedule(first.serial, maturity.serial, frequency, basis, system);
        if (!remaining) return '#NUM!';
        const count = 1 + remaining.count;
        const firstShare = couponFraction(issue, first, first, frequency, basis, system);
        const firstTime = couponFraction(settlement, first, first, frequency, basis, system);
        const accrued = coupon * couponFraction(issue, settlement, first, frequency, basis, system);
        return priceOrYield({ coupon, redemption, count, firstShare, firstTime, accrued }, quote, frequency, name, observe);
    }
    const simple = regular.count === 1;
    const firstTime = regular.after / regular.periodDays;
    const accrued = coupon * regular.before / regular.periodDays;
    return priceOrYield({ coupon, redemption, count: regular.count, firstShare: 1, firstTime, accrued, simple }, quote, frequency, name, observe);
}

function accruedCoupon(numbers: (number | undefined)[], system: DateSystem): Result {
    if (numbers.length < 6 || numbers.length > 8 || [0, 1, 2, 3, 5].some(index => numbers[index] === undefined)) return '#VALUE!';
    const issue = securityDate(itemAt(numbers, 0), system);
    const first = securityDate(itemAt(numbers, 1), system);
    const settlement = securityDate(itemAt(numbers, 2), system);
    const rate = itemAt(numbers, 3);
    const par = numbers[4] ?? 1000;
    const frequency = Math.trunc(itemAt(numbers, 5));
    const basis = Math.trunc(numbers[6] ?? 0);
    if (issue.serial >= settlement.serial || ![1, 2, 4].includes(frequency) || basis < 0 || basis > 4 || rate <= 0 || par <= 0) return '#NUM!';
    const start = numbers[7] === 0 && settlement.serial > first.serial ? first : issue;
    return par * rate / frequency * couponFraction(start, settlement, first, frequency, basis, system);
}

function annualSecurity(name: string, numbers: (number | undefined)[], system: DateSystem): Result {
    const interestAtMaturity = name === 'PRICEMAT' || name === 'YIELDMAT';
    const accrual = name === 'ACCRINTM';
    const required = interestAtMaturity ? 5 : accrual ? 3 : 4;
    const basisIndex = interestAtMaturity ? 5 : 4;
    if (numbers.length < required || numbers.length > basisIndex + 1 || numbers.slice(0, required).includes(undefined)) return '#VALUE!';
    const start = securityDate(itemAt(numbers, 0), system);
    const end = securityDate(itemAt(numbers, 1), system);
    const basis = Math.trunc(numbers[basisIndex] ?? 0);
    if (start.serial >= end.serial || basis < 0 || basis > 4) return '#NUM!';
    const year = daysInYear(start, end, basis, system);
    const days = countDays(start, end, basis, system);
    const time = days / year;
    if (interestAtMaturity) {
        const issue = securityDate(itemAt(numbers, 2), system);
        const rate = itemAt(numbers, 3);
        const quote = itemAt(numbers, 4);
        const yieldRequested = name === 'YIELDMAT';
        if (issue.serial >= start.serial || rate < 0 || quote < 0 || yieldRequested && quote === 0) return '#NUM!';
        const cash = 100 + 100 * rate * countDays(issue, end, basis, system) / year;
        const accrued = 100 * rate * countDays(issue, start, basis, system) / year;
        return yieldRequested ? (cash / (quote + accrued) - 1) / time : cash / (1 + quote * time) - accrued;
    }
    const first = itemAt(numbers, 2);
    const second = numbers[3] ?? 1000;
    if (first <= 0 || second <= 0) return '#NUM!';
    switch (name) {
        case 'ACCRINTM': return first * second * time;
        case 'DISC': return (second - first) / second / time;
        case 'INTRATE': case 'YIELDDISC': return (second - first) / first / time;
        case 'PRICEDISC': return second * (1 - first * time);
        case 'RECEIVED': {
            // Form the denominator in days, before dividing. For 365/100
            // the rounded year fraction can leave a false positive residual.
            const remaining=year-second*days;
            return remaining>0 ? first/(remaining/year) : '#NUM!';
        }
        default: return '#VALUE!';
    }
}

function treasuryBill(name: string, numbers: (number | undefined)[], system: DateSystem): Result {
    if (numbers.length !== 3 || numbers.includes(undefined)) return '#VALUE!';
    const settlement = securityDate(itemAt(numbers, 0), system);
    const maturity = securityDate(itemAt(numbers, 1), system);
    const quote = itemAt(numbers, 2);
    const days = maturity.serial - settlement.serial;
    if (days < 0 || days === 0 && name !== 'TBILLEQ' || quote <= 0) return '#NUM!';
    const anniversary = fromMaturity(settlement, -12, system);
    // Clamp just the leap day at the year boundary. A normal February 28 stays the 28th.
    if (maturity.year > anniversary.year || maturity.year === anniversary.year && (maturity.month > anniversary.month
        || maturity.month === anniversary.month && maturity.day > Math.min(settlement.day, anniversary.day))) return '#NUM!';
    if (name === 'TBILLYIELD') return (100 - quote) / quote * 360 / days;
    const denominator = 360 - quote * days;
    if (name === 'TBILLPRICE') return 100 * denominator / 360;
    return denominator === 0 ? '#DIV/0!' : 365 * quote / denominator;
}

function depreciation(name: string, values: (number | undefined)[], system: DateSystem): Result {
    const [cost, purchased, first, salvage, rawPeriod, rate, basisValue = 0] = values;
    if (values.length > 7 || cost === undefined || purchased === undefined || first === undefined ||
        salvage === undefined || rawPeriod === undefined || rate === undefined) return '#VALUE!';
    const start = securityDate(purchased, system);
    const end = securityDate(first, system);
    const period = Math.trunc(rawPeriod);
    const basis = Math.trunc(basisValue);
    if (cost < 0 || salvage < 0 || salvage > cost || end.serial < start.serial || rawPeriod < 0
        || rate < 0 || basis < 0 || basis > 4) return '#NUM!';
    const available = cost - salvage;
    if (!rate || !available) return 0;
    const days = countDays(start, end, basis, system);
    const fraction = days / daysInYear(start, end, basis, system);
    if (name === 'AMORLINC') {
        const full = cost * rate;
        const initial = Math.min(full * fraction, available);
        const remaining = Math.max(0, available - initial - full * (period - 1));
        return period === 0 ? initial : Math.min(full, remaining);
    }
    const life = 1 / rate;
    if (life < 1 || life < 3 && !Number.isInteger(life) || life > 4 && life < 5) return '#NUM!';
    const coefficient = life > 6 ? 2.5 : life >= 5 ? 2 : life >= 3 ? 1.5 : 1;
    const accelerated = rate * coefficient;
    const initial = Math.min(available, Math.round(cost * accelerated * fraction));
    if (!period) return initial;
    const last = Math.ceil(life);
    if (period > last || !Number.isFinite(last) || period > 100_000) return 0;
    let remaining = cost - initial;
    for (let index = 1; index <= period; index++) {
        const rateForPeriod = index === last ? 1 : index === last - 1 ? .5 : accelerated;
        const amount = Math.max(0, Math.min(Math.round(remaining * rateForPeriod), remaining - salvage));
        if (index === period || !amount) return amount;
        remaining -= amount;
    }
    return 0;
}

export function evaluateSecurityFunction(name: string, numbers: (number | undefined)[], system: DateSystem, observe?:Observer): Result {
    try {
        if (amorts.has(name)) return depreciation(name, numbers, system);
        if (treasuryBills.has(name)) return treasuryBill(name, numbers, system);
        if (annualSecurities.has(name)) return annualSecurity(name, numbers, system);
        if (name === 'ACCRINT') return accruedCoupon(numbers, system);
        return couponSecurity(name, numbers, system, observe);
    } catch (error) {
        if (error instanceof RangeError) return '#NUM!';
        throw error;
    }
}
