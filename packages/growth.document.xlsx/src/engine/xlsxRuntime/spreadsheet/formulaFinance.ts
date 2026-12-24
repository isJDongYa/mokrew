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
import { doubleDeclining, fixedDeclining, variableDeclining } from './depreciationMath.js';

type FinanceError = '#VALUE!' | '#DIV/0!' | '#NUM!';
type FinanceResult = number | FinanceError;
type Operation = { required: number; defaults: number[]; calculate: (...values: number[]) => FinanceResult };
const functions = new Map<string, Operation>();
function define(name: string, required: number, calculate: (...values: number[]) => FinanceResult, defaults: number[] = []): void {
    functions.set(name, { required, defaults, calculate });
}
const dueType = (timing: number) => timing === 0 || timing === 1;

function annuityFactor(rate: number, periods: number, timing: number, present: boolean): number {
    if (!rate) return periods;
    const exponent = (present ? -1 : 1) * periods * Math.log1p(rate);
    return (present ? -1 : 1) * (Math.expm1(exponent) / rate) * (1 + rate * timing);
}

function periodicPayment(rate: number, periods: number, present: number, future: number, timing: number): FinanceResult {
    if (rate <= -1 || !dueType(timing)) return '#NUM!';
    if (!periods) return '#DIV/0!';
    const exponent = periods * Math.log1p(rate);
    const discount = exponent >= 0;
    const numerator = discount ? present + future * Math.exp(-exponent) : present * Math.exp(exponent) + future;
    return -numerator / annuityFactor(rate, periods, timing, discount);
}

function interestAndPrincipal(kind: string, rate: number, period: number, periods: number, present: number, future: number, timing: number): FinanceResult {
    if (period < 1 || period > periods) return '#NUM!';
    const payment = periodicPayment(rate, periods, present, future, timing);
    if (typeof payment !== 'number') return payment;
    let interest = 0;
    if (rate && !(timing === 1 && period === 1)) {
        const logarithm = Math.log1p(rate);
        const due = 1 + rate * timing;
        if (rate > 0) {
            const after = -(periods - period + 1) * logarithm;
            interest = future * Math.exp(after) * rate / due - payment * Math.expm1(after);
        } else {
            const before = (period - 1) * logarithm;
            interest = -present * Math.exp(before) * rate / due - payment * Math.expm1(before);
        }
    }
    return kind === 'IPMT' ? interest : payment - interest;
}

function cumulativePayment(kind: string, rate: number, periods: number, present: number, begin: number, final: number, timing: number): FinanceResult {
    const start = Math.trunc(begin);
    const end = Math.trunc(final);
    if (rate <= 0 || periods <= 0 || present <= 0 || start < 1 || end < start || end > periods || !dueType(timing)) return '#NUM!';
    const payment = periodicPayment(rate, periods, present, 0, timing);
    if (typeof payment !== 'number') return payment;
    const count = end - start + 1;
    const remaining = periods - end + 1;
    const logarithm = Math.log1p(rate);
    let share: number;
    if (logarithm * periods < 1e-5) {
        const mean = (remaining + (count - 1) / 2) * logarithm;
        const variance = ((count * logarithm) ** 2 - logarithm ** 2) / 12;
        share = count * (mean - (mean * mean + variance) / 2 + mean * (mean * mean + 3 * variance) / 6);
    } else {
        const factor = Math.exp(-remaining * logarithm) * (Math.expm1(-count * logarithm) / Math.expm1(-logarithm));
        share = count - factor;
    }
    if (timing && start === 1) share += Math.expm1(-periods * logarithm);
    return payment * (kind === 'CUMIPMT' ? share : count - share);
}

// Rates are solved in log(1+rate), so the iteration cannot cross the singularity at -100%.
export function solveFinanceRate(equation: (logarithm: number) => number, guess: number,
    observe?: (details: Record<string, string|number>) => void, name='RATE'): number | '#NUM!' {
    let stepCount=0;
    const finish=(method:string,x?:number):number | '#NUM!'=>{
        // Validate the rate that can actually be stored in an XLSX cell.
        // Near -1 the inverse log transformation can lose most of the
        // precision even when the equation was solved accurately in log space.
        const result=x===undefined ? NaN : Math.expm1(x);
        const residual=Number.isFinite(result) && result>-1 ? Math.abs(equation(Math.log1p(result))) : undefined;
        const valid=residual!==undefined&&Number.isFinite(residual)&&residual<=2e-13;
        observe?.({name,method,iterations:stepCount,status:valid?'converged':'not-converged',
            ...(residual !== undefined && Number.isFinite(residual)?{normalizedResidual:residual}:{})});
        return valid?result:'#NUM!';
    };
    if (!Number.isFinite(guess) || guess <= -1) return finish('invalid-guess');
    const minimum = Math.log(Number.EPSILON / 2);
    const maximum = Math.log(Number.MAX_VALUE);
    const initial = Math.log1p(guess);
    const accuracy = 2e-13;
    let x = initial;
    for (let attempt = 0; attempt < 40; attempt++) {
        stepCount++;
        const value = equation(x);
        if (Math.abs(value) <= accuracy) {
            // Canonicalize only a verified exact zero root near the converged
            // solution. A genuine small rate or another root stays distinct.
            return Math.abs(x) < 1e-12 && equation(0) === 0 ? finish('zero',0) : finish('newton',x);
        }
        const step = 2e-6 * Math.max(1, Math.abs(x));
        const derivative = (equation(x + step) - equation(x - step)) / (2 * step);
        let next = x - value / derivative;
        if (!Number.isFinite(next) || next < minimum || next > maximum || next === x) break;
        for (let shrink = 0; shrink < 6 && Math.abs(equation(next)) > Math.abs(value); shrink++) next = (next + x) / 2;
        x = next;
    }
    let left = initial;
    let right = initial;
    let leftValue = equation(initial);
    let rightValue = leftValue;
    for (let width = .025; left > minimum || right < maximum; width *= 1.65) {
        stepCount++;
        const nextLeft = Math.max(minimum, initial - width);
        const nextRight = Math.min(maximum, initial + width);
        const a = equation(nextLeft);
        const b = equation(nextRight);
        if (a === 0) return finish('bracket',nextLeft);
        if (b === 0) return finish('bracket',nextRight);
        if (a * leftValue < 0) { right = left; rightValue = leftValue; left = nextLeft; leftValue = a; break; }
        if (b * rightValue < 0) { left = right; leftValue = rightValue; right = nextRight; rightValue = b; break; }
        left = nextLeft; leftValue = a;
        right = nextRight; rightValue = b;
    }
    if (!(leftValue * rightValue < 0)) return finish('no-bracket');
    for (let attempt = 0; attempt < 110; attempt++) {
        stepCount++;
        const mid = left + (right - left) / 2;
        if (mid === left || mid === right) break;
        const value = equation(mid);
        if (!Number.isFinite(value)) return finish('non-finite');
        if (Math.abs(value) <= accuracy) return finish('bisection',mid);
        if (value * leftValue < 0) right = mid;
        else { left = mid; leftValue = value; }
    }
    return finish('bisection',left + (right - left) / 2);
}

function annuityRate(periods: number, payment: number, present: number, future: number, timing: number, guess: number,
    observe?: (details:Record<string,string|number>)=>void): FinanceResult {
    timing = Math.trunc(timing);
    if (periods <= 0 || !dueType(timing) || Math.max(payment, present, future) <= 0 || Math.min(payment, present, future) >= 0) {
        observe?.({name:'RATE',status:'invalid-domain',iterations:0});
        return '#NUM!';
    }
    const scale = Math.max(Math.abs(payment), Math.abs(present), Math.abs(future));
    return solveFinanceRate(logarithm => {
        const discount = logarithm >= 0;
        // Pay-in-advance removes an exponent factor instead of multiplying two potentially unbounded terms.
        const rate = Math.expm1(logarithm);
        const ratio = rate === 0 ? periods : discount
            ? -Math.expm1(-periods * logarithm) / -Math.expm1(-logarithm)
            : Math.expm1(periods * logarithm) / rate;
        const timingFactor = discount ? (timing ? 1 : Math.exp(-logarithm)) : (timing ? Math.exp(logarithm) : 1);
        const a = (present / scale) * (discount ? 1 : Math.exp(periods * logarithm));
        const b = payment ? payment / scale * ratio * timingFactor : 0;
        const c = (future / scale) * (discount ? Math.exp(-periods * logarithm) : 1);
        return (a + b + c) / (Math.abs(a) + Math.abs(b) + Math.abs(c));
    }, guess, observe);
}

function fractionalQuote(value: number, denominator: number, toDecimal: boolean): FinanceResult {
    const quantity = Math.trunc(denominator);
    if (denominator < 0) return '#NUM!';
    if (quantity === 0) return '#DIV/0!';
    const whole = Math.trunc(value);
    const digits = Math.ceil(Math.log10(quantity));
    const scale = 10 ** digits;
    const unit = Number.isFinite(scale) ? quantity / scale : Math.exp(Math.log(quantity) - digits * Math.LN10);
    const part = value - whole;
    return whole + (toDecimal ? part / unit : part * unit);
}

define('FV', 3, (rate, periods, payment, present, timing) => rate <= -1 || !dueType(timing) ? '#NUM!'
    : (present ? -present * Math.exp(periods * Math.log1p(rate)) : 0) - (payment ? payment * annuityFactor(rate, periods, timing, false) : 0), [0, 0]);
define('PV', 3, (rate, periods, payment, future, timing) => rate <= -1 || !dueType(timing) ? '#NUM!'
    : (future ? -future * Math.exp(-periods * Math.log1p(rate)) : 0) - (payment ? payment * annuityFactor(rate, periods, timing, true) : 0), [0, 0]);
define('PMT', 3, periodicPayment, [0, 0]);
for (const name of ['IPMT', 'PPMT']) define(name, 4, (r, p, n, pv, fv, t) => interestAndPrincipal(name, r, p, n, pv, fv, t), [0, 0]);
for (const name of ['CUMIPMT', 'CUMPRINC']) define(name, 6, (r, n, pv, a, b, t) => cumulativePayment(name, r, n, pv, a, b, t));
// P1 includes the terminal period; Excel also numbers the first one 0.
define('ISPMT', 4, (rate, period, periods, present) => periods === 0 ? '#DIV/0!'
    : period < 0 || period > periods ? '#NUM!' : rate * present * (period / periods - 1));
define('NPER', 3, (rate, payment, present, future, timing) => {
    if (rate <= -1 || !dueType(timing)) return '#NUM!';
    if (!rate) return payment ? -(present + future) / payment : '#DIV/0!';
    const updated = payment * (1 + rate * timing) + present * rate;
    return updated ? Math.log1p(-(present + future) * rate / updated) / Math.log1p(rate) : '#DIV/0!';
}, [0, 0]);
define('RATE', 3, (n,p,v,f,t,g)=>annuityRate(n,p,v,f,t,g), [0, 0, .1]);
define('EFFECT', 2, (rate, periods) => rate > 0 && periods >= 1 ? Math.expm1(Math.trunc(periods) * Math.log1p(rate / Math.trunc(periods))) : '#NUM!');
define('NOMINAL', 2, (rate, periods) => rate > 0 && periods >= 1 ? Math.trunc(periods) * Math.expm1(Math.log1p(rate) / Math.trunc(periods)) : '#NUM!');
define('PDURATION', 3, (rate, present, future) => rate > 0 && present > 0 && future > 0 ? (Math.log(future) - Math.log(present)) / Math.log1p(rate) : '#NUM!');
define('RRI', 3, (periods, present, future) => periods > 0 && present > 0 && future >= 0 ? Math.expm1((Math.log(future) - Math.log(present)) / periods) : '#NUM!');
define('DOLLARDE', 2, (value, denom) => fractionalQuote(value, denom, true));
define('DOLLARFR', 2, (value, denom) => fractionalQuote(value, denom, false));
define('SLN', 3, (cost, salvage, life) => life ? (cost - salvage) / life : '#DIV/0!');
define('SYD', 4, (cost, salvage, life, period) => life <= 0 || period <= 0 || period > life ? '#NUM!'
    : (cost - salvage) / life * (2 * ((life - period + 1) / (life + 1))));
define('DB', 4, fixedDeclining, [12]);
define('DDB', 4, doubleDeclining, [2]);
define('VDB', 5, variableDeclining, [2, 0]);

export function isFinanceFunction(name: string): boolean { return functions.has(name); }

export function evaluateFinanceFunction(name: string, values: (number | undefined)[],
    observe?: (details:Record<string,string|number>)=>void): FinanceResult {
    const operation = functions.get(name);
    if (!operation) return '#VALUE!';
    if (values.length < operation.required || values.length > operation.required + operation.defaults.length) return '#VALUE!';
    const required = values.slice(0, operation.required);
    // The annuity definitions permit a missing payment only when the
    // corresponding lump sum is supplied (FV, PV and RATE).
    if (values[3] !== undefined) {
        if (name === 'RATE' && required[1] === undefined) required[1] = 0;
        if ((name === 'FV' || name === 'PV') && required[2] === undefined) required[2] = 0;
    }
    if (!required.every(value => value !== undefined)) return '#VALUE!';
    const optional = operation.defaults.map((fallback, index) => values[operation.required + index] ?? fallback);
    // P1 treats payment timing as a truncated integer. The same applies
    // to nper for FV and the two cumulative functions, but not e.g. PV.
    if (name==='FV' || name==='CUMIPMT' || name==='CUMPRINC') required[1]=Math.trunc(itemAt(required, 1));
    if (name==='CUMIPMT' || name==='CUMPRINC') required[5]=Math.trunc(itemAt(required, 5));
    if (['FV','PV','PMT','NPER','IPMT','PPMT'].includes(name)) optional[1]=Math.trunc(itemAt(optional, 1));
    if(name==='RATE'&&observe)return annuityRate(itemAt(required, 0),itemAt(required, 1),itemAt(required, 2),itemAt(optional, 0),itemAt(optional, 1),itemAt(optional, 2),observe);
    const value = operation.calculate(...required, ...optional);
    return typeof value === 'number' && !Number.isFinite(value) ? '#NUM!' : value;
}
