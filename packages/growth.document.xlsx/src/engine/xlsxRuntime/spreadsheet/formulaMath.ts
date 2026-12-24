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
import { multipleOfStep } from './formulaInteger.js';

const unary = new Map<string, (value: number) => number>([
  ['ACOT',x=>Math.atan2(1,x)], ['ACOTH',x=>Math.atanh(1/x)],
  ['SEC',x=>Math.abs(x)>=2**27?NaN:1/Math.cos(x)], ['SECH',x=>Math.abs(x)>=2**27?NaN:1/Math.cosh(x)],
  ['COT',x=>Math.abs(x)>=2**27?NaN:1/Math.tan(x)], ['COTH',x=>Math.abs(x)>=2**27?NaN:1/Math.tanh(x)],
  ['CSC',x=>Math.abs(x)>=2**27?NaN:1/Math.sin(x)], ['CSCH',x=>Math.abs(x)>=2**27?NaN:1/Math.sinh(x)],
  ['ABS', Math.abs], ['ACOS', Math.acos], ['ACOSH', Math.acosh], ['ASIN', Math.asin], ['ASINH', Math.asinh],
  ['ATAN', Math.atan], ['ATANH', Math.atanh], ['COS', Math.cos], ['COSH', Math.cosh],
  ['SIN', Math.sin], ['SINH', Math.sinh], ['TAN', Math.tan], ['TANH', Math.tanh],
  ['EXP', Math.exp], ['LN', Math.log], ['LOG10', Math.log10], ['SQRT', Math.sqrt], ['SQRTPI', x => Math.sqrt(x * Math.PI)],
  ['DEGREES', x => x * 180 / Math.PI], ['RADIANS', x => x * Math.PI / 180], ['SIGN', Math.sign], ['INT', Math.floor],
  ['EVEN', x => Math.sign(x) * Math.ceil(Math.abs(x) / 2) * 2],
  ['ODD', x => (x < 0 ? -1 : 1) * (Math.ceil((Math.abs(x) + 1) / 2) * 2 - 1)],
  ['FACT', x => factorial(x, 1)], ['FACTDOUBLE', x => factorial(x, 2)],
  ['FISHER', Math.atanh], ['FISHERINV', Math.tanh],
]);
type MathValue = number | '#DIV/0!' | '#VALUE!' | '#NUM!';
type Operation =
  | { min: 1; max: 2; run: (first: number, second?: number) => MathValue }
  | { min: 2; max: 2; run: (first: number, second: number) => MathValue };
const binary = new Map<string, Operation>([
  ['ATAN2', { min: 2, max: 2, run: (x, y) => x === 0 && y === 0 ? '#DIV/0!' : Math.atan2(y, x) }],
  ['POWER', { min: 2, max: 2, run: (base, exponent) => base === 0 && exponent < 0 ? '#DIV/0!' : base ** exponent }],
  ['LOG', { min: 1, max: 2, run: (x, base = 10) => base === 1 ? '#DIV/0!' : Math.log(x) / Math.log(base) }],
  ['MOD', { min: 2, max: 2, run: (x, divisor) => divisor === 0 ? '#DIV/0!' : x - divisor * Math.floor(x / divisor) }],
  ['QUOTIENT', { min: 2, max: 2, run: (x, divisor) => divisor === 0 ? '#DIV/0!' : Math.trunc(x / divisor) }],
  ['ROUND', { min: 2, max: 2, run: (x, precision) => round(x, precision, Math.round) }],
  ['ROUNDUP', { min: 2, max: 2, run: (x, precision) => round(x, precision, Math.ceil) }],
  ['ROUNDDOWN', { min: 2, max: 2, run: (x, precision) => round(x, precision, Math.floor) }],
  ['TRUNC', { min: 1, max: 2, run: (x, precision = 0) => round(x, precision, Math.floor) }],
  ['CEILING', { min: 2, max: 2, run: signedCeiling }],
  ['ECMA.CEILING', { min: 2, max: 2, run: signedCeiling }],
  ['ISO.CEILING', { min: 1, max: 2, run: (x, step = 1) => multipleOfStep(x, Math.abs(step), true) }],
  ['DELTA', { min: 1, max: 2, run: (first, second = 0) => Number(first === second) }],
  ['GESTEP', { min: 1, max: 2, run: (first, second = 0) => Number(first >= second) }],
  ['FLOOR', { min: 2, max: 2, run: (x, step) => step === 0 ? 0 : x > 0 && step < 0 ? '#NUM!' : multipleOfStep(x,step,false) }],
  ['MROUND', { min: 2, max: 2, run: (x, step) => !step || !x ? 0 : Math.sign(x) !== Math.sign(step) ? '#NUM!' : Math.round(x / step) * step }],
  ['COMBIN', { min: 2, max: 2, run: (n, size) => permutations(n, size, true) }],
  ['PERMUT', { min: 2, max: 2, run: (n, size) => permutations(n, size, false) }],
]);

export function evaluateXlsxMath(name: string, values: (number | undefined)[]): MathValue | undefined {
  if (name === 'PI') return values.length ? '#VALUE!' : Math.PI;
  if (name === 'STANDARDIZE') {
    const [value, mean, deviation] = values;
    if (values.length !== 3 || value === undefined || mean === undefined || deviation === undefined) return '#VALUE!';
    if (deviation <= 0) return '#NUM!';
    return finite(Number.isFinite(value - mean) ? (value - mean) / deviation : value / deviation - mean / deviation);
  }
  if (name === 'GCD' || name === 'LCM') return commonFactor(name, values);
  const first = values[0];
  const op = unary.get(name);
  if (op) return first === undefined || values.length !== 1 ? '#VALUE!' : finite(op(first));
  const pair = binary.get(name);
  if (!pair) return;
  if (first === undefined || values.length < pair.min || values.length > pair.max || values.includes(undefined)) return '#VALUE!';
  const second = values[1];
  const result = pair.min === 1 ? pair.run(first, second) :
    second === undefined ? '#VALUE!' : pair.run(first, second);
  return typeof result === 'number' ? finite(result) : result;
}

function signedCeiling(value: number, significance: number): MathValue {
  if (!value || !significance) return 0;
  if (value > 0 && significance < 0) return '#NUM!';
  return multipleOfStep(value, significance, true);
}

export function roundXlsxDecimal(value: number, places: number): number {
  return round(value, places, Math.round);
}

export function xlsxMultinomial(values: readonly number[]): MathValue {
  if (!values.length) return '#VALUE!';
  let count = 0;
  let result = 1;
  for (const raw of values) {
    if (raw < 0 || !Number.isFinite(raw)) return '#NUM!';
    const value = Math.trunc(raw);
    count += value;
    result *= permutations(count, value, true);
    if (!Number.isFinite(result)) return '#NUM!';
  }
  return result;
}

function finite(value: number): MathValue {
  if (!Number.isFinite(value)) return '#NUM!';
  return value === 0 ? 0 : value;
}

function decimalShift(value: number, places: number): number {
  const [digits, power = '0'] = String(value).split('e');
  return Number(digits + 'e' + (Number(power) + places));
}

function round(value: number, precision: number, mode: (n: number) => number): number {
  precision = Math.trunc(precision);
  if (precision > 308 || !value) return value;
  if (precision < -308) return 0;
  const scaled = decimalShift(Math.abs(value), precision);
  if (!Number.isFinite(scaled)) return value;
  return Math.sign(value) * decimalShift(mode(scaled), -precision);
}

function factorial(value: number, step: number): number {
  value = Math.trunc(value);
  if (value < 0 || value > (step === 1 ? 170 : 300)) return NaN;
  let result = 1;
  for (let n = value; n > 1; n -= step) result *= n;
  return result;
}

function permutations(value: number, count: number, combination: boolean): number {
  value = Math.trunc(value);
  count = Math.trunc(count);
  if (value < 0 || count < 0 || count > value) return NaN;
  const size = combination ? Math.min(count, value - count) : count;
  let result = 1;
  for (let index = 0; index < size; index++) {
    result *= (value - index) / (combination ? index + 1 : 1);
    if (!Number.isFinite(result)) return NaN;
  }
  return combination ? Math.round(result) : result;
}

function gcd(left: number, right: number): number {
  while (right) {
    [left, right] = [right, left % right];
  }
  return left;
}

function commonFactor(name: string, values: (number | undefined)[]): MathValue {
  if (!values.length || !values.every(value => value !== undefined)) return '#VALUE!';
  let result = name === 'GCD' ? 0 : 1;
  for (const item of values) {
    const value = Math.trunc(item);
    if (item < 0 || value >= 2 ** 53) return '#NUM!';
    result = name === 'GCD' ? gcd(result, value) : !value || !result ? 0 : result / gcd(result, value) * value;
    if (result >= 2 ** 53) return '#NUM!';
  }
  return result;
}
