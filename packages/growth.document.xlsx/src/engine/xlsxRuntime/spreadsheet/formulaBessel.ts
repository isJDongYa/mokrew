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
const eulerGamma = 0.5772156649015329;
export const xlsxBesselFunctions = new Set(['BESSELI', 'BESSELJ', 'BESSELK', 'BESSELY']);

// NIST DLMF 10.2.2 and 10.8.2: power series for J0, J1 and the logarithmic Y terms.
function ordinarySeries(x: number): { j0: number; j1: number; y0: number; y1: number } {
  const quarter = (x / 2) ** 2;
  let term = 1;
  let j0 = 1;
  let j1 = x / 2;
  let harmonic = 0;
  let ySum = 0;
  let yDerivative = 0;
  for (let index = 1; index < 120; index++) {
    term *= -quarter / (index * index);
    j0 += term;
    j1 += (x / 2 / (index + 1)) * term;
    harmonic += 1 / index;
    const yTerm = harmonic * term;
    ySum -= yTerm;
    yDerivative -= 2 * index * yTerm;
    if (Math.abs(term) <= Number.EPSILON * 0.25) break;
  }
  const ln = Math.log(x) - Math.LN2 + eulerGamma;
  return { j0, j1, y0: 2 / Math.PI * (ln * j0 + ySum),
    y1: -2 / Math.PI * ((j0 + yDerivative) / x - ln * j1) };
}

// NIST DLMF 10.17: use the Hankel expansion only when its least term is small.
function ordinaryAsymptotic(x: number, order: number): { j: number; y: number } {
  let even = 1;
  let odd = 0;
  let term = 1;
  let sign = 1;
  for (let index = 1; index < 100; index++) {
    const next = term * ((4 * order ** 2 - (2 * index - 1) ** 2) / (8 * index) / x);
    if (Math.abs(next) > Math.abs(term)) break;
    if (index % 2) {
      odd += sign * next;
      sign = -sign;
    } else even += sign * next;
    term = next;
    if (Math.abs(term) <= Number.EPSILON * 0.25) break;
  }
  // For large x, subtracting π/4 in binary64 loses the entire phase
  // shift. Rotate the already reduced sine/cosine pair for orders 0 and 1.
  const s = Math.sin(x), c = Math.cos(x);
  const cosine = order === 0 ? c + s : s - c;
  const sine = order === 0 ? s - c : -s - c;
  const amplitude = Math.sqrt(1 / Math.PI / x);
  return { j: amplitude * (cosine * even - sine * odd),
    y: amplitude * (sine * even + cosine * odd) };
}

function downwardJ(x: number, order: number, j0: number, j1: number): number {
  // At this scale the second term of the J series is below one ulp.
  // Downward recurrence would overflow even for a representable J₂.
  if (x < 1e-8) {
    let term = x / 2;
    for (let k = 2; term && k <= order; k++) term *= x / (2 * k);
    return term;
  }
  const max = order + Math.ceil(Math.sqrt(48 * order)) + 20;
  let high = 0;
  let current = 1;
  let retained = 0;
  for (let index = max; index > 0; index--) {
    const low = 2 * index / x * current - high;
    high = current;
    current = low;
    if (index - 1 === order) retained = low;
    if (Math.abs(current) > 1e150) {
      current *= 1e-150;
      high *= 1e-150;
      retained *= 1e-150;
    }
  }
  return Math.abs(j0) > Math.abs(j1) ? retained / current * j0 : retained / high * j1;
}

function ordinaryBessel(x: number, order: number, second: boolean): number {
  const { j0, j1, y0, y1 } = x < 13 ? ordinarySeries(x) : (() => {
    const zero = ordinaryAsymptotic(x, 0);
    const one = ordinaryAsymptotic(x, 1);
    return { j0: zero.j, j1: one.j, y0: zero.y, y1: one.y };
  })();
  let prev = second ? y0 : j0;
  let curr = second ? y1 : j1;
  if (order === 0) return prev;
  if (order > 1 && !second && order >= x) return downwardJ(x, order, j0, j1);
  for (let index = 1; index < order; index++) {
    const next = 2 * index / x * curr - prev;
    if (!Number.isFinite(next)) return next;
    [prev, curr] = [curr, next];
  }
  return curr;
}

// Summing around the largest positive term avoids losing a large I value to underflow.
function modifiedFirst(x: number, order: number): number {
  if (x > 210_000) return Infinity;
  const center = Math.floor(x * (x / (Math.hypot(order, x) + order)) / 2);
  const half = x / 2;
  const logHalf = Math.log(x) - Math.LN2;
  let base = 0;
  for (let index = 1; index <= center; index++) base += 2 * logHalf - Math.log(index);
  for (let index = 1; index <= center + order; index++) base += (index <= order ? logHalf : 0) - Math.log(index);
  let sum = 1;
  let term = 1;
  for (let index = center; index > 0; index--) {
    term *= (index / half) * ((index + order) / half);
    sum += term;
    if (term <= sum * Number.EPSILON * 0.25) break;
  }
  term = 1;
  for (let index = center + 1; index < center + 100_000; index++) {
    term *= (half / index) * (half / (index + order));
    sum += term;
    if (term <= sum * Number.EPSILON * 0.25) break;
  }
  return Math.exp(base + Math.log(sum));
}

function integrate(f: (x: number) => number, end: number): number {
  const split = (left: number, right: number, a: number, mid: number, b: number, estimate: number, tolerance: number, depth: number): number => {
    const center = (left + right) / 2;
    const p = f((left + center) / 2);
    const q = f((center + right) / 2);
    const first = (center - left) * (a + 4 * p + mid) / 6;
    const second = (right - center) * (mid + 4 * q + b) / 6;
    const correction = first + second - estimate;
    return depth === 0 || Math.abs(correction) <= 15 * tolerance ? first + second + correction / 15
      : split(left, center, a, p, mid, first, tolerance / 2, depth - 1)
        + split(center, right, mid, q, b, second, tolerance / 2, depth - 1);
  };
  const endValue = f(end);
  const origin = f(0);
  const mid = f(end / 2);
  const estimate = end * (origin + 4 * mid + endValue) / 6;
  return split(0, end, origin, mid, endValue, estimate, Math.max(Math.abs(estimate), 1e-12) * 1e-13, 20);
}

// NIST DLMF 10.32.9: derive K0 and K1 from the scaled real integral and recur.
function modifiedSecond(x: number, order: number): number {
  if (x < 1e-120) return order === 0 ? -Math.log(x) + Math.LN2 - eulerGamma
    : order === 1 ? 1 / x : order === 2 ? 2 / x / x : Infinity;
  const rescale = Math.sqrt(Math.max(1, x));
  const end = Math.acosh(1 + (64 + Math.max(0, -Math.log(x))) / x) * rescale;
  if (!end) return 0;
  const scaled = (t: number) => {
    const s = Math.sinh(t / (2 * rescale));
    return Math.exp(-2 * (x * s) * s);
  };
  let previous = integrate(scaled, end) / rescale;
  if (order === 0) return Math.exp(Math.log(previous) - x);
  let current = integrate(t => scaled(t) * Math.cosh(t / rescale), end) / rescale;
  let exponent = -x;
  for (let index = 1; index < order; index++) {
    if (current > 1e150) {
      current *= 1e-150;
      previous *= 1e-150;
      exponent += Math.log(1e150);
    }
    [previous, current] = [current, previous + 2 * index / x * current];
    if (!Number.isFinite(current)) return current;
  }
  return Math.exp(Math.log(current) + exponent);
}

export function evaluateXlsxBessel(name: string, x: number, order: number): number {
  if (order > 100_000 || order < 0 || !Number.isFinite(x)) return NaN;
  const n = Math.trunc(order);
  const positive = Math.abs(x);
  if (name === 'BESSELK') return x > 0 ? modifiedSecond(x, n) : NaN;
  if (name === 'BESSELY') return x > 0 ? ordinaryBessel(x, n, true) : NaN;
  if (!positive) return n === 0 ? 1 : 0;
  const sign = x < 0 && n % 2 ? -1 : 1;
  return sign * (name === 'BESSELI' ? modifiedFirst(positive, n) : ordinaryBessel(positive, n, false));
}
