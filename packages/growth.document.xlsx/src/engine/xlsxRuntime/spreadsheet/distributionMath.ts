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
type Tails = readonly [lower: number, upper: number];

const logSqrtTwoPi = Math.log(2 * Math.PI) / 2;
const lanczos = [676.5203681218851, -1259.1392167224028, 771.3234287776531, -176.6150291621406,
    12.507343278686905, -0.13857109526572012, 9.984369578019572e-6, 1.5056327351493116e-7];
const epsilon = 8 * Number.EPSILON;
const minDenominator = 1e-300;
const maxTerms = 10_000;

function stirlingError(x: number): number {
    const inverse = 1 / x;
    const square = inverse * inverse;
    return inverse * (1 / 12 + square * (-1 / 360 + square * (1 / 1260
        + square * (-1 / 1680 + square * (1 / 1188 + square * (-691 / 360360))))));
}

export function logGamma(x: number): number {
    if (x === 1 || x === 2) return 0;
    if (x < .5) return logGamma(1 + x) - Math.log(x);
    if (x >= 16) return (x - .5) * Math.log(x) - x + logSqrtTwoPi + stirlingError(x);
    const z = x - 1;
    const shifted = z + 7.5;
    const sum = lanczos.reduce((total, term, index) => total + term / (z + index + 1), 0.9999999999998099);
    return (z + .5) * Math.log(shifted) - shifted + logSqrtTwoPi + Math.log(sum);
}

function logOnePlusRatio(top: number, bottom: number): number {
    const ratio = top / bottom;
    return Number.isFinite(ratio) ? Math.log1p(ratio) : Math.log(top) - Math.log(bottom);
}

function logBetaNormalization(a: number, b: number): number {
    return logSqrtTwoPi - .5 * (Math.log(a) - logOnePlusRatio(a, b))
        + stirlingError(a) + stirlingError(b) - stirlingError(a + b);
}

export function logBeta(a: number, b: number): number {
    let offset = 0;
    while (a < 16) { offset += logOnePlusRatio(b, a); a++; }
    while (b < 16) { offset += logOnePlusRatio(a, b); b++; }
    return offset + logBetaNormalization(a, b) - a * logOnePlusRatio(b, a) - b * logOnePlusRatio(a, b);
}

function logOnePlusMinusArgument(value: number): number {
    if (Math.abs(value) > .125) return Math.log1p(value) - value;
    let term = -value * value / 2;
    let total = term;
    for (let index = 3; index <= 32; index++) {
        term *= -value * (index - 1) / index;
        total += term;
        if (Math.abs(term) <= Math.abs(total) * epsilon) break;
    }
    return total;
}

// Log of x^a (1-x)^b / B(a,b). Near the mean the two first-order terms cancel.
export function logBetaKernel(x: number, complement: number, a: number, b: number): number {
    if (a >= 16 && b >= 16 && Number.isFinite(a + b)) {
        const mean = a / (a + b);
        const other = b / (a + b);
        const change = mean <= other ? x - mean : other - complement;
        if (Math.abs(change) < Math.min(mean, other) / 2) {
            return a * logOnePlusMinusArgument(change / mean) + b * logOnePlusMinusArgument(-change / other)
                - logBetaNormalization(a, b);
        }
    }
    const logX = x > .5 ? Math.log1p(-complement) : Math.log(x);
    const logOther = complement > .5 ? Math.log1p(-x) : Math.log(complement);
    return a * logX + b * logOther - logBeta(a, b);
}

function avoidZero(value: number): number {
    return Math.abs(value) < minDenominator ? (value < 0 ? -minDenominator : minDenominator) : value;
}

// Modified Lentz evaluation of a generalized continued fraction.
function fraction(initial: number, coefficients: (index: number) => readonly [number, number]): number {
    let result = avoidZero(initial);
    let c = result;
    let d = 0;
    for (let index = 1; index <= maxTerms; index++) {
        const [num, den] = coefficients(index);
        d = 1 / avoidZero(den + num * d);
        c = avoidZero(den + num / c);
        const factor = c * d;
        result *= factor;
        if (Math.abs(factor - 1) <= epsilon) return result;
    }
    return NaN;
}

function smallBeta(x: number, other: number, a: number, b: number): number {
    const denominator = fraction(1, index => {
        const k = Math.floor(index / 2);
        const step = a + 2 * k;
        return index % 2 ? [-(a + k) / step * ((a + b + k) / (step + 1)) * x, 1]
            : [k / step * ((b - k) / (step - 1)) * x, 1];
    });
    return Math.exp(logBetaKernel(x, other, a, b) - Math.log(a) - Math.log(denominator));
}

export function betaTails(x: number, other: number, a: number, b: number): Tails {
    if (x === 0) return [0, 1];
    if (other === 0) return [1, 0];
    if (x === .5 && a === b) return [.5, .5];
    if (a === 1 && b === 1) return [x, other];
    if (a === 1) {
        const exponent = b * (other > .5 ? Math.log1p(-x) : Math.log(other));
        return [-Math.expm1(exponent), Math.exp(exponent)];
    }
    if (b === 1) {
        const exponent = a * (x > .5 ? Math.log1p(-other) : Math.log(x));
        return [Math.exp(exponent), -Math.expm1(exponent)];
    }
    if (x < (a + 1) / (a + b + 2)) {
        const lower = Math.min(1, smallBeta(x, other, a, b));
        return [lower, 1 - lower];
    }
    const upper = Math.min(1, smallBeta(other, x, b, a));
    return [1 - upper, upper];
}

// Log of x^a exp(-x) / Gamma(a), using a deviance form near the mean.
export function logGammaKernel(x: number, a: number): number {
    if (a >= 16 && Math.abs(x - a) < a / 2) {
        return a * logOnePlusMinusArgument((x - a) / a) + Math.log(a) / 2 - logSqrtTwoPi - stirlingError(a);
    }
    return a * Math.log(x) - x - logGamma(a);
}

export function gammaTails(x: number, a: number): Tails {
    if (x === 0) return [0, 1];
    if (x === Infinity) return [1, 0];
    if (a >= 1_000_000 && Math.abs(x - a) < a / 2) {
        // Temme expansion near the large-shape transition (DLMF 8.12).
        const shift = (x - a) / a;
        const eta = Math.sign(shift) * Math.sqrt(-2 * logOnePlusMinusArgument(shift));
        const c0 = Math.abs(shift) < .001 ? -1 / 3 + shift / 12 - 23 * shift * shift / 540 : 1 / shift - 1 / eta;
        const z = eta * Math.sqrt(a);
        const correction = gaussianDensity(z) * (c0 - 1 / (540 * a)) / Math.sqrt(a);
        const tails = gaussianTails(z);
        if (z < 0) {
            const lower = Math.min(1, Math.max(0, tails[0] - correction));
            return [lower, 1 - lower];
        }
        const upper = Math.min(1, Math.max(0, tails[1] + correction));
        return [1 - upper, upper];
    }
    const kernel = logGammaKernel(x, a);
    if (x < a + 1) {
        let term = 1;
        let total = 1;
        for (let index = 1; index <= maxTerms; index++) {
            term *= x / (a + index);
            total += term;
            if (term <= total * epsilon) {
                const lower = Math.min(1, Math.exp(kernel + Math.log(total) - Math.log(a)));
                return [lower, 1 - lower];
            }
        }
        return [NaN, NaN];
    }
    const denominator = fraction(x + 1 - a, index => [index * (a - index), x + 2 * index + 1 - a]);
    const upper = Math.min(1, Math.exp(kernel - Math.log(denominator)));
    return [1 - upper, upper];
}

export function gaussianTails(z: number): Tails {
    if (z === 0) return [.5, .5];
    const tail = .5 * gammaTails(.5 * z * z, .5)[1];
    return z < 0 ? [tail, 1 - tail] : [1 - tail, tail];
}

export function gaussianDensity(z: number): number {
    return Math.exp(-.5 * z * z - logSqrtTwoPi);
}

export function erf(x: number): number {
    return Math.sign(x) * gammaTails(x * x, .5)[0];
}

export function erfc(x: number): number {
    const complement = gammaTails(x * x, .5)[1];
    return x < 0 ? 2 - complement : complement;
}

// Solves for the smallest value crossing the target; compare the smaller tail directly.
export function positiveQuantile(check: (x: number) => number, target: number, increasing: boolean, high: number, bounded = false): number {
    let low = 0;
    const below = (value: number) => increasing ? value < target : value > target;
    let edge = check(high);
    while (!bounded && below(edge) && high < Number.MAX_VALUE) {
        low = high;
        high = Math.min(Number.MAX_VALUE, 2 * high);
        edge = check(high);
    }
    if (Number.isNaN(edge) || below(edge)) return NaN;
    for (let attempt = 0; attempt < 1075; attempt++) {
        const center = low + (high - low) / 2;
        if (center === low || center === high) break;
        const tail = check(center);
        if (Number.isNaN(tail)) return NaN;
        if (below(tail)) low = center;
        else high = center;
    }
    return low + (high - low) / 2;
}

export function gaussianQuantile(p: number): number {
    if (p === .5) return 0;
    const radians = positiveQuantile(z => gaussianTails(z)[1], Math.min(p, 1 - p), false, 40, true);
    return p < .5 ? -radians : radians;
}

export function betaQuantile(p: number, a: number, b: number): number {
    if (p === 0 || p === 1) return p;
    const reflected = p > .5;
    const root = positiveQuantile(x => betaTails(x, 1 - x, reflected ? b : a, reflected ? a : b)[0],
        reflected ? 1 - p : p, true, 1, true);
    return reflected ? 1 - root : root;
}

export function gammaQuantile(p: number, a: number): number {
    if (!p) return 0;
    const tail = p > .5 ? 1 : 0;
    return positiveQuantile(x => gammaTails(x, a)[tail], tail ? 1 - p : p, !tail, Math.max(1, a));
}
