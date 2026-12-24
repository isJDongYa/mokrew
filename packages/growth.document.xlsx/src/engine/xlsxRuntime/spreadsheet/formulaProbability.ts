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
import { betaQuantile, betaTails, erf, erfc, gammaQuantile, gammaTails, gaussianDensity, gaussianQuantile, gaussianTails,
    logBeta, logBetaKernel, logGamma, logGammaKernel, positiveQuantile } from './distributionMath.js';

type Distribution = {
    required: number;
    defaults: number[];
    calculate: (...values: number[]) => number;
};

const functions = new Map<string, Distribution>();
function define(names: string, required: number, calculate: (...values: number[]) => number, defaults: number[] = []): void {
    for (const name of names.split(' ')) functions.set(name, { required, defaults, calculate });
}

const validProbability = (value: number) => value >= 0 && value <= 1;
const interiorProbability = (value: number) => value > 0 && value < 1;
const validCount = (value: number) => Number.isSafeInteger(value) && value >= 0;
const validDegrees = (value: number) => value >= 1 && value < 10_000_000_000;
const normalDistance = (x: number, mean: number, deviation: number) =>
    Number.isFinite(x - mean) ? (x - mean) / deviation : x / deviation - mean / deviation;

function betaDistribution(x: number, a: number, b: number, cumulative: number, lo: number, hi: number): number {
    if (!(a > 0 && b > 0 && lo < hi && x >= lo && x <= hi)) return NaN;
    const scale = Number.isFinite(hi - lo) ? 1 : Math.max(Math.abs(lo), Math.abs(hi));
    const width = hi / scale - lo / scale;
    const q = (hi / scale - x / scale) / width;
    const t = (x / scale - lo / scale) / width;
    if (cumulative) return betaTails(t, q, a, b)[0];
    if (x === lo) return a > 1 ? 0 : a === 1 ? b / width / scale : NaN;
    if (x === hi) return b > 1 ? 0 : b === 1 ? a / width / scale : NaN;
    return Math.exp(logBetaKernel(t, q, a, b) - Math.log(t) - Math.log(q) - Math.log(width) - Math.log(scale));
}

function gammaDistribution(x: number, a: number, scale: number, cumulative: number): number {
    if (x < 0 || a <= 0 || scale <= 0) return NaN;
    if (cumulative) return gammaTails(x / scale, a)[0];
    if (!x) return a > 1 ? 0 : a === 1 ? 1 / scale : NaN;
    const scaled = x / scale;
    if (scaled === Infinity) return 0;
    if (scaled === 0) return Math.exp((a - 1) * (Math.log(x) - Math.log(scale)) - Math.log(scale) - logGamma(a));
    return Math.exp(logGammaKernel(scaled, a) - Math.log(x));
}

function normalDistribution(x: number, mean: number, deviation: number, cumulative: number): number {
    if (deviation <= 0) return NaN;
    const z = normalDistance(x, mean, deviation);
    return cumulative ? gaussianTails(z)[0] : gaussianDensity(z) / deviation;
}

function binomialTail(k: number, n: number, p: number): number {
    return k === n ? 1 : betaTails(1 - p, p, n - k, k + 1)[0];
}

function binomialDistribution(successes: number, trials: number, p: number, cumulative: number): number {
    const k = Math.trunc(successes);
    const n = Math.trunc(trials);
    if (!validCount(k) || !validCount(n) || k > n || !validProbability(p)) return NaN;
    if (cumulative) return binomialTail(k, n, p);
    if (p === 0) return Number(k === 0);
    if (p === 1) return Number(k === n);
    return Math.exp(logBetaKernel(p, 1 - p, k + 1, n - k + 1) - Math.log(n + 1) - Math.log(p) - Math.log1p(-p));
}

function inverseBinomial(trials: number, p: number, confidence: number): number {
    const n = Math.trunc(trials);
    if (!validCount(n) || !interiorProbability(p) || !interiorProbability(confidence)) return NaN;
    let lo = 0;
    let hi = n;
    while (lo < hi) {
        const mid = lo + Math.floor((hi - lo) / 2);
        // Near one a rounded CDF can erase the entire upper tail.
        // Compare the smaller probability directly on both sides of 1/2.
        const upper = confidence > .5;
        const target = upper ? 1 - confidence : confidence;
        const probability = betaTails(1-p,p,n-mid,mid+1)[upper ? 1 : 0];
        if (Number.isNaN(probability)) return NaN;
        const gap = upper ? probability-target : target-probability;
        if (gap > target * 8 * Number.EPSILON) lo = mid + 1;
        else hi = mid;
    }
    return lo;
}

function negativeBinomial(failures: number, successes: number, p: number, cumulative: number): number {
    const count = Math.trunc(failures);
    const required = Math.trunc(successes);
    if (!validCount(count) || !validCount(required) || required < 1 || !validProbability(p)) return NaN;
    if (cumulative) return betaTails(p, 1 - p, required, count + 1)[0];
    if (p === 0) return 0;
    if (p === 1) return Number(count === 0);
    return Math.exp(logBetaKernel(p, 1 - p, required, count + 1) - Math.log(required + count) - Math.log1p(-p));
}

function logChoose(n: number, k: number): number {
    return k === 0 || k === n ? 0 : -logBeta(k + 1, n - k + 1) - Math.log(n + 1);
}

function hypergeometric(sampleSuccesses: number, sample: number, populationSuccesses: number, population: number, cumulative: number): number {
    const k = Math.trunc(sampleSuccesses);
    const n = Math.trunc(sample);
    const available = Math.trunc(populationSuccesses);
    const all = Math.trunc(population);
    if (![k, n, available, all].every(validCount) || n < 1 || n > all || available < 1 || available > all) return NaN;
    const lo = Math.max(0, n + available - all);
    const hi = Math.min(n, available);
    if (k < lo || k > hi) return NaN;
    const mass = (value: number) => Math.exp(logChoose(available, value) + logChoose(all - available, n - value) - logChoose(all, n));
    if (!cumulative) return Math.min(1, mass(k));
    if (k === hi) return 1;
    const lower = k < (n + 1) * (available + 1) / (all + 2);
    let index = lower ? k : k + 1;
    let probability = mass(index);
    let total = probability;
    for (let terms = 0; lower ? index > lo : index < hi; terms++) {
        if (terms === 1_000_000) return NaN;
        if (lower) {
            probability *= index / (available - index + 1) * ((all - available - n + index) / (n - index + 1));
            index--;
        } else {
            probability *= (available - index) / (index + 1) * ((n - index) / (all - available - n + index + 1));
            index++;
        }
        const next = total + probability;
        if (next === total) break;
        total = next;
    }
    return lower ? Math.min(1, total) : Math.max(0, 1 - total);
}

function fWeights(x: number, first: number, second: number): readonly [number, number] {
    const ratio = x * (first / second);
    if (ratio <= 1) return [ratio / (1 + ratio), 1 / (1 + ratio)];
    const inverse = (second / first) / x;
    return [1 / (1 + inverse), inverse / (1 + inverse)];
}

export function fTails(x: number, first: number, second: number) {
    const [left, right] = fWeights(x, first, second);
    return betaTails(left, right, first / 2, second / 2);
}

export function tTails(x: number, degrees: number) {
    // For very large df the beta argument rounds to one. The leading
    // correction to the normal survival function remains representable.
    if (degrees >= 1e10) {
        const z = Math.abs(x);
        if (z > 40) return x < 0 ? [0,1] as const : [1,0] as const;
        const tail = gaussianTails(z)[1] + gaussianDensity(z)*z*(1+z*z)/(4*degrees);
        return x < 0 ? [tail,1-tail] as const : [1-tail,tail] as const;
    }
    const root = Math.abs(x) / Math.sqrt(degrees);
    const ratio = root > 1 ? (1 / root) ** 2 : root * root;
    const current = root > 1 ? ratio / (1 + ratio) : 1 / (1 + ratio);
    const other = root > 1 ? 1 / (1 + ratio) : ratio / (1 + ratio);
    const tail = degrees === 1 && root > 1 ? Math.atan(1 / root) / Math.PI : betaTails(current, other, degrees / 2, .5)[0] / 2;
    return x < 0 ? [tail, 1 - tail] as const : [1 - tail, tail] as const;
}

function tailQuantile(p: number, distribution: (x: number) => readonly [number, number], reverse: boolean, initial: number): number {
    const smaller = p <= .5;
    const side = smaller === reverse ? 1 : 0;
    return positiveQuantile(x => distribution(x)[side], smaller ? p : 1 - p, side === 0, initial);
}

function chiDistribution(x: number, df: number, cumulative: number, right: boolean): number {
    const degrees = Math.trunc(df);
    if (x < 0 || degrees < 1 || degrees > 1e10) return NaN;
    if (right) return gammaTails(x / 2, degrees / 2)[1];
    return gammaDistribution(x, degrees / 2, 2, cumulative);
}

function chiInverse(p: number, df: number, right: boolean): number {
    const degrees = Math.trunc(df);
    if (!validProbability(p) || degrees < 1 || (!right && degrees > 1e10) || p === Number(!right)) return NaN;
    if (p === Number(right)) return 0;
    return tailQuantile(p, x => gammaTails(x / 2, degrees / 2), right, degrees);
}

function fisherDistribution(x: number, df1: number, df2: number, cumulative: number, right: boolean): number {
    const first = Math.trunc(df1);
    const second = Math.trunc(df2);
    if (x < 0 || first < 1 || second < 1) return NaN;
    if (cumulative || right) return fTails(x, first, second)[Number(right) as 0 | 1];
    if (!x) return first === 2 ? 1 : first > 2 ? 0 : NaN;
    const [current, other] = fWeights(x, first, second);
    return Math.exp(logBetaKernel(current, other, first / 2, second / 2) - Math.log(x));
}

function fisherInverse(p: number, df1: number, df2: number, right: boolean): number {
    const first = Math.trunc(df1);
    const second = Math.trunc(df2);
    if (!validProbability(p) || first < 1 || second < 1 || (right && second >= 1e10) || p === Number(!right)) return NaN;
    return p === Number(right) ? 0 : tailQuantile(p, x => fTails(x, first, second), right, 1);
}

function studentInverse(p: number, df: number, twoTails: boolean): number {
    const degrees = Math.trunc(df);
    if (degrees < 1 || !(twoTails ? p > 0 && p <= 1 : interiorProbability(p))) return NaN;
    if (p === (twoTails ? 1 : .5)) return 0;
    const probability = twoTails ? p : Math.min(p, 1 - p);
    const value = positiveQuantile(x => tTails(x, degrees)[1] * (twoTails ? 2 : 1), probability, false, 1);
    return twoTails || p > .5 ? value : -value;
}

define('BETADIST', 3, (x, a, b, lo, hi) => betaDistribution(x, a, b, 1, lo, hi), [0, 1]);
define('BETA.DIST', 4, betaDistribution, [0, 1]);
function inverseBeta(p: number, a: number, b: number, lo: number, hi: number): number {
    if (!(p > 0 && p <= 1 && a > 0 && b > 0 && lo < hi)) return NaN;
    const fraction = betaQuantile(p, a, b);
    const width = hi - lo;
    return Number.isFinite(width) ? lo + width * fraction : (1 - fraction) * lo + fraction * hi;
}
define('BETAINV', 3, (p, a, b, lo, hi) => p < 1 ? inverseBeta(p, a, b, lo, hi) : NaN, [0, 1]);
define('BETA.INV', 3, inverseBeta, [0, 1]);
define('BINOM.DIST.RANGE',3,(trials,p,lo,hi)=>{
    const n=Math.trunc(trials), a=Math.trunc(lo), b=Number.isNaN(hi)?a:Math.trunc(hi);
    if(!validCount(n)||!validCount(a)||!validCount(b)||a>b||b>n||!validProbability(p))return NaN;
    if(a===b)return binomialDistribution(a,n,p,0);
    if(a>n*p) return binomialTail(n-a,n,1-p)-(b===n?0:binomialTail(n-b-1,n,1-p));
    return binomialTail(b,n,p)-(a===0?0:binomialTail(a-1,n,p));
},[NaN]);
define('CONFIDENCE.T',3,(alpha,sd,size)=>{
    const n=Math.trunc(size);
    return interiorProbability(alpha)&&sd>0&&n>=2 ? studentInverse(alpha,n-1,true)*sd/Math.sqrt(n) : NaN;
});
define('GAUSS',1,x=>erf(x/Math.SQRT2)/2);
define('PHI',1,gaussianDensity);
define('GAMMA',1,x=>x>0 ? Math.exp(logGamma(x)) : Number.isInteger(x)?NaN:
    Math.PI/(Math.sin(Math.PI*x)*Math.exp(logGamma(1-x))));
define('PERMUTATIONA', 2, (n, k) => {
    n = Math.trunc(n);
    k = Math.trunc(k);
    return n < 0 || k < 0 || (!n && k > 0) ? NaN : n ** k;
});
define('COMBINA',2,(n,k)=>{
    if(n<0||k<0)return NaN;
    n=Math.trunc(n);
    k=Math.trunc(k);
    if(!n)return k?NaN:1;
    const r=Math.min(k,n-1);
    let result=1;
    for(let i=1;i<=r;i++){
        result*=1+(n+k-1-r)/i;
        if(!Number.isFinite(result))return NaN;
    }
    return Math.round(result);
});
define('BINOMDIST BINOM.DIST', 4, binomialDistribution);
define('BINOM.INV CRITBINOM', 3, inverseBinomial);
define('GAMMADIST GAMMA.DIST', 4, gammaDistribution);
define('GAMMAINV GAMMA.INV', 3, (p, a, scale) => p >= 0 && p < 1 && a > 0 && scale > 0 ? scale * gammaQuantile(p, a) : NaN);
define('GAMMALN GAMMALN.PRECISE', 1, x => x > 0 ? logGamma(x) : NaN);
define('CHIDIST CHISQ.DIST.RT', 2, (x, df) => chiDistribution(x, df, 1, true));
define('CHISQ.DIST', 3, (x, df, cumulative) => chiDistribution(x, df, cumulative, false));
// P1 §18.17.7.37 excludes 10^10 for CHIINV. The newer right-tail
// inverse only requires positive degrees of freedom.
define('CHIINV', 2, (p, df) => validDegrees(Math.trunc(df)) ? chiInverse(p, df, true) : NaN);
define('CHISQ.INV.RT', 2, (p, df) => chiInverse(p, df, true));
define('CHISQ.INV', 2, (p, df) => chiInverse(p, df, false));
// P1 limits both legacy degrees. The modern F functions only retain an
// upper bound on denominator degrees for the inverse right tail.
define('FDIST', 3, (x, first, second) => validDegrees(Math.trunc(first)) && validDegrees(Math.trunc(second))
    ? fisherDistribution(x, first, second, 1, true) : NaN);
define('F.DIST.RT', 3, (x, first, second) => fisherDistribution(x, first, second, 1, true));
define('F.DIST', 4, (x, first, second, cumulative) => fisherDistribution(x, first, second, cumulative, false));
define('FINV', 3, (p, first, second) => validDegrees(Math.trunc(first)) ? fisherInverse(p, first, second, true) : NaN);
define('F.INV.RT', 3, (p, first, second) => fisherInverse(p, first, second, true));
define('F.INV', 3, (p, first, second) => fisherInverse(p, first, second, false));
define('HYPGEOMDIST', 4, (k, n, available, all) => hypergeometric(k, n, available, all, 0));
define('HYPGEOM.DIST', 5, hypergeometric);
define('NEGBINOMDIST', 3, (failures, successes, p) => interiorProbability(p) ? negativeBinomial(failures, successes, p, 0) : NaN);
define('NEGBINOM.DIST', 4, negativeBinomial);
define('POISSON POISSON.DIST', 3, (value, mean, cumulative) => {
    const count = Math.trunc(value);
    if (!validCount(count) || mean < 0) return NaN;
    if (cumulative) return gammaTails(mean, count + 1)[1];
    return mean ? Math.exp(logGammaKernel(mean, count + 1) - Math.log(mean)) : Number(!count);
});
define('EXPONDIST EXPON.DIST', 3, (x, rate, cumulative) => x >= 0 && rate > 0
    ? cumulative ? -Math.expm1(-rate * x) : rate * Math.exp(-rate * x) : NaN);
define('WEIBULL WEIBULL.DIST', 4, (x, shape, scale, cumulative) => {
    if (x < 0 || shape <= 0 || scale <= 0) return NaN;
    if (!x) return cumulative || shape > 1 ? 0 : shape === 1 ? 1 / scale : NaN;
    const exponent = shape * (Math.log(x) - Math.log(scale));
    const power = Math.exp(exponent);
    if (power === Infinity) return Number(Boolean(cumulative));
    return cumulative ? -Math.expm1(-power) : Math.exp(Math.log(shape) + exponent - Math.log(x) - power);
});
define('NORMDIST NORM.DIST', 4, normalDistribution);
define('NORMSDIST', 1, z => gaussianTails(z)[0]);
define('NORM.S.DIST', 2, (z, cumulative) => cumulative ? gaussianTails(z)[0] : gaussianDensity(z));
define('NORMINV NORM.INV', 3, (p, mean, deviation) => interiorProbability(p) && deviation > 0 ? mean + deviation * gaussianQuantile(p) : NaN);
define('NORMSINV NORM.S.INV', 1, p => interiorProbability(p) ? gaussianQuantile(p) : NaN);
define('LOGNORMDIST', 3, (x, mean, deviation) => x > 0 ? normalDistribution(Math.log(x), mean, deviation, 1) : NaN);
define('LOGNORM.DIST', 4, (x, mean, deviation, cumulative) => x > 0
    ? normalDistribution(Math.log(x), mean, deviation, cumulative) / (cumulative ? 1 : x) : NaN);
define('LOGINV LOGNORM.INV', 3, (p, mean, deviation) => interiorProbability(p) && deviation > 0 ? Math.exp(mean + deviation * gaussianQuantile(p)) : NaN);
define('TDIST', 3, (x, df, tails) => {
    const count = Math.trunc(tails), degrees = Math.trunc(df);
    return x >= 0 && degrees >= 1 && (count === 1 || count === 2) ? count * tTails(x,degrees)[1] : NaN;
});
define('T.DIST.RT', 2, (x, df) => Math.trunc(df) >= 1 ? tTails(x, Math.trunc(df))[1] : NaN);
define('T.DIST.2T', 2, (x, df) => x >= 0 && Math.trunc(df) >= 1 ? 2 * tTails(x, Math.trunc(df))[1] : NaN);
define('T.DIST', 3, (x, df, cumulative) => {
    const degrees = Math.trunc(df);
    if (degrees < 1) return NaN;
    if (cumulative) return tTails(x, degrees)[0];
    const root = Math.abs(x) / Math.sqrt(degrees);
    return Math.exp(-logBeta(degrees / 2, .5) - Math.log(degrees) / 2 - (degrees + 1) / 2 * Math.log1p(root * root));
});
define('TINV T.INV.2T', 2, (p, df) => studentInverse(p, df, true));
define('T.INV', 2, (p, df) => studentInverse(p, df, false));
define('CONFIDENCE CONFIDENCE.NORM', 3, (alpha, deviation, sample) => interiorProbability(alpha) && deviation > 0 && sample >= 1
    ? -gaussianQuantile(alpha / 2) * (deviation / Math.sqrt(Math.trunc(sample))) : NaN);
define('ERF', 1, (low, high) => {
    if (Number.isNaN(high)) return erf(low);
    if (low > .5 && high > .5) return erfc(low) - erfc(high);
    if (low < -.5 && high < -.5) return erfc(-high) - erfc(-low);
    return erf(high) - erf(low);
}, [NaN]);
define('ERF.PRECISE', 1, erf);
define('ERFC ERFC.PRECISE', 1, erfc);

export function isProbabilityFunction(name: string): boolean { return functions.has(name); }

export function evaluateProbabilityFunction(name: string, values: (number | undefined)[]): number | '#VALUE!' | '#NUM!' | '#DIV/0!' {
    const spec = functions.get(name);
    if (!spec) return '#VALUE!';
    if (values.length < spec.required || values.length > spec.required + spec.defaults.length) return '#VALUE!';
    const required = values.slice(0, spec.required);
    if (!required.every(value => value !== undefined)) return '#VALUE!';
    if (name==='CONFIDENCE.T' && interiorProbability(itemAt(required, 0)) && itemAt(required, 1)>0 && Math.trunc(itemAt(required, 2))===1)
        return '#DIV/0!';
    const optional = spec.defaults.map((fallback, index) => values[spec.required + index] ?? fallback);
    const value = spec.calculate(...required, ...optional);
    return Number.isFinite(value) ? value : '#NUM!';
}
