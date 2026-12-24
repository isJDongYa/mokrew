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
import { NumericSum } from '../ast/accumulator.js';
import { convertXlsxUnits } from './formulaUnits.js';
import { evaluateXlsxBessel, xlsxBesselFunctions } from './formulaBessel.js';
type Scalar = number | boolean | string | null | undefined;
type Suffix = 'i' | 'j';
type Coordinates = readonly [real: number, imaginary: number];
type Complex = { coordinates: Coordinates; suffix?: Suffix };

const unsignedDecimal = '(?:\\d+(?:\\.\\d*)?|\\.\\d+)(?:[eE][+-]?\\d+)?';
const decimal = new RegExp(`^[+-]?${unsignedDecimal}$`, 'u');
const imaginary = new RegExp(`^(?:([+-]?${unsignedDecimal})(?=[+-]))?([+-]?)(?:(${unsignedDecimal}))?([ij])$`, 'u');

const radices = {
    BIN: { base: 2, wordSize: 2 ** 10, digits: /^[01]{1,10}$/u },
    OCT: { base: 8, wordSize: 2 ** 30, digits: /^[0-7]{1,10}$/u },
    HEX: { base: 16, wordSize: 2 ** 40, digits: /^[0-9a-f]{1,10}$/iu },
};
type Radix = keyof typeof radices;
type BaseName = Radix | 'DEC';
const radixConversion = /^(BIN|OCT|HEX|DEC)2(BIN|OCT|HEX|DEC)$/u;

function numeric(value: Scalar): number | undefined {
    if (value === null) return 0;
    if (typeof value === 'number') return value;
    if (typeof value === 'string' && decimal.test(value.trim())) {
        const parsed = Number(value);
        if (Number.isFinite(parsed)) return parsed;
    }
    return undefined;
}

function convertRadix(from: BaseName, to: BaseName, values: Scalar[]): number | string {
    if (values.length < 1 || values.length > (to === 'DEC' ? 1 : 2)) return '#VALUE!';
    const [source, width] = values;
    if (source === undefined || typeof source === 'boolean') return '#VALUE!';
    let value: number;
    if (from === 'DEC') {
        const parsed = numeric(source);
        if (parsed === undefined) return '#VALUE!';
        value = Math.trunc(parsed);
    } else {
        const word = String(source ?? 0);
        const { base, wordSize, digits } = radices[from];
        if (!digits.test(word)) return '#NUM!';
        value = Number.parseInt(word, base);
        if (value >= wordSize / 2) value -= wordSize;
    }
    if (to === 'DEC') return value;
    const { base, wordSize } = radices[to];
    if (value < -wordSize / 2 || value >= wordSize / 2) return '#NUM!';
    const places = width === undefined ? undefined : numeric(width);
    if (width !== undefined && places === undefined) return '#VALUE!';
    if (value < 0) return (wordSize + value).toString(base).toUpperCase();
    const digits = value.toString(base).toUpperCase();
    if (places === undefined) return digits;
    const padding = Math.trunc(places);
    return padding < digits.length || padding > 10 ? '#NUM!' : digits.padStart(padding, '0');
}

function parseComplex(input: Scalar): Complex | undefined {
    if (typeof input === 'number' || input === null) return { coordinates: [input ?? 0, 0] };
    if (typeof input !== 'string') return;
    const value = input.trim();
    if (decimal.test(value) && Number.isFinite(Number(value))) return { coordinates: [Number(value) || 0, 0] };
    const match = imaginary.exec(value);
    if (!match) return;
    const [, real, sign, magnitude, suffix] = match;
    const x = real === undefined ? 0 : Number(real) || 0;
    const y = Number(magnitude ?? 1) * (sign === '-' ? -1 : 1) || 0;
    if (Number.isFinite(x) && Number.isFinite(y) && (suffix === 'i' || suffix === 'j')) return { coordinates: [x, y], suffix };
    return undefined;
}

function formatComplex([real, imaginary]: Coordinates, suffix: Suffix = 'i'): string {
    if (!Number.isFinite(real) || !Number.isFinite(imaginary)) return '#NUM!';
    // Excel displays at most 15 significant digits for each coefficient.
    const format = (value: number) => Number(value.toPrecision(15)).toString().toUpperCase();
    if (!imaginary) return format(real);
    const sign = imaginary < 0 ? '-' : real ? '+' : '';
    const magnitude = format(Math.abs(imaginary));
    return (real ? format(real) : '') + sign + (magnitude === '1' ? '' : magnitude) + suffix;
}

function divide([real, imag]: Coordinates, [divisorReal, divisorImag]: Coordinates): Coordinates {
    const scale = Math.max(Math.abs(divisorReal), Math.abs(divisorImag));
    const x = divisorReal / scale;
    const y = divisorImag / scale;
    const denominator = x * x + y * y;
    return [(real / scale * x + imag / scale * y) / denominator, (imag / scale * x - real / scale * y) / denominator];
}

function multiply([a, b]: Coordinates, [c, d]: Coordinates): Coordinates {
    return [a * c - b * d, a * d + b * c];
}

function squareRoot([x, y]: Coordinates): Coordinates {
    if (x===0 && y!==0) {
        const component=Math.sqrt(Math.abs(y))*Math.SQRT1_2;
        return [component,Math.sign(y)*component];
    }
    const scale = Math.max(Math.abs(x), Math.abs(y));
    if (!scale) return [0, 0];
    const root = Math.sqrt(scale) * Math.sqrt((Math.hypot(x / scale, y / scale) + Math.abs(x) / scale) / 2);
    return x >= 0 ? [root, y / root / 2] : [Math.abs(y) / root / 2, y < 0 ? -root : root];
}

// Preserve zeros of Gaussian-integer powers exactly. The polar formula
// introduces a spurious imaginary part even in i² and (-2)³.
function integerPower(base: Coordinates, exponent: number): Coordinates {
    let power = exponent < 0 ? divide([1, 0], base) : base;
    let result: Coordinates = [1, 0];
    for (let n = Math.abs(exponent); n > 0; n = Math.floor(n / 2)) {
        if (n % 2) result = multiply(result, power);
        if (n >= 2) power = multiply(power, power);
    }
    return result;
}

function sumComplex(terms: Complex[]): Coordinates {
    const real = new NumericSum(), imag = new NumericSum();
    for (const {coordinates:[x,y]} of terms) {
        real.add(x);
        imag.add(y);
    }
    return [real.total(), imag.total()];
}

function logMagnitude(x: number, y: number): number {
    const scale = Math.max(Math.abs(x), Math.abs(y));
    return Math.log(scale) + Math.log(Math.hypot(x / scale, y / scale));
}

function polar(radius: number, angle: number): Coordinates {
    return [radius * Math.cos(angle), radius * Math.sin(angle)];
}

function logarithm(x: number, y: number, factor = 1): Coordinates {
    return [logMagnitude(x, y) / factor, Math.atan2(y, x) / factor];
}

const complexSine=([x,y]:Coordinates):Coordinates=>[Math.sin(x)*Math.cosh(y),Math.cos(x)*Math.sinh(y)];
const complexCosine=([x,y]:Coordinates):Coordinates=>[Math.cos(x)*Math.cosh(y),-Math.sin(x)*Math.sinh(y)];
const complexSinh=([x,y]:Coordinates):Coordinates=>[Math.sinh(x)*Math.cos(y),Math.cosh(x)*Math.sin(y)];
const complexCosh=([x,y]:Coordinates):Coordinates=>[Math.cosh(x)*Math.cos(y),Math.sinh(x)*Math.sin(y)];

// Factor out cosh before dividing. The quotient may be finite even if
// both sine and cosine overflow. The reciprocal keeps the decaying tail.
function scaledTrigonometric([x,y]: Coordinates, operation: 'cot'|'tan'|'csc'|'sec'|'csch'|'sech'): Coordinates {
    const hyperbolic = operation === 'csch' || operation === 'sech';
    const angle = hyperbolic ? y : x, growth = hyperbolic ? x : y;
    const s = Math.sin(angle), c = Math.cos(angle), t = Math.tanh(growth);
    const sin: Coordinates = hyperbolic ? [c*t, s] : [s, c*t];
    const cos: Coordinates = hyperbolic ? [c, s*t] : [c, -s*t];
    if (operation === 'tan') return divide(sin, cos);
    if (operation === 'cot') return divide(cos, sin);
    const scale = Math.abs(growth) < 700 ? 1 / Math.cosh(growth) : 2 * Math.exp(-Math.abs(growth));
    return divide([scale,0], operation === 'sec' || operation === 'sech' ? cos : sin);
}

const unaryComplex = new Map<string, ([x, y]: Coordinates) => number | Coordinates>([
    ['IMABS', ([x, y]) => Math.hypot(x, y)], ['IMAGINARY', ([, y]) => y], ['IMREAL', ([x]) => x],
    ['IMARGUMENT', ([x, y]) => !x && !y ? NaN : Math.atan2(y, x)],
    ['IMCONJUGATE', ([x, y]) => [x, -y]], ['IMSQRT', squareRoot], ['IMEXP', ([x, y]) => polar(Math.exp(x), y)],
    ['IMCOS',complexCosine], ['IMSIN',complexSine], ['IMCOSH',complexCosh], ['IMSINH',complexSinh],
    ['IMCOT',z=>scaledTrigonometric(z,'cot')], ['IMTAN',z=>scaledTrigonometric(z,'tan')],
    ['IMSEC',z=>scaledTrigonometric(z,'sec')], ['IMSECH',z=>scaledTrigonometric(z,'sech')],
    ['IMCSC',z=>scaledTrigonometric(z,'csc')], ['IMCSCH',z=>scaledTrigonometric(z,'csch')],
    ['IMLN', ([x, y]) => logarithm(x, y)], ['IMLOG10', ([x, y]) => logarithm(x, y, Math.LN10)],
    ['IMLOG2', ([x, y]) => logarithm(x, y, Math.LN2)],
]);

export const variadicEngineeringFunctions = new Set(['IMPRODUCT', 'IMSUM']);
const binaryComplex = new Map<string, (first: Coordinates, second: Coordinates) => Coordinates>([
    ['IMDIV', divide], ['IMSUB', ([a, b], [c, d]) => [a - c, b - d]],
]);

function isBase(value: string | undefined): value is BaseName {
    return value === 'DEC' || value === 'BIN' || value === 'HEX' || value === 'OCT';
}

function conversion(name: string) {
    const match = radixConversion.exec(name);
    return match && isBase(match[1]) && isBase(match[2]) && match[1] !== match[2] ? [match[1], match[2]] as const : undefined;
}

export function isXlsxEngineeringFunction(name: string): boolean {
    return name === 'CONVERT' || xlsxBesselFunctions.has(name) || name === 'COMPLEX' || name === 'IMPOWER' || unaryComplex.has(name) || binaryComplex.has(name)
        || variadicEngineeringFunctions.has(name) || Boolean(conversion(name));
}

export function evaluateXlsxEngineering(name: string, values: Scalar[]): number | string {
    const bases = conversion(name);
    if (bases) return convertRadix(...bases, values);
    const [first, second, suffix = 'i'] = values;
    if (name === 'CONVERT') {
        const value = numeric(first);
        return values.length !== 3 || value === undefined || typeof second !== 'string' || typeof values[2] !== 'string'
            ? '#VALUE!' : convertXlsxUnits(value, second, values[2]);
    }
    if (xlsxBesselFunctions.has(name)) {
        const x = numeric(first);
        const order = numeric(second);
        if (values.length !== 2 || x === undefined || order === undefined) return '#VALUE!';
        const result = evaluateXlsxBessel(name, x, order);
        return Number.isFinite(result) ? result : '#NUM!';
    }
    if (name === 'COMPLEX') {
        if (values.length < 2 || values.length > 3 || suffix !== 'i' && suffix !== 'j') return '#VALUE!';
        const real = numeric(first);
        const imag = numeric(second);
        return real === undefined || imag === undefined ? '#VALUE!' : formatComplex([real, imag], suffix);
    }
    if (values.some(value => typeof value === 'boolean')) return '#VALUE!';
    if (variadicEngineeringFunctions.has(name)) {
        if (!values.length) return name === 'IMSUM' ? '0' : '1';
        const source = values.map(parseComplex);
        if (!source.every(value => value !== undefined)) return '#NUM!';
        const terms = source;
        const unit = terms.find(value => value.suffix)?.suffix;
        if (terms.some(value => value.suffix && value.suffix !== unit)) return '#VALUE!';
        const coordinates = name === 'IMSUM'
            ? sumComplex(terms)
            : terms.reduce<Coordinates>((current, { coordinates }) => multiply(current, coordinates), [1, 0]);
        return formatComplex(coordinates, unit);
    }
    const unary = unaryComplex.get(name);
    if (values.length !== (unary ? 1 : 2)) return '#VALUE!';
    const left = parseComplex(first);
    if (!left) return '#NUM!';
    if (unary) {
        const result = unary(left.coordinates);
        return typeof result === 'number' ? result : formatComplex(result, left.suffix);
    }
    if (name === 'IMPOWER') {
        const exponent = numeric(second);
        if (exponent === undefined) return '#VALUE!';
        const [real, imag] = left.coordinates;
        if (!real && !imag) return '#NUM!';
        if (Number.isSafeInteger(exponent)) return formatComplex(integerPower(left.coordinates, exponent), left.suffix);
        if (exponent === 0.5) return formatComplex(squareRoot(left.coordinates), left.suffix);
        return formatComplex(polar(Math.exp(exponent * logMagnitude(real, imag)), exponent * Math.atan2(imag, real)), left.suffix);
    }
    const right = parseComplex(second);
    if (!right) return '#NUM!';
    if (left.suffix && right.suffix && left.suffix !== right.suffix) return '#VALUE!';
    const operation=binaryComplex.get(name);
    if (!operation) return '#VALUE!';
    return formatComplex(operation(left.coordinates, right.coordinates), left.suffix ?? right.suffix);
}
