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
// SpreadsheetML §18.17.5.4 uses the smaller magnitude for a decimal exactly
// halfway between two binary64 values. JS Number rounds ties to even.
const bits = new DataView(new ArrayBuffer(8));
const fraction = 1n << 52n;
const maxInteger = BigInt(Number.MAX_VALUE);
const decimal = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/u;

export function parseXlsxNumberLiteral(source: string): number {
    const text = source.trim();
    if (!decimal.test(text)) return NaN;
    const value = Number(text);
    const magnitude = Math.abs(value);
    if (!Number.isFinite(value) || !magnitude || text.length < 16 && magnitude < 2 ** 52) return value;
    bits.setFloat64(0, magnitude);
    const candidate = bits.getBigUint64(0);
    if (candidate % 2n && magnitude !== Number.MAX_VALUE) return value;
    const [mantissa, exponent] = text.replace(/^[+-]/u, '').split(/[Ee]/u);
    if (!mantissa) return NaN;
    const dot = mantissa.indexOf('.');
    const digits = mantissa.replace('.', '').replace(/^0+/u, '');
    const power = Number(exponent ?? 0) - (dot < 0 ? 0 : mantissa.length - dot - 1);
    // Compare before rounding, including inputs just outside MAX_VALUE that
    // JS would round back down to the finite limit.
    if (magnitude === Number.MAX_VALUE) {
        const units = digits.slice(0, 309).padEnd(309, '0');
        if (BigInt(units) > maxInteger || BigInt(units) === maxInteger && /[1-9]/u.test(digits.slice(309)))
            return value < 0 ? -Infinity : Infinity;
        return value;
    }
    let length = digits.length;
    while (length && digits[length - 1] === '0') length--;
    const scale = power + digits.length - length;
    // An exact binary64 midpoint has at most 1075 fractional digits.
    // Discard longer candidates without a BigInt proportional to their size.
    if (scale < -1075 || scale > 309 || length > 1384 || length < 16 && scale <= 0) return value;
    const previous = candidate - 1n;
    const field = Number(previous >> 52n);
    const significand = (previous & (fraction - 1n)) + (field ? fraction : 0n);
    const powerOfTwo = Math.max(field, 1) - 1076;
    // The lower neighbor plus half its next step. Taking the exponent
    // from the lower neighbor also handles the change of spacing at 2^n.
    const midpoint = (2n * significand + 1n) << BigInt(Math.max(0, powerOfTwo));
    const input = BigInt(digits.slice(0, length)) << BigInt(Math.max(0, -powerOfTwo));
    if (input * 10n ** BigInt(Math.max(0, scale)) !== midpoint * 10n ** BigInt(Math.max(0, -scale))) return value;
    bits.setBigUint64(0, previous);
    return Math.sign(value) * bits.getFloat64(0);
}

export function serializeXlsxNumberLiteral(value: number): string {
    if (!Number.isFinite(value)) throw new RangeError('XLSX cell number must be finite');
    const text = String(value);
    // The shortest JS spelling can be a tie whose even neighbor is above it.
    return Math.abs(value) >= 2 ** 52 && parseXlsxNumberLiteral(text) !== value ? BigInt(value).toString() : text;
}
