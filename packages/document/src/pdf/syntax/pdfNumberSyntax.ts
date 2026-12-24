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
export function serializePdfNumber(value: number) {
    if (!Number.isFinite(value)) throw new RangeError('PDF numbers must be finite');
    const source = String(value);
    const exponentIndex = source.indexOf('e');
    if (exponentIndex === -1) return source;
    const mantissa = source.slice(0, exponentIndex);
    const power = Number(source.slice(exponentIndex + 1));
    const negative = mantissa[0] === '-';
    const unsigned = negative ? mantissa.slice(1) : mantissa;
    const [integer = '', fraction = ''] = unsigned.split('.');
    const digits = integer + fraction;
    const pivot = integer.length + power;
    const magnitude = pivot <= 0 ? '0.' + '0'.repeat(-pivot) + digits
        : pivot >= digits.length ? digits + '0'.repeat(pivot - digits.length)
            : digits.slice(0,pivot) + '.' + digits.slice(pivot);
    return (negative ? '-' : '') + magnitude;
}
