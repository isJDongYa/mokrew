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
// A bare sequence beyond normal decimal display precision may identify a record.
// Do not infer a number from it unless the destination already carries numeric intent.
export function longDigitString(value: string): boolean {
  return /^\d{16,}$/u.test(value);
}

export function numericTarget(kind: unknown, format: unknown): boolean {
  return kind === 'number' || kind === 'date'
    || typeof format === 'string' && format !== '' && format !== '@' && format.toLowerCase() !== 'general';
}
