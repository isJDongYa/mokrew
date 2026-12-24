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
// Slide IDs, shape IDs and OPC part paths are authored keys and may shadow Object properties.
export function pptxDictionary<T>(): Record<string, T> {
  const values: Record<string, T> = {};
  Reflect.setPrototypeOf(values, null);
  return values;
}

export { omitUndefined as compactPptxFields } from '@mokrew/contracts/field-values';
