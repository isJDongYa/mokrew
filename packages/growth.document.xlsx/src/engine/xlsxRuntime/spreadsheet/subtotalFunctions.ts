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
// SUBTOTAL and the first eleven AGGREGATE functions use the same one-based
// numbers. The OOXML consolidation names distinguish COUNT from COUNTA.
const functions = [
  ['AVERAGE', 'average'],
  ['COUNT', 'countNums'],
  ['COUNTA', 'count'],
  ['MAX', 'max'],
  ['MIN', 'min'],
  ['PRODUCT', 'product'],
  ['STDEV', 'stdDev'],
  ['STDEVP', 'stdDevp'],
  ['SUM', 'sum'],
  ['VAR', 'var'],
  ['VARP', 'varp'],
] as const;

export const subtotalFunctions = Object.freeze(functions.map(([name, consolidation], index) =>
  Object.freeze({name, consolidation, code: index + 1})));

export function subtotalFunction(name: unknown) {
  const entry = subtotalFunctions.find(item => item.name === name);
  if (!entry) throw new Error('Unsupported aggregate function: ' + String(name));
  return entry;
}
