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
const limit = 31;
const forbidden = /[\u0000\u0003\\/*?:\[\]]/u;

export function worksheetNameIssue(name: string): 'empty' | 'length' | 'characters' | undefined {
  if (!name) return 'empty';
  if (Array.from(name).length > limit) return 'length';
  if (forbidden.test(name) || name.startsWith("'") || name.endsWith("'")) return 'characters';
  return undefined;
}

// Reserve space for the suffix in code points, never splitting a non-BMP character.
export function availableWorksheetName(base: string, taken: ReadonlySet<string>, style: 'copy' | 'query' = 'copy'): string {
  const letters = Array.from(base);
  for (let n = 1; ; n++) {
    const suffix = n === 1 ? '' : style === 'query' ? '_' + n : ' (' + n + ')';
    const prefix = letters.slice(0, limit - suffix.length).join('').replace(/'+$/u, '');
    const name = prefix + suffix;
    if (!taken.has(name.toLocaleLowerCase('und'))) return name;
  }
}

export function reserveWorksheetName(value: string, taken: Set<string>, fallback: string, style: 'copy' | 'query' = 'copy'): string {
  const base = value.replace(/[\u0000-\u001f\\/:?*\[\]]/gu, '_').trim().replace(/^'+|'+$/gu, '').trim();
  const name = availableWorksheetName(base || fallback, taken, style);
  taken.add(name.toLocaleLowerCase('und'));
  return name;
}
