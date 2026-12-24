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
import { isList } from '@mokrew/contracts/field-values';
// External values from preferences and document projections are untrusted.
export function readWordPreference(key: string): unknown {
  const raw = localStorage.getItem(key);
  if (raw === null) return;
  const value: unknown = JSON.parse(raw);
  return value;
}

export function wordValues(value: unknown): readonly unknown[] {
  return isList(value) ? value : [];
}

// User-controlled identifiers (including "__proto__") must be plain keys.
export function wordDictionary<Value>(): Record<string, Value> {
  const dictionary: Record<string, Value> = {};
  Reflect.setPrototypeOf(dictionary, null);
  return dictionary;
}
