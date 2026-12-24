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
export type Fields = Record<string, unknown>;
export const object = (value: unknown): Fields => isObject(value) ? value : {};
export const records = (value: unknown): Fields[] => isList(value) ? value.map(object) : [];
export const numeric = (value: unknown): number => typeof value === 'number' && Number.isFinite(value) ? value : 0;
export const stringValue = (value: unknown): string => ['number', 'boolean', 'string'].includes(typeof value) ? String(value) : '';
export const solidColor = (value: unknown): string => {
  const properties = object(value);
  const hex = stringValue(value) || stringValue(properties.rgb ?? properties.hex ?? properties.resolved ?? properties.value ?? properties.color);
  return /^#?[0-9A-F]{6}$/i.test(hex) ? '#' + hex.replace(/^#/, '') : '';
};

// Preview, editor and clipboard values cross a structured-clone boundary.
// Test the container separately so callers must still check each field.
export function isList<T extends readonly unknown[]>(value: T | null | undefined): value is T;
export function isList(value: unknown): value is unknown[];
export function isList(value: unknown): value is unknown[] {
  return Array.isArray(value);
}

// Use only for required elements of dense sequences. Optional lookups stay indexed.
export function itemAt<T>(items: ArrayLike<T | undefined>, index: number): T {
  const value = items[index];
  if (value === undefined || index < 0 || index >= items.length || !Number.isInteger(index)) {
    throw new RangeError(`Missing element at index ${index} of ${items.length}`);
  }
  return value;
}

export function evictOldest<K, V>(cache: Map<K, V>) {
  const first = cache.keys().next();
  if (!first.done) cache.delete(first.value);
}

export function isObject(value: unknown): value is Fields {
  return value !== null && typeof value === 'object' && !Array.isArray(value);
}

export function finite(value: unknown): value is number {
  return typeof value === 'number' && Number.isFinite(value);
}

export function numbers(value: unknown): value is number[] {
  if (!isList(value)) return false;
  for (const entry of value) if (!finite(entry)) return false;
  return true;
}

export function strings(value: unknown): value is string[] {
  if (!isList(value)) return false;
  for (const entry of value) if (typeof entry !== 'string') return false;
  return true;
}

export function stringFields(value: unknown): value is Record<string, string> {
  return isObject(value) && Object.values(value).every(item => typeof item === 'string');
}

// Use with closed string-keyed tables, such as the supported encodings and formats.
export function hasKey<T extends object>(table: T, key: unknown): key is Extract<keyof T, string> {
  return typeof key === 'string' && Object.hasOwn(table, key);
}
export function tableKeys<T extends object>(table: T) {
  return Object.keys(table).filter(key => hasKey(table, key));
}

/** Emit an optional property without losing null, false, zero or an empty string. */
export function optionalField<K extends string, const T>(key: K, value: T | undefined): Partial<Record<K, T>> {
  const fields: Partial<Record<K, T>> = {};
  if (value !== undefined) fields[key] = value;
  return fields;
}

export type DefinedFields<T> = T extends object ? {
  [K in keyof T as undefined extends T[K] ? never : K]: T[K]
} & {
  [K in keyof T as undefined extends T[K] ? K : never]?: Exclude<T[K], undefined>
} : never;

/** Build a plain record from a projection. Only absent values are omitted. */
export function omitUndefined<T extends Record<string, unknown>>(fields: T): DefinedFields<T>;
export function omitUndefined<T extends Record<string, unknown>>(fields: T): Partial<T> {
  const result: Partial<T> = { ...fields };
  for (const key in result) if (result[key] === undefined) delete result[key];
  return result;
}

type OptionalKey<T> = { [K in keyof T]-?: {} extends Pick<T, K> ? K : never }[keyof T];

/** Update an existing record. Clearing a field must remove its old value. */
export function setOptionalField<T extends object, K extends OptionalKey<T>>(
  target: T, key: K, value: Required<T>[K] | undefined,
): void {
  if (value === undefined) delete target[key];
  else target[key] = value;
}
