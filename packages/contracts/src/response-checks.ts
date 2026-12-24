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
import { finite, isList, isObject, strings } from './field-values.js';

export { finite, isObject, strings };

export type Check<T> = (value: unknown) => value is T;
type Result<C> = C extends Check<infer T> ? T : never;
export type Checks<T> = { [K in keyof T]-?: Check<T[K]> };

export function text(value: unknown): value is string { return typeof value === 'string' }
export function flag(value: unknown): value is boolean { return typeof value === 'boolean' }

type OptionalCheck<T> = Check<T | undefined> & { readonly optional: true };

export function optional<T>(check: Check<T>): OptionalCheck<T> {
  const accepts = (value: unknown): value is T | undefined => value === undefined || check(value);
  return Object.assign(accepts, { optional: true as const });
}

export function nullable<T>(check: Check<T>): Check<T | null> {
  return (value): value is T | null => value === null || check(value);
}

export function valuesOf<T>(check: Check<T>): Check<Record<string, T>> {
  return (value): value is Record<string, T> => isObject(value) && Object.values(value).every(check);
}

export function list<T>(check: Check<T>): Check<T[]> {
  return (value): value is T[] => {
    if (!isList(value)) return false;
    for (const item of value) if (!check(item)) return false;
    return true;
  };
}

type Projection<C> = {
  [K in keyof C as C[K] extends OptionalCheck<unknown> ? never : K]: Result<C[K]>
} & {
  [K in keyof C as C[K] extends OptionalCheck<unknown> ? K : never]?: Exclude<Result<C[K]>, undefined>
};

// Validate only the requested projection. Keep the object (including fields
// offered by newer or independently installed Growth versions) intact.
export function shape<C extends Record<string, Check<unknown>>>(fields: C): Check<Projection<C>>;
export function shape<T extends object>(fields: Checks<T>): Check<T>;
export function shape<T extends object>(fields: Checks<T>): Check<T> {
  return (value): value is T => {
    if (!isObject(value)) return false;
    for (const key in fields) {
      if (!fields[key](Object.hasOwn(value, key) ? value[key] : undefined)) return false;
    }
    return true;
  };
}

export function choice<const T extends string | number | boolean | null>(...values: T[]): Check<T> {
  return (value): value is T => values.some(item => item === value);
}

export function either<C extends Check<unknown>[]>(...checks: C): Check<Result<C[number]>> {
  return (value): value is Result<C[number]> => checks.some(check => check(value));
}

export function reader<T>(check: Check<T>, label = 'action result'): (value: unknown) => T {
  return value => {
    if (!check(value)) throw new TypeError('Invalid ' + label);
    return value;
  };
}
