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
// Shared DOCX projections may arrive through structured clone or from a native
// document. Check each container before reading its fields.
type Fields = Record<string, unknown>;

export function isObject(value: unknown): value is Fields {
  return !!value && typeof value === 'object' && !isList(value);
}

export function isList<T extends readonly unknown[]>(value: T | undefined): value is T;
export function isList(value: unknown): value is unknown[];
export function isList(value: unknown): value is unknown[] {
  return Array.isArray(value);
}

export function object(value: unknown): Fields {
  return isObject(value) ? value : {};
}
