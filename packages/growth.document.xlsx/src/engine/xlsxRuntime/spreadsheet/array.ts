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
// Array.isArray narrows readonly lists to mutable, untyped arrays. Preserve
// the element type while checking the container at the input boundary.
export function isList<T extends readonly unknown[]>(value: T | undefined | null): value is T;
export function isList(value: unknown): value is readonly unknown[];
export function isList(value: unknown): value is readonly unknown[] {
    return Array.isArray(value);
}
