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
export type Operation = (args: Record<string, unknown>, signal: AbortSignal) => unknown;
export type Operations<Owner> = Record<string, (owner: Owner, args: Record<string, unknown>, signal: AbortSignal) => unknown>;

export function operationsFor<Owner, Map extends Operations<Owner>>(owner: Owner, methods: Map): { [Name in keyof Map]: Operation } {
  return Object.fromEntries(Object.entries(methods).map(([name, method]) =>
    [name, (args: Record<string, unknown>, signal: AbortSignal) => method(owner, args, signal)])) as { [Name in keyof Map]: Operation };
}
