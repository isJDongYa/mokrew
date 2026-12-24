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
import { wordFieldOperand, wordFieldTokens } from './field-syntax.js';

// Preserve the spelling, quotation and switches of the original instruction.
// The editor replaces the argument only, never a label or a URL containing it.
export function wordFieldTarget(instruction: unknown) {
  if (typeof instruction !== 'string') return;
  const tokens = wordFieldTokens(instruction);
  return tokens && wordFieldOperand(tokens);
}

export function targetsBookmark(instruction: unknown, name: string) {
  const target = wordFieldTarget(instruction);
  return !!target && !target.variable && target.name.toLowerCase() === name.toLowerCase();
}

export function replaceBookmarkTarget(instruction: string, resolve: (name: string) => string | undefined) {
  const target = wordFieldTarget(instruction);
  if (!target || target.variable) return instruction;
  const next = resolve(target.name);
  return next ? instruction.slice(0, target.start) + next + instruction.slice(target.end) : instruction;
}
