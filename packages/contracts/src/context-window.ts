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
import { obj } from './json-values.js';

export const contextWindowLimits = {
  '256K': 256_000,
  '512K': 512_000,
  '768K': 768_000,
  '1M': 1_000_000,
  'model-default': undefined,
} as const;

export type ContextWindowLimit = keyof typeof contextWindowLimits;

function isContextWindowLimit(value: unknown): value is ContextWindowLimit {
  return typeof value === 'string' && Object.hasOwn(contextWindowLimits, value);
}

export function contextWindowLimit(value: unknown): ContextWindowLimit {
  return isContextWindowLimit(value) ? value : '512K';
}

export function readContextWindowLimit(settings: unknown): ContextWindowLimit {
  return contextWindowLimit(obj(obj(settings).runtime).contextWindowLimit);
}
