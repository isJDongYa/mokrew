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
import type { PromptLanguage } from '@mokrew/contracts/schema';

export function promptLanguage(value: unknown): PromptLanguage {
  return typeof value === 'string' && /^(?!zh(?:-|$))/iu.test(value) && value.trim() ? 'en-US' : 'zh-CN';
}
