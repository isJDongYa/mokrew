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
import { contextWindowLimits } from '@mokrew/contracts/context-window';

export function contextWindowOptions(modelDefaultLabel: string): HTMLOptionElement[] {
  return Object.keys(contextWindowLimits).map(id => new Option(id === 'model-default' ? modelDefaultLabel : id, id));
}
