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
import type { SandContext } from '@mokrew/soil';
import type { CanvasEnvironment } from './canvas.js';

export function open({ shared }: SandContext): CanvasEnvironment {
  return Object.freeze({ context: shared(() => import('@napi-rs/canvas')) });
}
