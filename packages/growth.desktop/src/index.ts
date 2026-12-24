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
import { client } from '@mokrew/contracts/domain';
import type { Wiring } from '@mokrew/growth';

export function start(wiring: Wiring) {
  const entry = wiring.use(client);
  return { ...entry, dispatch: (action: string, args?: unknown, signal?: AbortSignal) => entry.dispatch(action, args, signal, 'desktop') };
}
