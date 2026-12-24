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
import type { ManagedCredentialEnvironment } from '@mokrew/contracts/environment';

export function open(_wiring: unknown, vault: ManagedCredentialEnvironment): ManagedCredentialEnvironment {
  return { get: vault.get.bind(vault), put: vault.put.bind(vault), remove: vault.remove.bind(vault) };
}
