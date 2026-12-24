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
import { Settings, settingsOperations } from './settings.js';
import { operationsFor } from '@mokrew/contracts/operations';
import { workspace, mcpSettings } from '@mokrew/contracts/domain';
import { credential } from '@mokrew/contracts/environment-traits';
import type { Wiring } from '@mokrew/growth';
import type { StorageContext } from '@mokrew/growth/module';
export function start(wiring: Wiring, { store }: StorageContext) {
  const owner = new Settings(store, wiring.use(workspace), wiring.use(mcpSettings), wiring.use(credential));
  return Object.assign(owner, operationsFor(owner, settingsOperations));
}
