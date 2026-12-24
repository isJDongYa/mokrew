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
import { Models, modelOperations } from './models.js';
import { operationsFor } from '@mokrew/contracts/operations';
import { sessionModel } from '@mokrew/contracts/domain';
import { managedCredential } from '@mokrew/contracts/environment-traits';
import { modelProviders } from '@mokrew/contracts/model-providers';
import { withAdapters } from './adapters.js';
import type { Wiring } from '@mokrew/growth';
import type { StorageContext } from '@mokrew/growth/module';
export function start(wiring: Wiring, { store }: StorageContext) {
  const owner = new Models(store, wiring.use(managedCredential), withAdapters(wiring, wiring.use(modelProviders)), () => wiring.use(sessionModel));
  return Object.assign(owner, operationsFor(owner, modelOperations));
}
