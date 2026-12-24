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
import { Drafts, draftOperations } from './drafts.js';
import { operationsFor } from '@mokrew/contracts/operations';
import { draftModels, referenceValidation, workspace, session, settings, templates } from '@mokrew/contracts/domain';
import { credential } from '@mokrew/contracts/environment-traits';
import type { Wiring } from '@mokrew/growth';
import type { StorageContext } from '@mokrew/growth/module';
export function start(wiring: Wiring, { store }: StorageContext) {
  const owner = new Drafts(store, wiring.use(workspace), wiring.use(session), wiring.use(draftModels), wiring.use(settings),
    wiring.use(credential), wiring.use(referenceValidation), wiring.use(templates));
  return Object.assign(owner, operationsFor(owner, draftOperations));
}
