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
import { workspace } from '@mokrew/contracts/domain';
import { programSand } from '@mokrew/contracts/environment-traits';
import { operationsFor } from '@mokrew/contracts/operations';
import type { Wiring } from '@mokrew/growth';
import type { StorageContext } from '@mokrew/growth/module';
import { Environment, environmentOperations } from './environment.js';

export function start(wiring: Wiring, { store }: StorageContext) {
  const owner = new Environment(store, wiring.use(workspace).workspace, wiring.use(programSand));
  return Object.assign(owner, operationsFor(owner, environmentOperations));
}
export function release(owner: Environment): void { owner.close() }
