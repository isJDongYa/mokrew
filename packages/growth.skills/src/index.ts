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
import { Skills, skillOperations } from './skills.js';
import { operationsFor } from '@mokrew/contracts/operations';
import { file } from '@mokrew/contracts/environment-traits';
import type { Wiring } from '@mokrew/growth';
import type { StorageContext } from '@mokrew/growth/module';
export function start(wiring: Wiring, { store, skillRoots, projectedDocuments }: StorageContext) {
  const owner = new Skills(store.paths.skills, wiring.use(file), () => store.write(() => {}), skillRoots, projectedDocuments);
  return Object.assign(owner, operationsFor(owner, skillOperations));
}
