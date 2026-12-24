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
import { Browser, browserOperations } from './browser.js';
import { operationsFor } from '@mokrew/contracts/operations';
import { toolkit, resources, context } from '@mokrew/contracts/domain';
import { file, net, windowSand } from '@mokrew/contracts/environment-traits';
import type { Wiring } from '@mokrew/growth';
import type { StorageContext } from '@mokrew/growth/module';
export function start(wiring: Wiring, { store }: StorageContext) {
  const owner = new Browser(store.paths.chrome, store.directory, wiring.use(toolkit), wiring.use(resources),
    wiring.use(net), wiring.use(windowSand), wiring.use(file), wiring.use(context).context);
  return Object.assign(owner, operationsFor(owner, browserOperations));
}
export function release(owner: Browser) { return owner.close() }
