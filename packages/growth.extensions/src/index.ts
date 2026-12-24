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
import { Extensions, extensionOperations } from './extensions.js';
import { operationsFor } from '@mokrew/contracts/operations';
import { managedPrograms, toolPublisher } from '@mokrew/contracts/domain';
import { file, net, processSand } from '@mokrew/contracts/environment-traits';
import type { Wiring } from '@mokrew/growth';
import type { ExtensionContext } from '@mokrew/growth/module';
export function start(wiring: Wiring, context: ExtensionContext) {
  const owner = new Extensions(context, wiring.use(toolPublisher), wiring.use({ ...file, operations: [...file.operations, 'watch'] }), wiring.use(processSand),
    wiring.use(managedPrograms), wiring.use(net), wiring.import);
  return Object.assign(owner, operationsFor(owner, extensionOperations));
}
export function quiesce(owner: Extensions) { owner.close() }
export function release(owner: Extensions) { owner.close() }
