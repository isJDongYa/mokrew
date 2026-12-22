import { Extensions, extensionOperations } from './extensions.js';
import { operationsFor } from '@mokrew/contracts/operations';
import { managedPrograms, toolPublisher } from '@mokrew/contracts/domain';
import { file, processSand } from '@mokrew/contracts/environment-traits';
import type { Wiring } from '@mokrew/growth';
import type { ExtensionContext } from '@mokrew/growth/module';
export function start(wiring: Wiring, { store, tree }: ExtensionContext) {
  const owner = new Extensions(tree, wiring.use(toolPublisher), store.paths.extensions, wiring.use(file), wiring.use(processSand),
    wiring.use(managedPrograms), wiring.import);
  return Object.assign(owner, operationsFor(owner, extensionOperations));
}
export function quiesce(owner: Extensions) { owner.close() }
export function release(owner: Extensions) { owner.close() }
