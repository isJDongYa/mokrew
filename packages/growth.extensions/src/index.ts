import { Extensions, extensionOperations } from './extensions.js';
import { operationsFor } from '@mokrew/contracts/operations';
import { managedPrograms, toolkit } from '@mokrew/contracts/domain';
import { file, processSand } from '@mokrew/contracts/environment-traits';
import type { Wiring } from '@mokrew/growth';
import type { GrowthContext } from '@mokrew/growth/module';
export function start(wiring: Wiring, { store, tree }: GrowthContext) {
  const owner = new Extensions(tree, wiring.use(toolkit), store.paths.extensions, wiring.use(file), wiring.use(processSand),
    wiring.use(managedPrograms), wiring.import);
  return Object.assign(owner, operationsFor(owner, extensionOperations));
}
