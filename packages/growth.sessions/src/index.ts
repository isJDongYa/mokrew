import { Sessions, sessionOperations } from './sessions.js';
import { operationsFor } from '@mokrew/contracts/operations';
import { workspace, promptLibrary, skillLibrary, resources, toolkit, agent, documentSelection, modelSelection,
  diagnosticPublisher, diagnosticReader } from '@mokrew/contracts/domain';
import { file } from '@mokrew/contracts/environment-traits';
import type { Wiring } from '@mokrew/growth';
import type { StorageContext } from '@mokrew/growth/module';
export function start(wiring: Wiring, { store }: StorageContext) {
  const owner = new Sessions(store, { ...wiring.use(workspace), ...wiring.use(promptLibrary), ...wiring.use(skillLibrary) },
    wiring.use(resources), wiring.use(toolkit), wiring.use(agent), wiring.use(file),
    () => wiring.optional(documentSelection), wiring.use(modelSelection), wiring.use(diagnosticPublisher), wiring.use(diagnosticReader));
  return Object.assign(owner, operationsFor(owner, sessionOperations));
}
export function release(owner: Sessions) { return owner.close() }
export function quiesce(owner: Sessions): void { owner.quiesce() }
