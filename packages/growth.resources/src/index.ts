import { Resources, resourceOperations } from './resources.js';
import { operationsFor } from '@mokrew/contracts/operations';
import { workspace, sessionSharing } from '@mokrew/contracts/domain';
import { file } from '@mokrew/contracts/environment-traits';
import type { Wiring } from '@mokrew/growth';
import type { StorageContext } from '@mokrew/growth/module';
export function start(wiring: Wiring, { store }: StorageContext) {
  const files = wiring.use({ ...file, operations: ['appendFileSync', ...file.operations] });
  const owner = new Resources(store, files, wiring.use(workspace), (id, sessionId) => wiring.use(sessionSharing).referenceShared(id, sessionId));
  return Object.assign(owner, operationsFor(owner, resourceOperations));
}
