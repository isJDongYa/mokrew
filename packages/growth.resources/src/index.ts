import { Resources, resourceOperations } from './resources.js';
import { operationsFor } from '@mokrew/contracts/operations';
import { workspace, sessionSharing } from '@mokrew/contracts/domain';
import { file } from '@mokrew/contracts/environment-traits';
import type { Wiring } from '@mokrew/growth';
import type { GrowthContext } from '@mokrew/growth/module';
export function start(wiring: Wiring, { store }: GrowthContext) {
  const owner = new Resources(store, wiring.use(file), wiring.use(workspace), (id, sessionId) => wiring.use(sessionSharing).referenceShared(id, sessionId));
  return Object.assign(owner, operationsFor(owner, resourceOperations));
}
