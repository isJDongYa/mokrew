import { Sessions, sessionOperations } from './sessions.js';
import { operationsFor } from '@mokrew/contracts/operations';
import { workspace, promptLibrary, skillLibrary, resources, toolkit, agent } from '@mokrew/contracts/domain';
import type { Wiring } from '@mokrew/growth';
import type { GrowthContext } from '@mokrew/growth/module';
export function start(wiring: Wiring, { store }: GrowthContext) {
  const owner = new Sessions(store, { ...wiring.use(workspace), ...wiring.use(promptLibrary), ...wiring.use(skillLibrary) },
    wiring.use(resources), wiring.use(toolkit), wiring.use(agent));
  return Object.assign(owner, operationsFor(owner, sessionOperations));
}
export function release(owner: Sessions) { return owner.close() }
export function quiesce(owner: Sessions): void { owner.quiesce() }
