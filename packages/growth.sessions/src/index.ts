import { Sessions, sessionOperations } from './sessions.js';
import { operationsFor } from '@mokrew/contracts/operations';
import { workspace, templates, skills, resources, toolkit, agent } from '@mokrew/contracts/domain';
import type { Wiring } from '@mokrew/growth';
import type { GrowthContext } from '@mokrew/growth/module';
export function start(wiring: Wiring, { store }: GrowthContext) {
  const owner = new Sessions(store, { ...wiring.use(workspace), ...wiring.use({ ...templates, operations: ['template'] }), ...wiring.use(skills) }, wiring.use(resources), wiring.use(toolkit), wiring.use(agent));
  return Object.assign(owner, operationsFor(owner, sessionOperations));
}
export function release(owner: Sessions) { return owner.close() }
export function quiesce(owner: Sessions): void { owner.quiesce() }
