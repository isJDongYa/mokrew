import { Drafts, draftOperations } from './drafts.js';
import { operationsFor } from '@mokrew/contracts/operations';
import { workspace, session, model, settings } from '@mokrew/contracts/domain';
import { credential } from '@mokrew/contracts/environment-traits';
import type { Wiring } from '@mokrew/growth';
import type { GrowthContext } from '@mokrew/growth/module';
export function start(wiring: Wiring, { store }: GrowthContext) {
  const owner = new Drafts(store, wiring.use(workspace), wiring.use(session), wiring.use(model), wiring.use(settings), wiring.use(credential));
  return Object.assign(owner, operationsFor(owner, draftOperations));
}
