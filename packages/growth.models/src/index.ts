import { Models, modelOperations } from './models.js';
import { operationsFor } from '@mokrew/contracts/operations';
import { sessionModel } from '@mokrew/contracts/domain';
import { credential, net } from '@mokrew/contracts/environment-traits';
import type { Wiring } from '@mokrew/growth';
import type { GrowthContext } from '@mokrew/growth/module';
export function start(wiring: Wiring, { store }: GrowthContext) {
  const owner = new Models(store, wiring.use(credential), wiring.use(net), () => wiring.use(sessionModel));
  return Object.assign(owner, operationsFor(owner, modelOperations));
}
