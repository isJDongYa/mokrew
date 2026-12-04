import { Browser, browserOperations } from './browser.js';
import { operationsFor } from '@mokrew/contracts/operations';
import { toolkit, resources, context, managedPrograms } from '@mokrew/contracts/domain';
import { file, net, windowSand } from '@mokrew/contracts/environment-traits';
import type { Wiring } from '@mokrew/growth';
import type { GrowthContext } from '@mokrew/growth/module';
export function start(wiring: Wiring, { store }: GrowthContext) {
  const owner = new Browser(store.paths.chrome, wiring.use(toolkit), wiring.use(resources), wiring.use(net), wiring.use(windowSand), wiring.use(file),
    wiring.use(managedPrograms), wiring.use(context).context);
  return Object.assign(owner, operationsFor(owner, browserOperations));
}
export function release(owner: Browser) { return owner.close() }
