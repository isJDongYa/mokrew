import { Browser, browserOperations } from './browser.js';
import { operationsFor } from '@mokrew/contracts/operations';
import { toolkit, resources, context } from '@mokrew/contracts/domain';
import { file, net, windowSand } from '@mokrew/contracts/environment-traits';
import type { Wiring } from '@mokrew/growth';
import type { StorageContext } from '@mokrew/growth/module';
export function start(wiring: Wiring, { store }: StorageContext) {
  const owner = new Browser(store.paths.chrome, store.directory, wiring.use(toolkit), wiring.use(resources),
    wiring.use(net), wiring.use(windowSand), wiring.use(file), wiring.use(context).context);
  return Object.assign(owner, operationsFor(owner, browserOperations));
}
export function release(owner: Browser) { return owner.close() }
