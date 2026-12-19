import { Templates, templateOperations } from './templates.js';
import { operationsFor } from '@mokrew/contracts/operations';
import { file } from '@mokrew/contracts/environment-traits';
import type { Wiring } from '@mokrew/growth';
import type { StorageContext } from '@mokrew/growth/module';
export function start(wiring: Wiring, { store }: StorageContext) {
  const owner = new Templates(store.paths.templates, wiring.use(file), () => store.write(() => {}));
  return Object.assign(owner, operationsFor(owner, templateOperations));
}
