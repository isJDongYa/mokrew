import { Skills, skillOperations } from './skills.js';
import { operationsFor } from '@mokrew/contracts/operations';
import { file } from '@mokrew/contracts/environment-traits';
import type { Wiring } from '@mokrew/growth';
import type { StorageContext } from '@mokrew/growth/module';
export function start(wiring: Wiring, { store, skillRoots, projectedDocuments }: StorageContext) {
  const owner = new Skills(store.paths.skills, wiring.use(file), () => store.write(() => {}), skillRoots, projectedDocuments);
  return Object.assign(owner, operationsFor(owner, skillOperations));
}
