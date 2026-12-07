import { Skills, skillOperations } from './skills.js';
import { operationsFor } from '@mokrew/contracts/operations';
import { file } from '@mokrew/contracts/environment-traits';
import type { Wiring } from '@mokrew/growth';
import type { GrowthContext } from '@mokrew/growth/module';
export function start(wiring: Wiring, { store }: GrowthContext) {
  const owner = new Skills(store.paths.skills, wiring.use(file), () => store.write(() => {}));
  return Object.assign(owner, operationsFor(owner, skillOperations));
}
