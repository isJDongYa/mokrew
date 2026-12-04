import { Settings, settingsOperations } from './settings.js';
import { operationsFor } from '@mokrew/contracts/operations';
import { workspace, mcp } from '@mokrew/contracts/domain';
import { credential } from '@mokrew/contracts/environment-traits';
import type { Wiring } from '@mokrew/growth';
import type { GrowthContext } from '@mokrew/growth/module';
export function start(wiring: Wiring, { store }: GrowthContext) {
  const owner = new Settings(store, wiring.use(workspace), wiring.use(mcp), wiring.use(credential));
  return Object.assign(owner, operationsFor(owner, settingsOperations));
}
