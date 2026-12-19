import { Workspaces, workspaceOperations } from './workspaces.js';
import { operationsFor } from '@mokrew/contracts/operations';
import { file } from '@mokrew/contracts/environment-traits';
import type { Wiring } from '@mokrew/growth';
import type { StorageContext } from '@mokrew/growth/module';
export function start(wiring: Wiring, { store }: StorageContext) {
  const owner = new Workspaces(store, wiring.use(file));
  owner.initialize();
  return Object.assign(owner, operationsFor(owner, workspaceOperations));
}
