import { Mcp, mcpOperations } from './mcp.js';
import { operationsFor } from '@mokrew/contracts/operations';
import { toolkit, resources } from '@mokrew/contracts/domain';
import { credential, net } from '@mokrew/contracts/environment-traits';
import type { Wiring } from '@mokrew/growth';
import type { GrowthContext } from '@mokrew/growth/module';
export function start(wiring: Wiring, { store, version }: GrowthContext) {
  const owner = new Mcp(store, wiring.use(toolkit), wiring.use(resources), wiring.use(credential), wiring.use(net), version);
  return Object.assign(owner, operationsFor(owner, mcpOperations));
}
export function release(owner: Mcp) { return owner.close() }
