import { Mcp, mcpOperations } from './mcp.js';
import { operationsFor } from '@mokrew/contracts/operations';
import { dynamicTools, toolkit, resources } from '@mokrew/contracts/domain';
import { fileReader, managedCredential, net, processPipe } from '@mokrew/contracts/environment-traits';
import type { Wiring } from '@mokrew/growth';
import type { StorageContext } from '@mokrew/growth/module';
import { installTools, McpToolSource } from './tools.js';

export function start(wiring: Wiring, { store, version }: StorageContext) {
  const owner = new Mcp(store, {
    tools: wiring.use(toolkit), resources: wiring.use(resources), credentials: wiring.use(managedCredential),
    network: wiring.use(net), processes: wiring.use(processPipe), files: wiring.use(fileReader), version,
  });
  installTools(owner);
  const unregister = wiring.use(dynamicTools).registerSource(new McpToolSource(owner));
  return Object.assign(owner, operationsFor(owner, mcpOperations), { unregister });
}
export function release(owner: ReturnType<typeof start>) {
  owner.unregister();
  return owner.close();
}
