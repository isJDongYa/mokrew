import { ToolKit, toolOperations } from './toolkit.js';
import { operationsFor } from '@mokrew/contracts/operations';
import { workspace, toolResources, context, skillEditor } from '@mokrew/contracts/domain';
import { file } from '@mokrew/contracts/environment-traits';
import type { Wiring } from '@mokrew/growth';
import type { GrowthContext } from '@mokrew/growth/module';
export function start(wiring: Wiring, { store }: GrowthContext) {
  const owner = new ToolKit(store, wiring.use(workspace), wiring.use(toolResources), wiring.use(file),
    (args, signal) => wiring.use(context).context(args, signal), wiring.use(skillEditor).editorRoot);
  return Object.assign(owner, operationsFor(owner, toolOperations));
}
