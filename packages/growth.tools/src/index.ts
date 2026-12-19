import { ToolKit, toolOperations } from './toolkit.js';
import { operationsFor } from '@mokrew/contracts/operations';
import { workspace, toolResources, context, promptEditor, skillEditor } from '@mokrew/contracts/domain';
import { file } from '@mokrew/contracts/environment-traits';
import type { Wiring } from '@mokrew/growth';
import type { StorageContext } from '@mokrew/growth/module';
export function start(wiring: Wiring, { store }: StorageContext) {
  const editSkill = wiring.use(skillEditor).editorRoot;
  const editPrompt = wiring.use(promptEditor).editorRoot;
  const owner = new ToolKit(store, wiring.use(workspace), wiring.use(toolResources), wiring.use(file),
    (args, signal) => wiring.use(context).context(args, signal), (path, recursive) => editSkill(path, recursive) ?? editPrompt(path, recursive));
  return Object.assign(owner, operationsFor(owner, toolOperations));
}
