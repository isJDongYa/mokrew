import { before, after } from 'node:test';
import { createAgentWorkspace, readToolResult } from './document-agent-fixture.mjs';

// Each suite opens independent copies. Keep the native session available
// to assertions only, separate from editor dispatch and Agent tool calls.
export function documentTestProject(output, name, verify) {
  let scope, runtime, workspace;
  before(async () => {
    scope = createAgentWorkspace(output);
    runtime = await scope.restart();
    workspace = (await runtime.dispatch('workspace.add', { path:scope.project, name })).id;
  });
  after(async () => {
    try {
      if (workspace) await verify();
    } finally {
      await scope?.close();
    }
  });
  return {
    get path() { return scope.project },
    call: (action, args) => runtime.dispatch('document.' + action, { ...args, workspace }),
    tool: (id, tool, args) => readToolResult(runtime, workspace, tool, { id, ...args }),
    session: (format, id) => runtime.tree.startById('mokrew.document.' + format).get(id).native,
  };
}
