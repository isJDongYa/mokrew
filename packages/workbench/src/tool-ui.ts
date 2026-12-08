import { integer, obj, str } from '@mokrew/contracts/json-values';
import type { ApprovalTarget, Session, ToolCall } from '@mokrew/contracts/schema';
import type { Label, Snapshot } from './workbench-ui.js';

type Translate = (label: Label, params?: Record<string, string | number>) => string;

const toolLabels: Record<string, Label> = {
  file_list: 'listFiles', file_read: 'readFile', file_write: 'writeFile', file_search: 'search',
  file_replace: 'replaceText', file_mkdir: 'createFolder', file_replace_all: 'replaceAll', file_delete: 'moveToTrash',
  file_inspect: 'inspectFile', file_move: 'moveFile',
  terminal_run: 'runCommand', browser_open: 'openPage', browser_read: 'readPage',
  browser_act: 'browserAction', browser_screenshot: 'capturePage',
  document_open: 'openDocument', document_read: 'readDocument', document_render: 'renderDocument',
  document_edit: 'editDocument', document_save: 'saveDocument', document_create: 'createFile',
  session_create: 'createPeerSession', session_send: 'sendToSession', session_tree: 'readSessionTree',
  session_read_turns: 'readSessionTurns', session_wait: 'waitForSession', session_stop: 'stopSession',
  subtask_create: 'delegateTask', subtask_list: 'listSubtasks', subtask_read_turns: 'readSubtaskTurns',
  subtask_send: 'sendToSubtask', subtask_wait: 'waitForSubtask', subtask_stop: 'stopSubtask',
  skill_read: 'readSkill', mcp_tool_search: 'findMcpTools', mcp_resource_list: 'listMcpResources',
  mcp_resource_read: 'readMcpResource', mcp_prompts_list: 'listMcpPrompts', mcp_prompt_render: 'renderMcpPrompt',
  computer_focus: 'approvalFocusWindow', computer_act: 'approvalDesktopInput',
};
export function approvalCapability(target?: ApprovalTarget): [Label, Label] | undefined {
  if (target?.capability === 'browser.tab') return ['approvalBrowserTab', 'approvalBrowserTabHelp'];
  if (target?.capability === 'computer.control') return ['approvalComputerWindow', 'approvalComputerWindowHelp'];
}

export function toolSession(state: Snapshot | undefined, tool: ToolCall): Session | undefined {
  if (!tool.result?.ok || !/^(session|subtask)_/u.test(tool.name)) return undefined;
  const result = obj(tool.result.value);
  const id = str(result.sessionId ?? result.id ?? tool.input.session);
  const found = id && state?.sessions.find(session => session.id === id);
  return found && !found.archive ? found : undefined;
}

export function toolTitle(name: string, tr: Translate): string {
  return Object.hasOwn(toolLabels, name) ? tr(toolLabels[name]!) : name;
}

export function describeTool(state: Snapshot | undefined, session: Session, tool: ToolCall, tr: Translate) {
  const { input, result } = tool;
  const mcp = /^mcp__(.+?)__(.+)$/u.exec(tool.name);
  const title = mcp?.[2] || toolTitle(tool.name, tr);
  const path = str(input.path);
  const query = str(input.query ?? input.search);
  let target = str(input.path ?? input.url ?? input.query ?? input.command ?? input.resource ?? input.id) || '';
  const join = (...parts: (string | undefined)[]) => parts.filter(Boolean).join(' · ');
  if (tool.name === 'file_search' || tool.name === 'file_replace_all') target = join(query, path);
  else if (tool.name === 'file_move') target = [path, str(input.to)].filter(Boolean).join(' → ');
  else if (tool.name.startsWith('browser_')) {
    const page = state?.browser.find(page => page.id === input.id && page.sessionId === session.id);
    const view = result?.views?.find(view => view.type === 'webpage');
    const value = obj(result?.value);
    const name = view?.name || str(value.title) || page?.title || str(value.url) || page?.url;
    target = join(str(input.url) || name, str(input.selector ?? input.path)) || target;
  } else if (tool.name.startsWith('document_')) {
    const view = result?.views?.find(view => view.type === 'document');
    const page = integer(input.page);
    target = join(view?.name || path || str(input.id), page ? tr('page') + ' ' + page : undefined) || target;
  } else if (/^(session|subtask)_/u.test(tool.name)) {
    const related = toolSession(state, tool);
    target = related?.name || str(obj(result?.value).name ?? input.name ?? input.session ?? input.request) || target;
  } else if (mcp) {
    target = 'MCP · ' + mcp[1];
  } else if (tool.name.startsWith('mcp_')) {
    target = join(str(input.server ?? input.id), str(input.uri ?? input.query ?? input.name)) || target;
  } else if (tool.name === 'file_read' && input.resource) {
    target = state?.resources.find(resource => resource.id === input.resource)?.name || target;
  } else if (tool.name === 'skill_read') target = join(str(input.id), path);
  if (tool.name === 'terminal_run' && !target) target = state?.workspaces.find(workspace => workspace.id === session.workspaceId)?.path ?? '';

  const status = tool.state === 'done' ? result?.ok ? 'completed' : 'failed' : tool.state;
  const value = { ...obj(result?.summary), ...obj(result?.value) };
  const exit = tool.name === 'terminal_run' && typeof value.code === 'number' ? value.code : undefined;
  const signal = tool.name === 'terminal_run' ? str(value.signal) : undefined;
  const failure = result?.failure ?? tool.uncertainty;
  const statusText = exit !== undefined ? tr('terminalExitStatus', { code: String(exit) }) : signal ?? tr(
    failure === 'timed-out' ? 'toolTimedOut' : failure === 'cancelled' ? 'toolCancelled'
      : failure === 'interrupted' ? 'toolInterrupted' : status === 'permission' ? 'approvalWaiting' : status);
  return { title, target, status, statusText };
}
