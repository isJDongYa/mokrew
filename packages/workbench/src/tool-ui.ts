/*!
 * Mokrew
 * Copyright (c) 2026 Chen Jiandong
 * SPDX-License-Identifier: LicenseRef-Mokrew-1.0
 *
 * Licensed under the Mokrew License 1.0.
 * Free for personal, non-commercial use. Commercial use requires prior authorization.
 * Third-party materials retain their own terms.
 * https://github.com/isJDongYa/mokrew/blob/main/LICENSE
 */
import { optionalField, itemAt, isList } from '@mokrew/contracts/field-values';
import { integer, obj, str } from '@mokrew/contracts/json-values';
import type { ApprovalTarget, GoalCheck, ResultView, Session, ToolCall, Turn } from '@mokrew/contracts/schema';
import { answerText } from '@mokrew/contracts/questions';
import type { Label, Snapshot } from './workbench-ui.js';

type Translate = (label: Label, params?: Record<string, string | number>) => string;

const toolLabels: Record<string, Label> = {
  file_list: 'listFiles', file_read: 'readFile', file_write: 'writeFile', file_search: 'toolFileSearch',
  file_replace: 'toolFileModify', file_mkdir: 'createFolder', file_replace_all: 'replaceAll', file_delete: 'moveToTrash',
  file_inspect: 'inspectFile', file_move: 'moveFile', image_view: 'toolViewImage',
  media_inspect: 'mediaInspect', audio_listen: 'audioListen', video_watch: 'videoWatch',
  image_generate: 'imageGenerate', audio_generate: 'audioGenerate',
  terminal_run: 'runCommand', internal_terminal_run: 'toolTerminalRunInternal', external_terminal_run: 'toolTerminalRunExternal',
  internal_terminal_list: 'toolTerminalList', external_terminal_list: 'toolTerminalList',
  internal_terminal_open: 'toolTerminalOpen', external_terminal_open: 'toolTerminalOpenExternal',
  internal_terminal_read: 'toolTerminalReadScreen', external_terminal_read: 'toolTerminalReadScreen',
  internal_terminal_control: 'toolTerminalControl', external_terminal_control: 'toolTerminalControl',
  external_terminal_connect: 'toolTerminalConnect',
  web_search: 'toolWebSearch', web_read: 'readPage',
  internal_browser_list: 'toolTabs', external_browser_list: 'toolTabs', internal_browser_open: 'openPage',
  internal_browser_close: 'toolClosePage', internal_browser_read: 'readPage', external_browser_read: 'readPage',
  internal_browser_screenshot: 'capturePage', external_browser_screenshot: 'capturePage',
  internal_browser_act: 'browserAction', external_browser_act: 'browserAction',
  external_browser_connect: 'toolBrowserConnect', external_browser_share: 'toolBrowserShare',
  external_browser_window: 'toolBrowserWindow', external_browser_tab: 'toolBrowserTab', external_browser_group: 'toolBrowserGroup',
  document_open: 'openDocument', document_read: 'readDocument', document_render: 'renderDocument',
  document_edit: 'editDocument', document_save: 'saveDocument', document_create: 'toolDocumentCreate',
  session_create: 'createPeerSession', session_send: 'sendToSession', session_tree: 'readSessionTree', session_search: 'searchSessionNames',
  session_read_turns: 'readSessionTurns', session_wait: 'waitForSession', session_stop: 'stopSession',
  ask_user: 'askUser',
  growth_apply: 'toolGrowthApply', growth_status: 'toolGrowthStatus',
  subtask_create: 'delegateTask', subtask_list: 'listSubtasks', subtask_read_turns: 'readSubtaskTurns',
  subtask_send: 'sendToSubtask', subtask_wait: 'waitForSubtask', subtask_stop: 'stopSubtask',
  skill_list: 'toolSkillList', skill_read: 'readSkill', skill_create: 'toolSkillCreate', skill_edit: 'toolSkillEdit', skill_delete: 'toolSkillDelete',
  prompt_list: 'toolPromptList', prompt_read: 'toolPromptRead', prompt_variables: 'toolPromptVariables', prompt_create: 'toolPromptCreate',
  prompt_edit: 'toolPromptEdit', prompt_delete: 'toolPromptDelete',
  mcp_server_list: 'toolMcpList', mcp_server_read: 'toolMcpRead', mcp_server_create: 'toolMcpCreate',
  mcp_server_edit: 'toolMcpEdit', mcp_server_delete: 'toolMcpDelete', mcp_server_test: 'toolMcpTest',
  mcp_tool_search: 'findMcpTools', mcp_resource_list: 'listMcpResources',
  mcp_resource_read: 'readMcpResource', mcp_prompts_list: 'listMcpPrompts', mcp_prompt_render: 'renderMcpPrompt',
  computer_status: 'toolDesktopStatus', computer_windows: 'toolDesktopWindows', computer_inspect: 'toolDesktopInspect',
  computer_screenshot: 'toolDesktopScreenshot',
  computer_focus: 'approvalFocusWindow', computer_act: 'approvalDesktopInput',
};

const browserActions: Record<string, Label> = { navigate: 'toolBrowserNavigate', click: 'toolBrowserClick',
  type: 'toolBrowserType', scroll: 'toolBrowserScroll', reload: 'toolBrowserReload' };
const terminalControls: Record<string, Label> = { focus: 'toolTerminalShow', interrupt: 'toolTerminalInterrupt',
  close: 'toolTerminalClose', reattach: 'toolTerminalReattach' };
const actionLabels: Record<string, Record<string, Label>> = {
  internal_browser_act: browserActions, external_browser_act: browserActions,
  internal_terminal_control: terminalControls, external_terminal_control: terminalControls,
  external_browser_window: { create: 'toolBrowserWindowOpen', focus: 'toolBrowserWindowFocus', close: 'toolBrowserWindowClose' },
  external_browser_tab: { open: 'toolBrowserTabOpen', move: 'toolBrowserTabMove', focus: 'toolBrowserTabFocus', close: 'toolBrowserTabClose' },
  external_browser_group: { create: 'toolBrowserGroupCreate', add: 'toolBrowserGroupAdd', update: 'toolBrowserGroupUpdate',
    move: 'toolBrowserGroupMove', ungroup: 'toolBrowserGroupRemove' },
  computer_act: { click: 'toolDesktopClick', drag: 'toolDesktopDrag', scroll: 'toolDesktopScroll', press: 'toolDesktopKeys', type: 'toolDesktopType' },
};

export const isTerminalRun = (name: string) => /^(?:(?:in|ex)ternal_)?terminal_run$/u.test(name);

function operationLabel(name: string, input: ToolCall['input']): Label | undefined {
  if (name === 'file_write' && input.mode === 'create') return 'toolFileCreate';
  if (name === 'file_write' && input.mode === 'replace') return 'toolFileModify';
  if (name === 'internal_terminal_read' || name === 'external_terminal_read') {
    if (input.runId) return 'toolTerminalReadJob';
    if (input.view === 'history') return 'toolTerminalReadHistory';
  }
  const actions = Object.hasOwn(actionLabels, name) ? actionLabels[name] : undefined;
  return actions && typeof input.action === 'string' && Object.hasOwn(actions, input.action) ? actions[input.action] : undefined;
}
export function approvalCapability(target?: ApprovalTarget): [Label, Label] | undefined {
  if (target?.capability === 'browser.tab') return ['approvalBrowserTab', 'approvalBrowserTabHelp'];
  if (target?.capability === 'computer.control') return ['approvalComputerWindow', 'approvalComputerWindowHelp'];
  return undefined;
}

export function toolSession(state: Snapshot | undefined, tool: ToolCall): Session | undefined {
  if (!/^(session|subtask)_/u.test(tool.name)) return undefined;
  // Stops identify an existing chat before the user has made a decision.
  if (!tool.result?.ok && tool.name !== 'session_stop' && tool.name !== 'subtask_stop') return undefined;
  const result = obj(tool.result?.value);
  const id = str(result.sessionId ?? result.id ?? tool.input.session);
  const found = id && state?.sessions.find(session => session.id === id);
  return found && !found.archive ? found : undefined;
}

export function toolTitle(name: string, tr: Translate): string {
  const label = toolLabels[name];
  return label && Object.hasOwn(toolLabels, name) ? tr(label) : name;
}

// Status lines expose the current activity only. Tool arguments and outputs
// stay in the inspectable execution history.
export function executionLabel(state: {
  status?: Turn['status']; stage?: Turn['stage']; toolName?: string; thinking?: boolean; checking?: boolean; queued?: boolean;
}, tr: Translate): string {
  if (state.status === 'stopping') return tr('stopping');
  if (state.status === 'waiting') return tr('approvalWaiting');
  if (state.checking) return tr('executionCheck');
  if (state.queued) return tr('executionQueue');
  if (state.stage === 'tools') {
    const name = state.toolName;
    return name && Object.hasOwn(toolLabels, name) ? tr('executionTool', { action: toolTitle(name, tr) }) : tr('executionTools');
  }
  return tr(state.thinking ? 'thinkingNow' : 'generatingReply');
}

export function turnActivity(turn: Turn, stream: Snapshot['streams'][string] | undefined, tr: Translate): string {
  const step = turn.steps.findLast(step => step.kind === 'assistant');
  if (turn.status === 'waiting' && step?.tools.some(call => call.name === 'growth_apply' && call.result?.summary?.growthRestart)) {
    return tr('growthWaitingRestart');
  }
  const current = step?.tools.find(call => call.state === 'running' || call.state === 'permission')
    ?? step?.tools.find(call => call.state === 'pending');
  const thinking = stream?.turnId === turn.id && !!stream.reasoning && !stream.text && stream.reasoningDurationMs === undefined;
  return executionLabel({ status: turn.status, stage: turn.stage, ...optionalField('toolName', current?.name), thinking }, tr);
}

export function executionElapsed(start: string | undefined, end: string | undefined, tr: Translate): string {
  if (!start) return '';
  const ms = (end ? Date.parse(end) : Date.now()) - Date.parse(start);
  if (!Number.isFinite(ms) || ms < 0) return '';
  return tr('executionElapsed', { seconds: end && ms < 1000 ? Math.max(1, Math.round(ms / 100)) / 10 : Math.floor(ms / 1000) });
}

export function documentToolView(session: Session, tool: ToolCall): ResultView | undefined {
  const own = tool.result?.views?.find(view => view.type === 'document' || view.type === 'file');
  if (own) return own;
  const id = str(tool.input.id);
  if (!id) return undefined;
  let previous: ResultView | undefined;
  for (const turn of session.turns) {
    for (const step of turn.steps) {
      if (step.kind !== 'assistant') continue;
      for (const call of step.tools) {
        if (call === tool) return previous;
        const matching = call.result?.views?.find(item => item.type === 'document' && item.resource === id);
        if (matching) previous = matching;
      }
    }
  }
  return previous;
}

export function terminalShellStatus(value: Record<string, unknown>, tr: Translate): string | undefined {
  const external = value.presentation === 'external';
  if (!external && value.presentation !== 'dock' && value.presentation !== 'window') return;
  if (value.status === 'closed') return tr('terminalClosed');
  if (value.active === false || value.status === 'exited') return tr('terminalShellExited');
  const attachment = external && typeof value.attached === 'boolean' ? tr(value.attached ? 'terminalAttached' : 'terminalDetached') : undefined;
  const status = value.status === 'running' ? tr('running') : value.status === 'idle' ? tr('toolIdle')
    : value.status === 'busy' ? tr('terminalBusy') : value.status === 'starting' ? tr('terminalStarting') : undefined;
  return [attachment, status].filter(Boolean).join(' · ') || undefined;
}

// Collapsed turns only need the outcome. Resolving targets may involve scanning
// open tabs, resources and other sessions for every call in the turn.
export function toolOutcome(tool: ToolCall) {
  const { input, result } = tool;
  const value = { ...obj(result?.summary), ...obj(result?.value) };
  const terminalJob = isTerminalRun(tool.name) || /_terminal_read$/u.test(tool.name) && input.runId !== undefined;
  const exit = terminalJob && typeof value.code === 'number' ? value.code : undefined;
  const signal = terminalJob ? str(value.signal) : undefined;
  const failure = result?.failure ?? tool.uncertainty;
  const status = tool.state !== 'done' ? tool.state
    : terminalJob && value.status === 'uncertain' ? 'uncertain'
    : !result?.ok || failure || tool.authorization?.decision === 'deny' ? 'failed'
    : terminalJob && (value.status === 'running' || value.status === 'starting') ? 'running'
    : signal || (exit !== undefined && exit !== 0) ? 'failed' : 'completed';
  return { value, terminalJob, exit, signal, failure, status } as const;
}

export function describeTool(state: Snapshot | undefined, session: Session, tool: ToolCall, tr: Translate) {
  const { input, result } = tool;
  const mcp = /^mcp__(.+?)__(.+)$/u.exec(tool.name);
  const action = operationLabel(tool.name, input);
  const title = action ? tr(action) : mcp ? tr('toolMcpCall', { name: itemAt(mcp, 2).replaceAll('_', ' ') }) : toolTitle(tool.name, tr);
  const path = str(input.path);
  const query = str(input.query ?? input.search);
  let target = str(input.path ?? input.url ?? input.query ?? input.command ?? input.resource ?? input.id) || '';
  const join = (...parts: (string | undefined)[]) => parts.filter(Boolean).join(' · ');
  if (tool.question) {
    const { questions, answers } = tool.question;
    target = answers?.some(Boolean) ? answers.flatMap(answer => answer ? [answerText(answer)] : []).join(' · ') : itemAt(questions, 0).question;
  } else if (tool.name === 'file_search' || tool.name === 'file_replace_all') target = join(query, path);
  else if (['audio_listen', 'video_watch', 'media_inspect'].includes(tool.name)) {
    const value = obj(result?.value ?? result?.summary);
    const name = state?.resources.find(resource => resource.id === input.resource)?.name || target;
    const count = typeof value.start === 'number' && typeof value.end === 'number' ? value.end - value.start : undefined;
    const detail = isList(value.frames) ? '#' + value.frames.map(f => obj(f).ordinal).join(', ') :
      typeof value.duration === 'number' ? Number(value.duration.toFixed(4)) + ' s' : count ? '#' + (Number(value.start) + 1) + '–' + value.end : '';
    target = join(name, detail);
  }
  else if (tool.name === 'file_move') target = [path, str(input.to)].filter(Boolean).join(' → ');
  else if (/^(?:internal|external)_browser_/u.test(tool.name)) {
    const page = state?.browser.find(page => page.id === input.id && page.sessionId === session.id);
    const view = result?.views?.find(view => view.type === 'webpage');
    const value = obj(result?.value);
    const name = view?.name || str(value.title) || page?.title || str(value.url) || page?.url;
    target = join(str(input.url) || name || str(input.title ?? input.windowId), str(input.selector ?? input.scope)) || target;
  } else if (tool.name.startsWith('document_')) {
    const view = documentToolView(session, tool);
    const page = integer(input.page);
    target = join(view?.name || path, page ? tr('page') + ' ' + page : undefined);
  } else if (/^(session|subtask)_/u.test(tool.name)) {
    const related = toolSession(state, tool);
    target = related?.name || str(obj(result?.value).name ?? input.name ?? input.session ?? input.request) || target;
  } else if (mcp) {
    target = 'MCP · ' + mcp[1];
  } else if (tool.name.startsWith('mcp_')) {
    target = join(str(input.server ?? input.id), str(input.uri ?? input.query ?? input.name)) || target;
  } else if (tool.name === 'file_read' && input.resource) {
    target = state?.resources.find(resource => resource.id === input.resource)?.name || target;
  } else if (/^(skill|prompt)_/u.test(tool.name)) {
    const entry = obj(result?.value);
    target = join(str(entry.directoryName ?? entry.name ?? input.name ?? input.id), path ?? str(entry.language ?? input.language));
  }
  else if (tool.name.startsWith('computer_')) target = tool.authorization?.targets[0]?.label || str(input.windowId ?? input.display) || '';
  else if (tool.name.includes('_terminal_')) {
    const value = obj(result?.value);
    const number = integer(value.number ?? result?.summary?.number)
      ?? state?.terminals.find(item => item.id === input.id && item.sessionId === session.id)?.number;
    const terminal = number ? tr('terminalTab', { number }) : undefined;
    if (isTerminalRun(tool.name)) target = join(terminal, str(input.command));
    else if (tool.name === 'external_terminal_connect') {
      const external = state?.externalTerminal;
      target = str(value.application) || external?.candidates.find(item => item.id === input.application)?.name ||
        (external?.pending?.sessionId === session.id ? external.pending.application.name : '');
    } else if (tool.name === 'external_terminal_list') target = str(obj(obj(value.connection).application).name) || '';
    else if (tool.name === 'external_terminal_open' && !terminal) target = str(input.cwd)
      || state?.workspaces.find(item => item.id === session.workspaceId)?.path || '';
    else target = terminal ?? str(value.title ?? input.cwd) ?? '';
  }
  if (tool.name === 'terminal_run' && !target) target = state?.workspaces.find(workspace => workspace.id === session.workspaceId)?.path ?? '';

  const { value, terminalJob, exit, signal, failure, status } = toolOutcome(tool);
  const shell = status === 'completed' && !terminalJob && tool.name.startsWith('external_terminal_')
    ? terminalShellStatus(value, tr) : undefined;
  const answered = tool.question?.answers;
  const questionStatus = tool.question && tr(!answered ? 'questionWaiting' : answered.some(Boolean) ? 'questionAnswered' : 'questionSkipped');
  const statusText = questionStatus ?? shell ?? (terminalJob && failure === 'timed-out' ? tr('toolTimedOut')
    : terminalJob && value.status === 'interrupted' ? tr('toolInterrupted')
    : terminalJob && value.status === 'uncertain' ? tr('uncertain')
    : terminalJob && value.status === 'running' ? tr('toolTerminalJobActive')
    : terminalJob && value.status === 'starting' ? tr('running')
    : exit !== undefined && (!failure || value.status === 'exited') ? tr('terminalExitStatus', { code: exit }) : (failure ? undefined : signal) ?? tr(
    failure === 'timed-out' ? 'toolTimedOut' : failure === 'cancelled' ? 'toolCancelled'
      : failure === 'interrupted' ? 'toolInterrupted' : status === 'permission' ? 'approvalWaiting' : status));
  return { title, target, status, statusText } as const;
}

export function goalCheckLog(state: Snapshot | undefined, session: Session, check: GoalCheck, tr: Translate, language: string) {
  const entries: { glyph?: string; text: string; statusText?: string }[] = [];
  for (const { item, evidence } of check.result?.skipped ?? []) {
    entries.push({ glyph: 'file-search', text: item + ' · ' + evidence });
  }
  const seen = new Set<string>();
  for (const step of check.steps ?? []) {
    if (step.kind !== 'assistant') continue;
    for (const call of step.tools) {
      if (call.name === 'goal_check_result') continue;
      const parent = call.name === 'goal_read_parent_turns';
      const { title, target, statusText } = describeTool(state, session, call, tr);
      const text = parent ? tr('goalReadTurn') : target && call.name !== 'terminal_run' ? title + ' · ' + target : title;
      const key = text + ' ' + statusText;
      if (seen.has(key)) continue;
      seen.add(key);
      entries.push({ glyph: parent ? 'messages-square' : call.name === 'terminal_run' ? 'terminal' : 'file-text', text, statusText });
    }
  }
  if (check.usage?.total !== undefined) entries.push({ text: tr('goalUsage') + ' · ' + check.usage.total.toLocaleString(language) });
  const missing = check.usageAttempts?.filter(attempt => attempt.usage?.total === undefined).length;
  if (missing) entries.push({ text: tr('providerUnreported') + ' · ' + missing });
  return entries;
}
