import { array, integer, obj, str } from '@mokrew/contracts/json-values';
import type { ApprovalTarget, ResultView, Session, ToolCall, ToolResult } from '@mokrew/contracts/schema';
import type { Label } from '@mokrew/workbench/workbench-ui';
import { structuredToolOutput, toolFields } from './conversation-tool-output.js';
import { button, element, icon, resourceIcon, updateIconButton } from './dom.js';
import { workspacePathLabel } from './file-search-hit.js';
import { renderMarkdown, renderResultChart } from './markdown-renderer.js';
import type { RenderedMarkdown } from './markdown-renderer.js';
import type { Workbench } from './web.js';

const toolLabels: Record<string, Label> = {
  file_list: 'listFiles', file_read: 'readFile', file_write: 'writeFile', file_search: 'search',
  file_replace: 'replaceText', file_mkdir: 'createFolder', file_replace_all: 'replaceAll', file_delete: 'delete',
  file_inspect: 'inspectFile', file_move: 'moveFile', file_attach: 'attachFile', resource_read: 'readAttachment',
  terminal_run: 'runCommand', browser_open: 'openPage', browser_navigate: 'openPage', browser_read: 'readPage',
  browser_click: 'pageClick', browser_type: 'pageInput', browser_screenshot: 'capturePage', browser_download: 'downloadLink', browser_upload: 'upload',
  document_open: 'openDocument', document_read: 'readDocument', document_render: 'renderDocument',
  document_edit: 'editDocument', document_save: 'saveDocument', document_export: 'exportDocument',
  session_create: 'createPeerSession', session_send: 'sendToSession', session_tree: 'readSessionTree',
  session_read_turns: 'readSessionTurns', session_wait: 'waitForSession', session_stop: 'stopSession',
  subtask_create: 'delegateTask', subtask_list: 'listSubtasks', subtask_read_turns: 'readSubtaskTurns',
  subtask_send: 'sendToSubtask', subtask_wait: 'waitForSubtask', subtask_stop: 'stopSubtask',
  skill_read: 'readSkill', skill_file: 'readSkillFile', mcp_tool_list: 'listMcpTools', mcp_resource_list: 'listMcpResources',
  mcp_tool_call: 'callMcpTool', mcp_resource_read: 'readMcpResource',
  computer_focus: 'approvalFocusWindow', computer_act: 'approvalDesktopInput',
  document_create_docx: 'approvalCreateDocx', document_create_xlsx: 'approvalCreateXlsx',
  document_create_pptx: 'approvalCreatePptx', document_create_pdf: 'approvalCreatePdf',
};
export function approvalCapability(target?: ApprovalTarget): [Label, Label] | undefined {
  if (target?.capability === 'browser.tab') return ['approvalBrowserTab', 'approvalBrowserTabHelp'];
  if (target?.capability === 'computer.control') return ['approvalComputerWindow', 'approvalComputerWindowHelp'];
}

export function resourceLinks(app: Workbench, ids: string[], session: Session): HTMLElement[] {
  const root = app.state?.workspaces.find(workspace => workspace.id === session.workspaceId)?.path;
  return [...new Set(ids)].map(id => {
    const resource = app.state?.resources.find(resource => resource.id === id);
    const path = resource?.sourcePath && workspacePathLabel(resource.sourcePath, root);
    const label = path && path !== resource?.sourcePath ? path : resource?.name ?? id;
    const result = button(label, () => app.act(() => app.openResource(id, session)), undefined, 'conversation-attachment');
    result.title = resource?.sourcePath ?? label;
    result.replaceChildren(resourceIcon(resource?.name ?? label, resource?.mime), element('span', '', label));
    return result;
  });
}

function targetSession(app: Workbench, tool: ToolCall): Session | undefined {
  if (!tool.result?.ok || !/^(session|subtask)_/u.test(tool.name)) return undefined;
  const result = obj(tool.result.value);
  const id = str(result.sessionId ?? result.id ?? tool.input.session);
  const found = id && app.session(id);
  return found && !found.archive ? found : undefined;
}

export function toolTitle(app: Workbench, name: string): string {
  return Object.hasOwn(toolLabels, name) ? app.tr(toolLabels[name]!) : name;
}

export function describeTool(app: Workbench, session: Session, tool: ToolCall) {
  const { input, result } = tool;
  const title = tool.name === 'terminal_run' && input.command === undefined ? app.tr('queryEnvironment')
    : (tool.name === 'mcp_tool_call' ? str(input.name) : undefined) || toolTitle(app, tool.name);
  const path = str(input.path);
  const query = str(input.query ?? input.search);
  let target = str(input.path ?? input.url ?? input.query ?? input.command ?? input.resource ?? input.id) || '';
  const join = (...parts: (string | undefined)[]) => parts.filter(Boolean).join(' · ');
  if (tool.name === 'file_search' || tool.name === 'file_replace_all') target = join(query, path);
  else if (tool.name === 'file_move') target = [path, str(input.to)].filter(Boolean).join(' → ');
  else if (tool.name.startsWith('browser_')) {
    const page = app.state?.browser.find(page => page.id === input.id && page.sessionId === session.id);
    const view = result?.views?.find(view => view.type === 'webpage');
    const value = obj(result?.value);
    const name = view?.name || str(value.title) || page?.title || str(value.url) || page?.url;
    target = join(str(input.url) || name, str(input.selector ?? input.path)) || target;
  } else if (tool.name.startsWith('document_')) {
    const view = result?.views?.find(view => view.type === 'document');
    const page = integer(input.page);
    target = join(view?.name || path || str(input.id), page ? app.tr('page') + ' ' + page : undefined) || target;
  } else if (/^(session|subtask)_/u.test(tool.name)) {
    const related = targetSession(app, tool);
    target = related?.name || str(obj(result?.value).name ?? input.name ?? input.session ?? input.request) || target;
  } else if (tool.name.startsWith('mcp_')) {
    target = join(str(input.server), str(input.uri)) || target;
  } else if (tool.name === 'resource_read' || (tool.name === 'file_read' && input.resource)) {
    target = app.state?.resources.find(resource => resource.id === (input.resource ?? input.id))?.name || target;
  } else if (tool.name === 'skill_file') target = join(str(input.id), path);
  if (tool.name === 'terminal_run' && !target) target = app.state?.workspaces.find(workspace => workspace.id === session.workspaceId)?.path ?? '';

  const status = tool.state === 'done' ? result?.ok ? 'completed' : 'failed' : tool.state;
  const value = { ...obj(result?.summary), ...obj(result?.value) };
  const exit = tool.name === 'terminal_run' && typeof value.code === 'number' ? value.code : undefined;
  const signal = tool.name === 'terminal_run' ? str(value.signal) : undefined;
  const failure = result?.failure ?? tool.uncertainty;
  const statusText = exit !== undefined ? app.tr('terminalExitStatus', { code: String(exit) }) : signal ?? app.tr(
    failure === 'timed-out' ? 'toolTimedOut' : failure === 'cancelled' ? 'toolCancelled'
      : failure === 'interrupted' ? 'toolInterrupted' : status === 'permission' ? 'approvalWaiting' : status);
  return { title, target, status, statusText };
}

interface TranscriptState { expanded: boolean; scrollTop: number; pinned: boolean }
interface ToolViewState { detailsOpen: boolean; parametersOpen?: boolean; transcript?: TranscriptState }
export interface ToolExecution {
  element: HTMLElement;
  setLiveOutput: (text: string) => void;
  state: () => ToolViewState;
  dispose: () => void;
}

function terminalOutput(text: string): string {
  return text.replace(/\x1b\[[0-?]*[ -/]*[@-~]/gu, '').replace(/\r\n?/gu, '\n');
}

function resultPager(app: Workbench, session: Session, resource: string, signal: AbortSignal,
  onPage: (text: string, last: boolean) => void) {
  const controls = element('div', 'tool-load-state');
  const status = element('span', 'muted');
  status.setAttribute('role', 'status');
  let cursor: string | null | undefined;
  const more = button(app.tr('toolReadOutput'), () => { void load() }, undefined, 'tool-file-link');
  controls.append(status, more);
  async function load(): Promise<void> {
    if (cursor === null || more.disabled || signal.aborted) return;
    more.disabled = true;
    status.textContent = app.tr('toolResultLoading');
    try {
      const page = await app.filePage({ resource, cursor, maxBytes: 16_384 }, { session: session.id }, signal);
      if (signal.aborted) return;
      const next = page.page!.nextCursor;
      onPage(page.text, next === null);
      cursor = next;
      status.textContent = '';
      more.textContent = app.tr('nextPage');
      more.setAttribute('aria-label', app.tr('nextPage'));
      controls.hidden = next === null;
    } catch {
      if (signal.aborted) return;
      status.textContent = app.tr('toolResultUnavailable');
      more.textContent = app.tr('toolResultRetry');
      more.setAttribute('aria-label', app.tr('toolResultRetry'));
    } finally { more.disabled = false }
  }
  return { controls, open: () => { if (cursor === undefined) void load() } };
}

function createTerminalTranscript(app: Workbench, command: string, tool: ToolCall, onExpand: () => void, previous?: TranscriptState) {
  const transcript = element('div', 'terminal-execution-transcript');
  const viewport = element('div', 'terminal-execution-viewport');
  viewport.tabIndex = 0;
  viewport.setAttribute('aria-label', app.tr('terminalOutput'));
  viewport.id = 'echo-terminal-output-' + crypto.randomUUID();
  const content = element('pre');
  const stdout = element('span', 'terminal-execution-stdout');
  const stderr = element('span', 'terminal-execution-stderr');
  if (command) content.append(element('span', 'terminal-execution-command', '$ ' + command));
  content.append(stdout, stderr);
  viewport.append(content);

  let expanded = previous?.expanded ?? false;
  let pinned = previous?.pinned ?? true;
  let scrollTop = previous?.scrollTop ?? 0;
  let liveOutput = '';
  let finished = tool.result;
  const toggle = button(app.tr('expand'), () => {
    expanded = !expanded;
    updateExpanded();
    measure();
    if (expanded) onExpand();
  }, 'chevron-down', 'terminal-execution-expand');
  toggle.setAttribute('aria-controls', viewport.id);
  toggle.hidden = true;
  transcript.append(viewport, toggle);

  function updateExpanded(): void {
    viewport.toggleAttribute('data-expanded', expanded);
    toggle.setAttribute('aria-expanded', String(expanded));
    updateIconButton(toggle, app.tr(expanded ? 'fold' : 'expand'), expanded ? 'chevron-up' : 'chevron-down');
  }
  function measure(): void {
    if (!viewport.clientHeight) return;
    toggle.hidden = viewport.scrollHeight <= 160;
    viewport.scrollTop = pinned ? viewport.scrollHeight : scrollTop;
  }
  viewport.addEventListener('scroll', () => {
    scrollTop = viewport.scrollTop;
    pinned = viewport.scrollHeight - viewport.clientHeight - scrollTop < 12;
  });
  const resize = new ResizeObserver(measure);
  resize.observe(viewport);
  resize.observe(content);
  updateExpanded();

  function paint(): void {
    const result = obj(finished?.value);
    stdout.textContent = terminalOutput(str(result.stdout) ?? (finished?.ok === false ? '' : finished?.text ?? liveOutput));
    stderr.textContent = terminalOutput(str(result.stderr) ?? (finished?.ok === false ? finished.text : ''));
    measure();
  }
  paint();
  return {
    element: transcript,
    setLiveOutput(text: string) { if (liveOutput !== text) { liveOutput = text; paint() } },
    setResult(result: ToolResult) { finished = result; paint() },
    state: (): TranscriptState => ({ expanded, pinned, scrollTop }),
    dispose: () => resize.disconnect(),
  };
}

export function renderToolExecution(app: Workbench, session: Session, tool: ToolCall, previous?: ToolViewState): ToolExecution {
  const { input, result } = tool;
  const terminal = tool.name === 'terminal_run' && input.command !== undefined;
  const { status, statusText, title, target } = describeTool(app, session, tool);
  const card = element('div', terminal ? 'toolrow terminal-execution' : 'toolrow');
  card.dataset.call = tool.id;
  card.dataset.state = status;
  const header = element('div', 'tool-summary');
  const name = element('span', 'tool-name');
  if (terminal) name.append(icon('square-terminal'));
  name.append(element('span', '', title));
  name.title = tool.name;
  const root = app.state?.workspaces.find(workspace => workspace.id === session.workspaceId)?.path;
  const availableView = (view: ResultView) => view.type !== 'webpage'
    || app.state?.browser.some(page => page.id === view.resource && page.sessionId === session.id) === true;
  const views = result?.views ?? [];
  const inlineView = views.find(availableView);
  const related = targetSession(app, tool);
  const file = tool.name === 'file_read' && inlineView?.type === 'file' ? inlineView : undefined;
  const from = file ? integer(input.from) : undefined;
  const attachment = tool.name === 'resource_read' || tool.name === 'file_read'
    ? app.state?.resources.find(resource => resource.id === (input.resource ?? input.id)) : undefined;

  const openView = (view: ResultView) => app.act(() => {
    if (!availableView(view)) throw new Error(app.tr('toolUnavailablePage'));
    if (view === file && from) return app.openPath(view.resource, session.workspaceId, { line: from, column: 1 }, { sessionId: session.id });
    return app.openResult(view, session.workspaceId, session.id);
  });
  const linkView = (view: ResultView) => {
    const link = button(view.name, () => openView(view), undefined, 'tool-file-link');
    link.title = view.type === 'file' ? view.resource : view.name;
    return link;
  };
  const meta = element('span', 'tool-target');
  if (terminal) {
    meta.textContent = str(input.cwd) || root || '';
    meta.title = meta.textContent;
  } else if (inlineView) {
    meta.title = inlineView.type === 'file' ? inlineView.resource : target;
    if (inlineView.type === 'file') {
      const path = workspacePathLabel(inlineView.resource, root);
      if (path.endsWith(inlineView.name) && path !== inlineView.name) {
        meta.append(element('span', 'tool-path-prefix', path.slice(0, -inlineView.name.length)));
      }
    }
    meta.append(linkView(inlineView));
    if (from) meta.append(element('span', '', ':' + from));
  } else if (related && related.id !== session.id) {
    meta.append(button(related.name, () => app.act(() => app.openSession(related.id)), undefined, 'tool-file-link'));
  } else {
    meta.title = target;
    meta.textContent = target.split('\n')[0]!;
  }
  const state = element('span', 'tool-state');
  const stateText = element('span', '', statusText);
  const authorization = tool.authorization;
  if (authorization && 'targets' in authorization && authorization.decision) {
    const label = app.tr(authorization.decision === 'allow' ? 'approvalGranted' : 'approvalDenied');
    const tag = element('span', 'tool-approval-status', label);
    if (authorization.scope) tag.title = label + ' · ' + app.tr(
      authorization.scope === 'workspace' ? 'approvalScopeWorkspace' : 'approvalScopeSession');
    state.append(tag);
  }
  stateText.hidden = !terminal && status === 'completed' || authorization?.decision === 'deny';
  state.hidden = stateText.hidden && !state.childElementCount;
  state.append(stateText);

  const body = element('div', 'tool-body');
  body.id = 'echo-tool-details-' + crypto.randomUUID();
  body.tabIndex = 0;
  const controller = new AbortController();
  const output = element('section', 'tool-detail-section');
  const outputText = element('div', 'tool-result');
  outputText.tabIndex = 0;
  outputText.setAttribute('aria-label', app.tr('toolOutput'));
  const raw = element('details', 'tool-raw');
  const rawOutput = element('pre', 'tool-parameters');
  const showError = !terminal && result?.ok === false && Boolean(result.text);
  let ready = false;
  const pages: string[] = [];
  let fullResult: ToolResult | undefined;
  let transcript: ReturnType<typeof createTerminalTranscript> | undefined;
  let markdown: RenderedMarkdown | undefined;

  function paintOutput(): void {
    const visible = fullResult ?? result;
    markdown?.dispose();
    markdown = undefined;
    outputText.replaceChildren();
    outputText.scrollTop = 0;
    output.hidden = true;
    if (terminal) return;
    if (pages.length && !fullResult) {
      outputText.append(element('pre', 'tool-output', pages.at(-1)));
      output.hidden = false;
      return;
    }
    if (!visible?.ok) return;
    const view = renderResultChart(visible.value) ?? structuredToolOutput(app, session, tool, visible);
    if (view) outputText.append(view);
    else {
      const replies = ['subtask_wait', 'session_wait'].includes(tool.name)
        ? array(obj(visible.value).replies).filter((text): text is string => typeof text === 'string').join('\n\n') : '';
      const isMarkdown = /\.(?:md|markdown)$/iu.test(file?.resource ?? attachment?.name ?? '')
        || attachment?.mime === 'text/markdown' || tool.name === 'skill_read'
        || tool.name === 'skill_file' && !visible.resources?.length && /\.(?:md|markdown)$/iu.test(str(input.path) ?? '');
      const text = replies || visible.text;
      if (text.trim() && (replies || text !== inlineView?.resource)) {
        if ((isMarkdown || replies) && (fullResult || !result?.detailResource)) {
          const path = file?.resource ?? attachment?.sourcePath;
          markdown = renderMarkdown(app, text, { variant: 'chat', file: path ? {
            resource: path, workspaceId: session.workspaceId, sessionId: session.id,
          } : undefined });
          outputText.append(markdown.element);
        } else outputText.append(element('pre', 'tool-output', text));
      }
    }
    output.hidden = !outputText.childElementCount;
  }
  function paintRaw(): void {
    if (!raw.open) return;
    const answer = fullResult ?? result;
    rawOutput.textContent = !fullResult && pages.length ? pages.at(-1)! : answer ? JSON.stringify(answer, null, 2) : '';
  }
  const detailsReader = result?.detailResource ? resultPager(app, session, result.detailResource, controller.signal, (text, last) => {
    if (last) {
      const restored = JSON.parse(pages.join('') + text) as ToolResult;
      if (!restored || typeof restored.ok !== 'boolean' || typeof restored.text !== 'string') {
        throw new Error(app.tr('toolResultUnavailable'));
      }
      fullResult = restored;
      pages.length = 0;
      transcript?.setResult(restored);
      if (terminal) stateText.textContent = describeTool(app, session, { ...tool, result: restored }).statusText;
      if (showError) error.textContent = restored.text;
    } else pages.push(text);
    paintOutput();
    paintRaw();
  }) : undefined;
  function fillBody(): void {
    if (ready) return;
    ready = true;
    const known = toolFields([[app.tr('toolPath'), str(input.path)], [app.tr('url'), str(input.url)],
      [app.tr('find'), str(input.query ?? input.search)], [app.tr('toolSelector'), str(input.selector)]]);
    if (known) {
      const section = element('section', 'tool-detail-section');
      section.append(element('div', 'tool-section-title', app.tr('toolParameters')), known);
      body.append(section);
    }
    output.append(element('div', 'tool-section-title', app.tr('toolOutput')), outputText);
    if (!terminal && detailsReader) body.append(detailsReader.controls);
    body.append(output);
    paintOutput();
    raw.open = previous?.parametersOpen ?? false;
    const rawSummary = element('summary');
    rawSummary.append(icon('file-json'), document.createTextNode(app.tr('toolRaw')), icon('chevron-down'));
    raw.append(rawSummary, element('div', 'tool-section-title', app.tr('toolParameters')),
      element('pre', 'tool-parameters', JSON.stringify(input, null, 2)));
    if (result) {
      raw.append(element('div', 'tool-section-title', app.tr('toolReturnedData')));
      if (result.detailResource) raw.append(...resourceLinks(app, [result.detailResource], session));
      raw.append(rawOutput);
    }
    raw.addEventListener('toggle', paintRaw);
    paintRaw();
    body.append(raw);
    detailsReader?.open();
  }
  const disclosure = button(app.tr('toolDetails'), () => setDetails(body.hidden), terminal ? 'file-json' : 'chevron-down', 'tool-disclosure');
  disclosure.setAttribute('aria-controls', body.id);
  function setDetails(open: boolean): void {
    body.hidden = !open;
    disclosure.setAttribute('aria-expanded', String(open));
    if (open) fillBody();
    else for (const media of body.querySelectorAll<HTMLMediaElement>('audio, video')) media.pause();
  }
  header.append(name, meta, state, disclosure);
  card.append(header);

  if (terminal) {
    transcript = createTerminalTranscript(app, str(input.command) ?? '', tool, () => detailsReader?.open(), previous?.transcript);
    card.append(transcript.element);
    if (detailsReader) card.append(detailsReader.controls);
  }
  const error = element('pre', 'tool-error', result?.text);
  if (showError) card.append(error);
  const links = element('div', 'actions tool-links');
  links.append(...resourceLinks(app, result?.resources?.filter(id => id !== result.detailResource) ?? [], session));
  for (const view of views) {
    if (view !== inlineView && availableView(view)) links.append(linkView(view));
  }
  if (links.childElementCount) card.append(links);
  for (const file of result?.outputFiles ?? []) {
    const entry = element('details', 'tool-raw');
    const text = element('pre', 'tool-result tool-output', file.preview);
    const reader = resultPager(app, session, file.resource, controller.signal, page => {
      text.textContent = page;
      text.scrollTop = 0;
    });
    entry.append(element('summary', '', file.name), text, reader.controls);
    entry.addEventListener('toggle', () => { if (entry.open) reader.open() });
    card.append(entry);
  }
  card.append(body);
  setDetails(previous?.detailsOpen ?? false);
  if (previous?.transcript?.expanded) detailsReader?.open();
  return {
    element: card, setLiveOutput: text => transcript?.setLiveOutput(text),
    state: () => ({ detailsOpen: !body.hidden, parametersOpen: raw.open, transcript: transcript?.state() }),
    dispose: () => { controller.abort(); transcript?.dispose(); markdown?.dispose() },
  };
}
