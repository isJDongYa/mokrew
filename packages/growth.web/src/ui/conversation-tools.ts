import { describeTool as describe, isTerminalRun, toolTitle as titleForTool } from '@mokrew/workbench/tool-ui';
export { approvalCapability } from '@mokrew/workbench/tool-ui';
import { obj, str } from '@mokrew/contracts/json-values';
import type { Session, ToolCall, ToolResult } from '@mokrew/contracts/schema';
import { answerText } from '@mokrew/contracts/questions';
import { toolFields, toolOutput } from './conversation-tool-output.js';
import { resourceTarget, resultTarget, toolOperation, toolTarget } from './conversation-tool-target.js';
import { button, element, icon, syncChildren, updateIconButton } from './dom.js';
import { renderMarkdown } from './markdown-renderer.js';
import type { Workbench } from './web.js';

export function toolTitle(app: Workbench, name: string): string {
  return titleForTool(name, (label, values) => app.tr(label, values));
}

export function describeTool(app: Workbench, session: Session, tool: ToolCall) {
  return describe(app.state, session, tool, (label, values) => app.tr(label, values));
}

export interface ToolGroup {
  element: HTMLElement;
  update: (tools: readonly ToolExecution[]) => void;
}

const recentToolCount = 3;

export function createToolGroup(app: Workbench): ToolGroup {
  const group = element('section', 'tool-event-list');
  const toggle = element('button', 'tool-history-toggle');
  const label = element('span');
  toggle.type = 'button';
  toggle.append(icon('chevron-right'), label);
  let expanded = false;
  let rows: HTMLElement[] = [];

  function showHistory(changed?: EventTarget | null): void {
    // Keep the original order even when a running or inspected row sits
    // between two older successes. Only the successes can disappear.
    const earlier: string[] = [];
    for (const [index, row] of rows.entries()) {
      const focused = row.contains(document.activeElement);
      const foldable = index < rows.length - recentToolCount && row.dataset.state === 'completed'
        && !row.hasAttribute('data-expanded') && (expanded || !focused || changed === row);
      if (foldable) earlier.push(row.id);
      const hidden = !expanded && foldable;
      // Closing a retained detail can move that row back into history.
      if (hidden && focused) {
        toggle.hidden = false;
        toggle.focus({ preventScroll: true });
      }
      if (row.hidden !== hidden) row.hidden = hidden;
    }
    toggle.hidden = !earlier.length;
    toggle.setAttribute('aria-expanded', String(expanded));
    if (toggle.hidden) { toggle.removeAttribute('aria-controls'); return }
    toggle.setAttribute('aria-controls', earlier.join(' '));
    label.textContent = app.tr(expanded ? 'hideEarlierTools' : 'showEarlierTools', { count: earlier.length });
  }
  toggle.addEventListener('click', () => {
    expanded = !expanded;
    showHistory();
  });
  group.addEventListener('tool-details-change', event => showHistory(event.target));
  return {
    element: group,
    update(tools) {
      rows = tools.map(tool => tool.element);
      syncChildren(group, [toggle, ...rows]);
      showHistory();
    },
  };
}

interface ToolViewState { detailsOpen: boolean; scrollTop?: number }
export interface ToolExecution {
  element: HTMLElement;
  setLiveOutput: (text: string) => void;
  state: () => ToolViewState;
  dispose: () => void;
}

function terminalText(text: string): string {
  return text.replace(/\x1b\[[0-?]*[ -/]*[@-~]/gu, '').replace(/\r\n?/gu, '\n');
}

function resultPager(app: Workbench, session: Session, resource: string, signal: AbortSignal, onPage: (text: string, last: boolean) => void) {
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

export function renderToolExecution(app: Workbench, session: Session, tool: ToolCall, previous?: ToolViewState): ToolExecution {
  const { input, result } = tool;
  const { status, statusText, title, target } = describeTool(app, session, tool);
  const operation = toolOperation(tool);
  const terminal = isTerminalRun(tool.name);
  const card = element('section', terminal ? 'toolrow terminal-execution' : 'toolrow');
  card.id = 'mokrew-tool-' + crypto.randomUUID();
  card.dataset.call = tool.id;
  card.dataset.state = status;
  card.dataset.operation = operation.color;
  const header = element('div', 'tool-summary');
  const summary = element('div', 'tool-summary-label');
  const name = element('span', 'tool-name', title);
  const operationIcon = icon(operation.icon);
  operationIcon.classList.add('tool-operation-icon');
  const meta = element('span', 'tool-target');
  const display = { app, session, root: app.state?.workspaces.find(workspace => workspace.id === session.workspaceId)?.path };
  meta.append(...toolTarget(display, tool, target));
  summary.append(name, meta);

  const state = element('span', 'tool-state');
  const stateText = element('span', '', statusText);
  const authorization = tool.authorization;
  if (authorization?.decision) {
    const label = app.tr(authorization.decision === 'allow' ? 'approvalGranted' : 'approvalDenied');
    const tag = element('span', 'tool-approval-status', label);
    if (authorization.scope) tag.title = label + ' · ' + app.tr(
      authorization.scope === 'workspace' ? 'approvalScopeWorkspace' : 'approvalScopeSession');
    state.append(tag);
  }
  stateText.hidden = authorization?.decision === 'deny' || (!terminal && status === 'completed' && statusText === app.tr('completed'));
  const glyph = { pending: 'clock', running: 'loader-circle', completed: 'check', failed: 'circle-x',
    permission: 'shield-question-mark', uncertain: 'triangle-alert' }[status];
  state.append(icon(glyph), stateText);
  if (stateText.hidden) state.setAttribute('aria-label', statusText);

  const body = element('div', 'tool-body');
  body.id = card.id + '-details';
  const output = element('div', 'tool-result');
  output.tabIndex = 0;
  output.setAttribute('aria-label', app.tr(terminal ? 'terminalOutput' : 'toolOutput'));
  const controller = new AbortController();
  const { signal } = controller;
  const disposeMarkdown: (() => void)[] = [];
  const imageUrls = new Set<string>();
  let ready = false;
  let fullResult = result;
  let live = '';
  let terminalStdout: HTMLElement | undefined;
  let terminalStderr: HTMLElement | undefined;
  let terminalMeta: HTMLElement | undefined;

  const markdown = (text: string, path?: string) => {
    const rendered = renderMarkdown(app, text, {
      variant: 'chat', file: path ? { resource: path, workspaceId: session.workspaceId, sessionId: session.id } : undefined,
    });
    disposeMarkdown.push(rendered.dispose);
    return rendered.element;
  };

  function paintTerminal(updateFields = false): void {
    if (!terminalStdout || !terminalStderr || !terminalMeta) return;
    const value = obj(fullResult?.value);
    const atEnd = output.scrollHeight - output.clientHeight - output.scrollTop < 18;
    const oneShotFailed = tool.name === 'terminal_run' && fullResult?.ok === false;
    terminalStdout.textContent = terminalText(str(value.stdout)
      ?? (oneShotFailed || fullResult?.detailResource ? '' : fullResult?.text ?? live));
    terminalStderr.textContent = terminalText(str(value.stderr)
      ?? (fullResult?.ok === false && !terminalStdout.textContent && !fullResult.detailResource ? fullResult.text : ''));
    if (updateFields) {
      const cwd = str(value.cwd ?? fullResult?.summary?.cwd ?? input.cwd)
        ?? (tool.name === 'terminal_run' ? display.root : app.state?.terminals.find(item =>
          item.id === input.id && item.sessionId === session.id)?.cwd);
      const fields = toolFields([[app.tr('toolWorkingDirectory'), cwd],
        [app.tr('toolShell'), str(value.shell)], [app.tr('toolHost'), str(value.host)]]);
      terminalMeta.replaceChildren(...(fields ? [fields] : []));
      terminalMeta.hidden = !fields;
    }
    if (atEnd) output.scrollTop = output.scrollHeight;
  }

  function paintOutput(): void {
    if (tool.question) {
      const { questions, answers } = tool.question;
      const list = element('dl', 'question-history');
      questions.forEach(({ question }, i) => {
        list.append(element('dt', '', question));
        const answer = answers?.[i];
        if (answers) list.append(element('dd', '', answer ? answerText(answer) : app.tr('questionSkipped')));
      });
      output.replaceChildren(list);
      return;
    }
    if (terminal) { paintTerminal(true); return }
    for (const dispose of disposeMarkdown.splice(0)) dispose();
    const content = fullResult && toolOutput(display, tool, fullResult, markdown);
    output.replaceChildren(...(content ? [content] : []));
    if (!content && fullResult && !fullResult.detailResource && !fullResult.resources?.length && !fullResult.outputFiles?.length) {
      output.append(element('p', 'tool-output-note', app.tr('toolNoOutput')));
    }
    output.hidden = !output.childElementCount;
  }

  function appendResources(): void {
    if (!result) return;
    const resources = new Set((result.resources ?? []).filter(id => id !== result.detailResource
      && !result.outputFiles?.some(file => file.resource === id)));
    const attachments = element('div', 'tool-attachments');
    for (const id of resources) {
      const asset = app.state?.resources.find(resource => resource.id === id);
      const link = resourceTarget(display, id, asset?.name ?? app.tr('toolOutput'));
      if (asset?.mediaOrigin === 'generated') { attachments.append(link); continue }
      if (asset?.mime.startsWith('image/')) {
        const figure = element('figure', 'tool-image');
        const image = element('img');
        image.alt = asset.name;
        const caption = element('figcaption');
        caption.append(link);
        figure.append(image, caption);
        attachments.append(figure);
        void app.resourceBlob(id, signal).then(blob => {
          if (signal.aborted) return;
          const url = URL.createObjectURL(blob);
          imageUrls.add(url);
          image.src = url;
        }).catch(() => {
          if (!signal.aborted) image.replaceWith(element('p', 'tool-output-note', app.tr('imageLoadFailed')));
        });
      } else if (asset?.mediaOrigin === 'observation' && /^(audio|video)\//u.test(asset.mime)) {
        const player = asset.mime.startsWith('audio/') ? element('audio') : element('video');
        player.controls = true;
        player.preload = 'metadata';
        player.setAttribute('aria-label', asset.name);
        attachments.append(player, link);
        void app.resourceBlob(id, signal).then(blob => {
          if (signal.aborted) return;
          const url = URL.createObjectURL(blob);
          imageUrls.add(url);
          player.src = url;
        }).catch(() => { if (!signal.aborted) player.remove() });
      } else attachments.append(link);
    }
    for (const view of result.views?.slice(1) ?? []) attachments.append(resultTarget(display, view));
    if (attachments.childElementCount) body.append(attachments);
  }

  function fillBody(): void {
    if (ready) return;
    ready = true;
    if (terminal) {
      terminalMeta = element('div');
      body.append(terminalMeta);
      const content = element('pre', 'tool-output terminal-execution-content');
      const command = str(input.command);
      if (command) content.append(element('span', 'terminal-execution-command', '$ ' + command));
      terminalStdout = element('span', 'terminal-execution-stdout');
      terminalStderr = element('span', 'terminal-execution-stderr');
      content.append(terminalStdout, terminalStderr);
      output.classList.add('terminal-execution-viewport');
      output.append(content);
    }
    body.append(output);
    paintOutput();
    if (result?.detailResource) {
      const pages: string[] = [];
      const reader = resultPager(app, session, result.detailResource, signal, (text, last) => {
        if (!last) { pages.push(text); return }
        const restored = JSON.parse(pages.join('') + text) as ToolResult;
        if (!restored || typeof restored.ok !== 'boolean' || typeof restored.text !== 'string') {
          throw new Error(app.tr('toolResultUnavailable'));
        }
        pages.length = 0;
        fullResult = restored;
        paintOutput();
        stateText.textContent = describeTool(app, session, { ...tool, result: restored }).statusText;
      });
      body.append(reader.controls);
      reader.open();
    }
    appendResources();
    for (const file of result?.outputFiles ?? []) {
      const section = element('section', 'tool-output-file');
      const text = element('pre', 'tool-output', terminalText(file.preview));
      const reader = resultPager(app, session, file.resource, signal, page => {
        text.textContent = terminalText(page);
        text.scrollTop = 0;
      });
      section.append(element('h4', 'tool-section-title', file.name), text, reader.controls);
      body.append(section);
    }
    if (previous?.detailsOpen && previous.scrollTop) {
      const scrollTop = previous.scrollTop;
      queueMicrotask(() => { if (!signal.aborted) output.scrollTop = scrollTop });
    }
  }

  const disclosure = button(app.tr('toolDetails'), () => setDetails(body.hidden), 'chevron-right', 'tool-disclosure');
  disclosure.setAttribute('aria-controls', body.id);
  function setDetails(open: boolean): void {
    body.hidden = !open;
    card.toggleAttribute('data-expanded', open);
    disclosure.setAttribute('aria-expanded', String(open));
    updateIconButton(disclosure, app.tr(open ? 'fold' : 'toolDetails'), open ? 'chevron-down' : 'chevron-right');
    if (open) fillBody();
    else for (const media of body.querySelectorAll<HTMLMediaElement>('audio, video')) media.pause();
    if (card.isConnected) card.dispatchEvent(new Event('tool-details-change', { bubbles: true }));
  }
  header.addEventListener('click', event => {
    // Updating the disclosure replaces its icon before the click bubbles here.
    if (event.defaultPrevented || event.composedPath().some(node => node instanceof Element && node.matches('a, button'))) return;
    const selection = window.getSelection();
    if (selection && !selection.isCollapsed && selection.containsNode(header, true)) return;
    setDetails(body.hidden);
  });
  header.append(operationIcon, summary, state, disclosure);
  card.append(header, body);
  setDetails(previous?.detailsOpen ?? false);
  return {
    element: card,
    setLiveOutput(text) { if (text !== live) { live = text; paintTerminal() } },
    state: () => ({ detailsOpen: !body.hidden, scrollTop: output.scrollTop }),
    dispose() {
      controller.abort();
      disposeMarkdown.forEach(dispose => dispose());
      for (const url of imageUrls) URL.revokeObjectURL(url);
    },
  };
}
