import type { Input, MediaBlock, Receipt, Session, ToolCall, Turn } from '@mokrew/contracts/schema';
import { referenceLabel } from '@mokrew/contracts/references';
import { canAssociateWorkspace, checkingGoal, resumableTurn } from '@mokrew/contracts/schema';
import { confirmSubmission, turnOutcomeLabel, withoutSubmission } from '@mokrew/workbench/session-ui';
import { approvalForSession } from '@mokrew/workbench/approval-ui';
import type { TurnDiagnostic } from '@mokrew/workbench/session-ui';
import { sessionTreeRows } from '@mokrew/workbench/workbench';
import type { Tab } from '@mokrew/workbench/workbench';
import { button, cursor, element, icon, syncChildren } from './dom.js';
import type { Anchor, MenuAction } from './dom.js';
import type { Panel } from './panels.js';
import type { Workbench } from './web.js';
import { renderMedia, mediaStatus } from './conversation-media.js';
import { createComposer } from './composer.js';
import { goalFooter } from './session-goal.js';
import { createApprovalCard } from './approval-card.js';
import { createQuestionCard } from './question-card.js';
import { pendingQuestions } from '@mokrew/contracts/questions';
import { createMcpInputCard } from './mcp-input.js';
import { createThought, type ThoughtView } from './conversation-thought.js';
import { createToolGroup, describeTool, renderToolExecution, type ToolGroup } from './conversation-tools.js';
import type { ToolExecution } from './conversation-tools.js';
import { markdownPlainText } from './markdown-engine.js';
import { renderMarkdown } from './markdown-renderer.js';
import type { RenderedMarkdown } from './markdown-renderer.js';
import { openPathPicker } from './path-picker.js';
import { openTemplatePicker } from './template-picker.js';

export function createTreeView(app: Workbench, root: HTMLElement): Panel {
  const list = element('div', 'tree');
  root.append(list);
  const headerAction = button(app.tr('addWorkspace'), () => openPathPicker(app, {
    kind: 'directory', title: app.tr('pickerWorkspace'), accept: app.tr('pickerFolderAccept'),
    workspace: app.state?.selectedWorkspaceId,
    async confirm([path]) {
      const workspace = await app.api<{ id: string }>('workspace.add', { path });
      await app.api('workspace.select', { id: workspace.id });
    },
    accepted: () => app.refresh(),
  }), 'folder-plus', 'window-action');
  headerAction.setAttribute('aria-haspopup', 'dialog');
  let latest = '';
  let lastSelection: string | undefined;
  const update = (forced = false) => {
    const data = app.state?.sessions.filter(session => !session.archive) ?? [];
    const workspaces = app.state?.workspaces ?? [];
    const defaultId = app.state?.defaultWorkspaceId;
    const waiting = new Set(data.filter(item => item.activeTurnId && approvalForSession(app.state, item)).map(item => item.id));
    const questions = new Set(data.filter(item => pendingQuestions(item).length).map(item => item.id));
    const recent = JSON.stringify([app.selectedSession, defaultId, workspaces, [...app.folds], [...waiting], [...questions], data.map(item => [
      item.id, item.name, item.parentId, item.workspaceId, item.activeTurnId, item.goal?.checkingTurnId, item.queue.length, item.turns.at(-1)?.status,
    ])]);
    if (!forced && latest === recent) return;
    latest = recent;
    const scroll = root.scrollTop;
    const focused = list.contains(document.activeElement) ? (document.activeElement as HTMLElement) : undefined;
    const focusedKey = focused?.closest<HTMLElement>('[data-tree-key]')?.dataset.treeKey;
    const focusedLabel = focused?.getAttribute('aria-label');
    let restore = () => {};
    const current = app.selectedSession;
    const selectionChanged = lastSelection !== current;
    lastSelection = current;
    let selection: HTMLElement | undefined;
    list.replaceChildren();
    for (const item of sessionTreeRows(workspaces, data, app.folds, defaultId)) {
      const { key, depth, expandable } = item;
      const session = item.kind === 'session' ? item.session : undefined;
      const workspace = item.kind === 'workspace' ? item.workspace : undefined;
      const name = session?.name ?? workspace?.name ?? app.tr('unassignedWorkspace');
      const row = element('div', session ? 'row tree-row' : 'row tree-row workspace-row');
      row.dataset.treeKey = key;
      if (session) row.dataset.session = session.id;
      else row.dataset.workspace = workspace?.id ?? '';
      row.style.setProperty('--depth', String(Math.min(depth, 8)));
      const folded = app.folds.has(key);
      const toggleRow = () => {
        if (folded) app.folds.delete(key); else app.folds.add(key);
        app.saveFolds();
        update(true);
      };
      const toggle = button(app.tr(folded ? 'expand' : 'fold'), toggleRow, folded ? 'chevron-right' : 'chevron-down', 'tree-toggle');
      if (expandable) toggle.setAttribute('aria-expanded', String(!folded));
      const label = button(name, () => session ? app.openSession(session.id) : toggleRow(), undefined, 'tree-label');
      label.title = name;
      label.replaceChildren(icon(session ? 'message-square' : folded ? 'folder' : 'folder-open'), element('span', '', name));
      if (!session) label.setAttribute('aria-expanded', String(!folded));
      const create = () => app.newSession({ workspace: workspace?.id });
      const commands = (anchor: Anchor) => {
        const actions: MenuAction[] = session ? [
          { label: app.tr('open'), icon: 'message-square', run: () => app.openSession(session.id) },
          { label: app.tr('rename'), icon: 'pencil-line', run: () => app.form(anchor, [{ id: 'name', label: app.tr('name'), value: session.name }],
            fields => app.api('session.rename', { id: session.id, name: fields.name })) },
          { label: app.tr('stop'), icon: 'square', disabled: !session.activeTurnId && !checkingGoal(session),
            run: () => app.act(() => app.api('session.stop', { id: session.id })) },
          { label: app.tr('archive'), icon: 'archive', run: () => app.act(() => app.api('session.archive.add', { id: session.id })) },
        ] : [
          { label: app.tr('newSession'), icon: 'plus', run: create },
        ];
        if (session && canAssociateWorkspace(session)) {
          const items = workspaces.filter(workspace => workspace.id !== session.workspaceId);
          if (items.length) actions.splice(3, 0, {
            label: app.tr('associateWorkspace'), icon: 'folder-open', run: () => {},
            children: items.map(workspace => ({ label: workspace.name, run: () => app.act(() => app.api('session.associate', {
              id: session.id, workspace: workspace.id,
            })) })),
          });
        }
        if (workspace) actions.push(
          { label: app.tr('useToolWorkspace'), icon: 'folder-open', disabled: workspace.id === app.state?.selectedWorkspaceId,
            run: () => app.act(async () => { await app.api('workspace.select', { id: workspace.id }); await app.refresh() }) },
        );
        if (workspace && workspace.id !== defaultId) actions.push(
          { label: app.tr('removeWorkspace'), icon: 'trash-2', danger: true, separated: true, run: () => app.popups.menu(anchor, [
            { label: app.tr('removeWorkspace') + ' ' + name, danger: true,
              run: () => app.act(async () => { await app.api('workspace.delete', { id: workspace.id }); await app.refresh() }) },
            { label: app.tr('cancel'), run: () => {} },
          ]) },
        );
        app.popups.menu(anchor, actions, { caption: name, session: Boolean(session) });
      };
      const more = button(app.tr('more'), event => commands(event.currentTarget as HTMLElement), 'ellipsis', 'tree-more');
      more.setAttribute('aria-haspopup', 'menu');
      const state = checkingGoal(session) ? 'checking' : session?.turns.find(turn => turn.id === session.activeTurnId)?.status;
      if (expandable) row.append(toggle);
      row.append(label);
      if (session && (waiting.has(session.id) || questions.has(session.id))) {
        const approval = waiting.has(session.id);
        const description = app.tr(approval ? 'approvalWaiting' : 'questionWaiting');
        label.title = name + ' · ' + description;
        label.setAttribute('aria-description', description);
        const marker = icon(approval ? 'shield-question-mark' : 'message-circle-question-mark');
        marker.classList.add(approval ? 'tree-approval' : 'tree-question');
        label.append(marker);
      }
      if (state && session && !waiting.has(session.id)) {
        const dot = element('span', 'dot');
        dot.title = app.tr(state === 'checking' ? 'goalChecking' : state === 'stopping' ? 'stopping' : 'running');
        row.append(dot);
      }
      if (!session) row.append(button(app.tr('newSession'), create, 'plus', 'tree-create'));
      row.append(more);
      row.addEventListener('contextmenu', event => { event.preventDefault(); event.stopPropagation(); commands(cursor(event)) });
      label.addEventListener('keydown', event => {
        if (event.key === 'ContextMenu' || event.key === 'F10' && event.shiftKey) {
          event.preventDefault(); commands(label);
        }
        if (['ArrowUp', 'ArrowDown', 'Home', 'End'].includes(event.key)) {
          event.preventDefault();
          const labels = [...list.querySelectorAll<HTMLButtonElement>('.tree-label')];
          const index = event.key === 'Home' ? 0 : event.key === 'End' ? labels.length - 1
            : labels.indexOf(label) + (event.key === 'ArrowDown' ? 1 : -1);
          labels[index]?.focus();
        }
        if (expandable && (event.key === 'ArrowLeft' && !folded || event.key === 'ArrowRight' && folded)) {
          event.preventDefault(); toggleRow();
        }
      });
      if (session && current === session.id) {
        selection = row;
        row.dataset.selected = 'true';
        label.setAttribute('aria-current', 'true');
      }
      if (focusedKey === key) restore = () => {
        const returnTo = [...row.querySelectorAll('button')].find(control => !control.disabled
          && control.getAttribute('aria-label') === focusedLabel) ?? label;
        returnTo.focus({ preventScroll: true });
      };
      list.append(row);
    }
    root.scrollTop = scroll;
    if (selectionChanged) selection?.scrollIntoView({ block: 'nearest', inline: 'nearest' });
    restore();
  };
  return { key: '', headerAction, update };
}

function templateButton(app: Workbench, options: () => {
  selected?: string; select(id: string | null): void | Promise<void>;
}) {
  const control = button(app.tr('chooseTemplate'), () => openTemplatePicker(app, { anchor: control, ...options() }),
    undefined, 'session-home-control session-template-button');
  const text = element('span');
  control.replaceChildren(icon('file-text'), text, icon('chevron-right'));
  control.setAttribute('aria-haspopup', 'dialog');
  function update(name?: string): void {
    const label = name ?? app.tr('defaultSystemPrompt');
    text.textContent = label;
    control.title = label;
  }
  update();
  return { control, update };
}

function createSessionHome(app: Workbench, host: HTMLElement): Panel {
  app.sessionDiagnostics.open(undefined, app.state);
  const home = app.sessionHome();
  const key = app.homeDraftKey(home);
  const wrapper = element('div', 'session session-home');
  const inner = element('div', 'session-home-inner');
  const heading = element('h1', 'session-home-title');
  const mark = element('span', 'session-home-mark', '墨伴');
  const brand = element('span', 'session-home-brand', 'Mokrew');
  mark.lang = 'zh-CN';
  brand.lang = 'en';
  heading.append(mark, brand);
  const scope = element('div', 'session-home-scope');
  const workspace = element('select', 'session-workspace-select');
  const association = element('label', 'session-home-control session-workspace-control');
  workspace.setAttribute('aria-label', app.tr('associateWorkspace'));
  workspace.addEventListener('change', () => app.newSession({ workspace: workspace.value || undefined }));
  association.append(icon('folder'), workspace, icon('chevron-down'));
  const template = templateButton(app, () => {
    const draft = app.draft(key).value;
    return {
      selected: draft.template,
      select: id => {
        app.putDraft(key, { ...withoutSubmission(app.draft(key).value), template: id ?? undefined });
        update();
      },
    };
  });
  scope.append(association, template.control);
  const header = element('div', 'tabrow window-header');
  header.append(element('h2', 'window-title', app.tr('sessionHome')));
  const composer = createComposer(app, undefined, () => {}, active => wrapper.toggleAttribute('data-longform', active), home);
  const frame = element('div', 'composer-frame');
  frame.append(composer.connection, composer.editor);
  inner.append(heading, scope, frame);
  wrapper.append(inner);
  host.append(wrapper);
  let stamp = '';
  function update(): void {
    const projects = app.state?.workspaces ?? [];
    const choices = app.state?.templates ?? [];
    const draft = app.draft(key).value;
    const selectedTemplate = draft.template;
    const next = JSON.stringify([projects, choices, selectedTemplate]);
    if (next !== stamp) {
      stamp = next;
      workspace.replaceChildren(...projects.map(project => new Option(project.name, project.id)));
      if (!projects.some(project => project.id === home.workspace)) workspace.prepend(new Option(app.tr('chooseWorkspace'), ''));
      workspace.value = home.workspace && projects.some(project => project.id === home.workspace) ? home.workspace : '';
      workspace.title = projects.find(project => project.id === home.workspace)?.path ?? '';
      template.update(choices.find(item => item.id === selectedTemplate)?.directoryName
        ?? (selectedTemplate ? app.tr('templateUnavailable') : undefined));
    }
    template.control.disabled = app.draft(key).pending === 'sending';
    composer.update();
  }
  update();
  return { key: '', header, update, dispose: composer.dispose };
}

interface TurnView {
  stamp: string;
  group: HTMLElement;
  users: Map<string, { stamp: string; row: HTMLElement }>;
  replies: Map<number | string, { text: string; view: RenderedMarkdown }>;
  thoughts: Map<number, ThoughtView>;
  tools: Map<string, { stamp: string; view: ToolExecution }>;
  toolLists: Map<number, ToolGroup>;
  goalCheck?: HTMLDetailsElement;
}

function disposeTurn(turn: TurnView, current?: TurnView): void {
  for (const [index, reply] of turn.replies) if (current?.replies.get(index) !== reply) reply.view.dispose();
  for (const [index, thought] of turn.thoughts) if (current?.thoughts.get(index) !== thought) thought.dispose();
  for (const [id, tool] of turn.tools) if (current?.tools.get(id) !== tool) tool.view.dispose();
}

function renderReply(app: Workbench, text: string): RenderedMarkdown {
  const rendered = renderMarkdown(app, text, { variant: 'chat' });
  const response = rendered.element;
  response.classList.add('response');
  response.tabIndex = 0;
  const selected = () => {
    const selection = window.getSelection();
    return selection?.anchorNode && response.contains(selection.anchorNode) && selection.toString() ? selection.toString() : text;
  };
  const copy = (value: string) => app.act(() => navigator.clipboard.writeText(value));
  const menu = (anchor: Anchor) => {
    const value = selected();
    app.popups.menu(anchor, [{ label: app.tr('copy'), icon: 'copy', run: () => copy(value) }], { session: true });
  };
  response.addEventListener('contextmenu', event => {
    event.preventDefault(); event.stopPropagation(); menu(cursor(event));
  });
  response.addEventListener('keydown', event => {
    if (event.key === 'ContextMenu' || event.shiftKey && event.key === 'F10') { event.preventDefault(); menu(response) }
  });
  return rendered;
}

function turnActions(app: Workbench, session: Session, turn: Turn, diagnostics: readonly TurnDiagnostic[] = [],
  resume?: HTMLButtonElement): HTMLElement | undefined {
  const copyable = ['complete', 'failed', 'stopped'].includes(turn.status)
    && (turn.interruptedText?.trim() || turn.steps.some(step => step.kind === 'assistant'
      && (step.text.trim() || step.content?.length || step.tools.length)));
  const outcome = turnOutcomeLabel(turn);
  if (outcome && !diagnostics.some(item => item.level === 'error')) {
    diagnostics = [{ level: turn.status === 'failed' ? 'error' : 'warning', message: app.tr(outcome) }, ...diagnostics];
  }
  if (!copyable && !resume && !diagnostics.length) return undefined;

  function copy(markdown: boolean): void {
    const parts: string[] = [];
    for (const step of turn.steps) {
      if (step.kind !== 'assistant') continue;
      for (const block of step.content ?? [{ type: 'text', text: step.text }]) {
        if (block.type === 'text') parts.push(markdown ? block.text.trim() : markdownPlainText(block.text));
        else parts.push('[' + block.name + '] ' + (block.transcript ?? ''));
      }
      const tools = step.tools.map(tool => {
        const { title, target, statusText } = describeTool(app, session, tool);
        const firstLine = target.split('\n', 1)[0]?.trim() ?? '';
        const hint = firstLine.length > 160 ? firstLine.slice(0, 159) + '…' : firstLine;
        const summary = [title, hint, statusText].filter(Boolean).join(' · ');
        return (markdown ? '- ' + summary.replaceAll('\\', '\\\\').replace(/([*_~`[\]<>])/gu, '\\$1') : '• ' + summary);
      });
      if (tools.length) parts.push(tools.join('\n'));
    }
    if (turn.interruptedText) parts.push(markdown ? turn.interruptedText.trim() : markdownPlainText(turn.interruptedText));
    app.act(() => navigator.clipboard.writeText(parts.filter(Boolean).join('\n\n')));
  }

  const footer = element('div', 'message-actions turn-actions');
  if (copyable) footer.append(
    button(app.tr('copyTurnText'), () => copy(false), 'copy', 'message-action'),
    button(app.tr('copyTurnMarkdown'), () => copy(true), 'file-text', 'message-action'),
  );
  if (resume) footer.append(resume);
  if (diagnostics.length) {
    const notices = element('div', 'turn-diagnostics');
    for (const diagnostic of diagnostics) {
      const row = element('div', 'turn-diagnostic');
      row.dataset.level = diagnostic.level;
      const text = element('span', 'turn-diagnostic-text', diagnostic.message);
      text.setAttribute('role', diagnostic.level === 'error' ? 'alert' : 'status');
      row.append(icon(diagnostic.level === 'error' ? 'circle-x' : diagnostic.level === 'warning' ? 'triangle-alert' : 'info'), text);
      if (diagnostic.action === 'configure-model') row.append(button(app.tr('configureModel'),
        () => app.openManagement('settings', 'providers'), 'settings', 'message-action'));
      notices.append(row);
    }
    footer.append(notices);
  }
  return footer;
}

export function createSessionView(app: Workbench, tab: Tab, host: HTMLElement): Panel {
  if (!tab.resource) return createSessionHome(app, host);
  const wrapper = element('div', 'session');
  host.append(wrapper);
  const id = tab.resource;
  let latest = '';
  let available = 40;
  let pinned = true;
  let appliedQueue = '';
  let conversationScroll = 0;
  const renderedTurns = new Map<string, TurnView>();

  const timeline = element('div', 'timeline');
  const messages = element('div', 'messages');
  timeline.append(messages);
  const frame = element('div', 'composer-frame');
  let resumeId: { turnId: string; requestId: string } | undefined;
  let resuming = false;
  const resume = button(app.tr('resumeGeneration'), () => app.act(async () => {
    const turn = resumableTurn(app.session(id));
    if (!turn || resuming) return;
    if (resumeId?.turnId !== turn.id) resumeId = { turnId: turn.id, requestId: crypto.randomUUID() };
    const attempt = resumeId;
    const report = app.sessionDiagnostics.retryFeedback(turn.id);
    resuming = true;
    update();
    try {
      await confirmSubmission(signal => app.api<Receipt>('message.retry', { session: id, ...attempt }, signal),
        async signal => (await app.api<{ receipt: Receipt } | null>('message.receipt',
          { requestId: attempt.requestId, optional: true }, signal))?.receipt);
      resumeId = undefined;
      await app.refresh();
    } catch (error) {
      report(error);
    } finally { resuming = false; update() }
  }), 'rotate-ccw', 'message-action');
  delete resume.dataset.hint;
  const jump = button(app.tr('latest'), () => {
    timeline.scrollTop = timeline.scrollHeight; pinned = true; jump.hidden = true;
  }, 'arrow-down', 'follow');
  jump.hidden = true;
  const follow = element('div', 'timeline-follow');
  follow.append(jump);
  const queue = element('details', 'queued');
  const composer = createComposer(app, id, () => { pinned = true }, active => {
    if (active) conversationScroll = timeline.scrollTop;
    wrapper.toggleAttribute('data-longform', active);
    if (!active) timeline.scrollTop = pinned ? timeline.scrollHeight : conversationScroll;
  });
  const approval = createApprovalCard(app);
  const questions = createQuestionCard(app, (submitted = false) => {
    // Reflow the timeline before a card resize can fire a scroll event and clear the follow state.
    if (submitted) pinned = true;
    if (pinned && !wrapper.hasAttribute('data-longform')) {
      timeline.scrollTop = timeline.scrollHeight;
      jump.hidden = true;
    }
  });
  const mcpInput = createMcpInputCard(app);
  frame.append(queue, composer.connection, composer.editor, approval.element, mcpInput.element);
  wrapper.append(timeline, follow, questions.element, frame);
  const resize = new ResizeObserver(() => {
    if (wrapper.hasAttribute('data-longform')) return;
    if (!pinned && timeline.scrollHeight - timeline.clientHeight - timeline.scrollTop < 32) {
      pinned = true;
      jump.hidden = true;
    }
    if (pinned) timeline.scrollTop = timeline.scrollHeight;
  });
  resize.observe(timeline);
  resize.observe(messages);
  messages.addEventListener('click', event => {
    if (!pinned) return;
    const header = event.composedPath().find(node => node instanceof HTMLElement
      && node.matches('.assistant-thought-expand, .tool-history-toggle, .tool-summary'));
    if (!(header instanceof HTMLElement)) return;
    // Following the bottom after a large expansion can scroll the clicked row out of view.
    const growth = timeline.scrollHeight - timeline.clientHeight - timeline.scrollTop;
    const room = header.getBoundingClientRect().top - timeline.getBoundingClientRect().top;
    if (growth > Math.max(32, room)) {
      pinned = false;
      jump.hidden = false;
    }
  });
  timeline.addEventListener('scroll', () => {
    if (wrapper.hasAttribute('data-longform')) return;
    pinned = timeline.scrollHeight - timeline.clientHeight - timeline.scrollTop < 32;
    jump.hidden = pinned;
    if (id) localStorage.setItem(app.storage(':scroll:' + id), String(timeline.scrollTop));
    if (timeline.scrollTop < 20 && id && (app.session(id)?.turns.length ?? 0) > available) {
      available += 40; latest = ''; update(true);
    }
  });

  function userRow(session: Session, value: Input, turn: Turn, edit: boolean, status?: string): HTMLElement {
    const row = element('div', 'user-row');
    row.tabIndex = 0;
    if (value.directive === 'goal') row.append(element('div', 'user-message-status', app.tr('goal')));
    if (value.references.length) {
      const attachments = element('div', 'user-attachments');
      attachments.append(...value.references.map(item => {
        const label = referenceLabel(item);
        const marker = item.kind === 'skill' ? 'book-open' : item.kind === 'directory' ? 'folder' : 'file';
        const link = button(label, () => app.act(() => app.openConversationReference(item, session)), undefined, 'conversation-attachment');
        link.replaceChildren(icon(marker), element('span', '', label));
        link.dataset.hint = label;
        link.dataset.referenceKind = item.kind;
        return link;
      }));
      row.append(attachments);
    }
    if (value.text.trim()) row.append(element('div', 'user-bubble', value.text));
    if (status) row.append(element('div', 'user-message-status', status));
    const editMessage = () => composer.edit(value, turn);
    const actions: MenuAction[] = [];
    if (value.text.trim()) actions.push({
      label: app.tr('copy'), icon: 'copy', run: () => app.act(() => navigator.clipboard.writeText(value.text)),
    });
    if (edit) actions.push({ label: app.tr(value.directive === 'goal' ? 'goalEdit' : 'edit'), icon: 'pencil-line', run: editMessage });
    if (!actions.length) return row;
    const access = element('div', 'message-actions user-actions');
    access.append(...actions.map(item => button(item.label, item.run, item.icon, 'message-action')));
    row.append(access);
    row.addEventListener('contextmenu', event => {
      event.preventDefault(); event.stopPropagation(); app.popups.menu(cursor(event), actions, { session: true });
    });
    row.addEventListener('keydown', event => {
      if (event.key === 'ContextMenu' || event.shiftKey && event.key === 'F10') {
        event.preventDefault(); app.popups.menu(row, actions, { session: true });
      }
    });
    return row;
  }

  function update(older = false): void {

    const session = id ? app.session(id) : undefined;
    if (session?.archive || id && !session) {
      for (const turn of renderedTurns.values()) disposeTurn(turn);
      renderedTurns.clear();
      latest = '';
      messages.replaceChildren(element('span', 'muted', app.tr(session?.archive ? 'archive' : 'sessionUnavailable')));
      frame.hidden = follow.hidden = true;
      questions.element.hidden = true;
      return;
    }
    frame.hidden = follow.hidden = false;
    const diagnostics = app.isCurrentComposer(id) ? app.sessionDiagnostics.forTurns(session, app.state) : undefined;
    const retryableTurnId = resumableTurn(session)?.id;
    resume.disabled = resuming;
    const wasWaiting = wrapper.hasAttribute('data-approval-pending');
    const hadComposerFocus = composer.editor.contains(document.activeElement);
    const hadApprovalFocus = approval.element.contains(document.activeElement);
    const waiting = approval.update(session);
    questions.update(session, waiting);
    mcpInput.update(session?.id);
    wrapper.toggleAttribute('data-approval-pending', waiting);
    composer.editor.hidden = waiting;
    composer.update(session);
    if (waiting && !wasWaiting && hadComposerFocus) approval.focus();
    if (!waiting && wasWaiting && hadApprovalFocus) composer.focus();
    const stream = id ? app.state?.streams[id] : undefined;
    const terminal = id ? app.state?.terminalStreams[id] : undefined;
    const openPages = app.state?.browser.filter(page => page.sessionId === id).map(page => page.id) ?? [];
    const stamp = JSON.stringify([app.language, session?.workspaceId, session?.turns, session?.queue, session?.goal?.id, session?.goal?.status, stream, terminal, openPages,
      retryableTurnId, diagnostics && [...diagnostics]]);
    if (stamp === latest && !older) return;
    latest = stamp;
    const oldHeight = timeline.scrollHeight;
    const oldScroll = timeline.scrollTop;
    const queued = session?.queue.filter(input => input.requestId !== session.goal?.pendingRequestId) ?? [];
    queue.hidden = !queued.length;
    const queueStamp = JSON.stringify(queued);
    if (queueStamp !== appliedQueue) {
      appliedQueue = queueStamp;
      const head = element('summary');
      head.append(icon('list-ordered'), element('span', '', app.tr('queued') + ' ' + queued.length), icon('chevron-down'));
      const items = element('ol');
      items.append(...queued.map(input => element('li', '', input.source.kind === 'goal' ? app.tr('goalContinuation') : input.text.trim().slice(0, 160)
        || input.references.map(referenceLabel).join(', '))));
      queue.replaceChildren(head, items);
    }
    const groups: HTMLElement[] = [];
    const inView = new Set<string>();
    if (session) {
      const editable = waiting ? undefined : session.turns.findLast(turn => turn.input.source.kind === 'user');
      const completed = session.goal && (session.goal.status === 'complete' || session.goal.status === 'partial')
        ? session.turns.findLast(turn => turn.goalId === session.goal?.id && turn.goalCheck?.result?.outcome === session.goal?.status) : undefined;
      const pages = new Set(openPages);
      const openToolPages = (tool: ToolCall) => tool.result?.views?.filter(view => view.type === 'webpage' && pages.has(view.resource))
        .map(view => view.resource) ?? [];
      for (const turn of session.turns.slice(-available)) {
        inView.add(turn.id);
        const turnPages = turn.steps.flatMap(step => step.kind === 'assistant' ? step.tools.flatMap(openToolPages) : []);
        const retryable = turn.id === retryableTurnId;
        const notices = diagnostics?.get(turn.id);
        const edit = turn.input.directive === 'goal' ? Boolean(turn.goalId && turn.goalId === session.goal?.id) : turn === editable;
        const turnStamp = JSON.stringify([app.language, turn, session.workspaceId, edit, turn === completed, stream?.turnId === turn.id ? stream : undefined,
          terminal?.turnId === turn.id ? terminal : undefined, turnPages, retryable, notices]);
        const last = renderedTurns.get(turn.id);
        if (last?.stamp === turnStamp) { groups.push(last.group); continue }
        const group = last?.group ?? element('div', 'turn');
        group.dataset.turn = turn.id;
        const current: TurnView = { stamp: turnStamp, group, users: new Map(), replies: new Map(), thoughts: new Map(), tools: new Map(), toolLists: new Map() };
        const rows: HTMLElement[] = [];
        const showUser = (input: Input, edit: boolean, status?: string) => {
          const stamp = JSON.stringify([input, session.workspaceId, edit, status]);
          const old = last?.users.get(input.requestId);
          const entry = old?.stamp === stamp ? old : { stamp, row: userRow(session, input, turn, edit, status) };
          current.users.set(input.requestId, entry);
          rows.push(entry.row);
        };
        if (turn.input.source.kind === 'goal') {
          const origin = element('div', 'conversation-goal-continuation');
          origin.append(icon('corner-down-right'), app.tr('goalContinuation'));
          if (turn.status === 'running' && !turn.steps.length && stream?.turnId !== turn.id) {
            origin.append(element('span', '', app.tr('goalRunning') + '…'));
          }
          rows.push(origin);
        } else showUser(turn.input, edit);
        const reply = (index: number | string, text: string, live: boolean) => {
          const old = last?.replies.get(index);
          const rendered = old?.text === text ? old : { text, view: renderReply(app, text) };
          current.replies.set(index, rendered);
          rendered.view.element.classList.toggle('stream', live);
          rows.push(rendered.view.element);
        };
        const showMedia = (block: MediaBlock, prior: string) => {
          const id = 'media/' + block.resource;
          const text = JSON.stringify([app.language, block]);
          const old = last?.replies.get(id);
          const rendered = old?.text === text ? old : { text, view: renderMedia(app, session, block, prior) };
          current.replies.set(id, rendered);
          rows.push(rendered.view.element);
        };
        const showThought = (index: number, reasoning: string, live: boolean, durationMs?: number) => {
          const thought = last?.thoughts.get(index) ?? createThought(app);
          thought.update(reasoning, live, durationMs);
          current.thoughts.set(index, thought);
          rows.push(thought.element);
        };
        let firstTool = 0;
        const batch: ToolExecution[] = [];
        const flushTools = () => {
          if (!batch.length) return;
          const list = last?.toolLists.get(firstTool) ?? createToolGroup(app);
          list.update(batch);
          current.toolLists.set(firstTool, list);
          rows.push(list.element);
          batch.length = 0;
        };
        for (const [index, step] of turn.steps.entries()) {
          if (step.kind === 'supplement') {
            flushTools();
            showUser(step.input, false);
            continue;
          }
          if (step.reasoning?.trim() || step.content?.length || step.text) flushTools();
          if (step.reasoning?.trim()) showThought(index, step.reasoning, false, step.reasoningDurationMs);
          if (step.content?.length) {
            for (const [position, block] of step.content.entries()) {
              const id = index + '/' + position;
              if (block.type === 'text') { if (block.text) reply(id, block.text, false); continue }
              showMedia(block, step.text);
            }
          } else if (step.text) reply(index, step.text, false);
          if (!batch.length) firstTool = index;
          for (const tool of step.tools) {
            const key = index + ':' + tool.id;
            const old = last?.tools.get(key);
            const stamp = JSON.stringify([app.language, tool, session.workspaceId, openToolPages(tool)]);
            const execution = old?.stamp === stamp ? old : { stamp, view: renderToolExecution(app, session, tool, old?.view.state()) };
            const live = tool.state === 'running' && terminal?.turnId === turn.id && terminal.callId === tool.id ? terminal.text : '';
            execution.view.setLiveOutput(live);
            current.tools.set(key, execution);
            batch.push(execution.view);
          }
        }
        flushTools();
        for (const pending of turn.supplements) showUser(pending, false, app.tr('received'));
        for (const cancelled of turn.cancelledSupplements) showUser(cancelled, false);
        if (turn.id === stream?.turnId && turn.stage === 'model' && (turn.status === 'running' || turn.status === 'stopping')
          && (stream.text || stream.reasoning?.trim() || turn.receivedMedia?.length)) {
          if (stream.reasoning?.trim()) showThought(turn.steps.length, stream.reasoning,
            turn.status === 'running' && !stream.text && stream.reasoningDurationMs === undefined, stream.reasoningDurationMs);
          let offset = 0;
          for (const part of turn.receivedMedia ?? []) {
            if (part.offset > offset) reply('live/' + offset, stream.text.slice(offset, part.offset), false);
            showMedia(part.block, stream.text);
            offset = part.offset;
          }
          if (stream.text.length > offset) reply(turn.steps.length, stream.text.slice(offset), true);
        }
        if (stream?.turnId === turn.id && stream.media && turn.status === 'running'
          && (stream.media.type !== 'image' || !turn.receivedMedia?.length || stream.media.phase === 'generating')) {
          rows.push(mediaStatus(app, stream.media));
        }
        if (turn.interruptedText) reply('interrupted', turn.interruptedText, false);
        const actions = turnActions(app, session, turn, notices, retryable ? resume : undefined);
        if (actions) rows.push(actions);
        if (turn.goalCheck) {
          current.goalCheck = goalFooter(app, session, turn.goalCheck, last?.goalCheck, turn === completed ? composer.viewGoal : undefined);
          rows.push(current.goalCheck);
        }
        syncChildren(group, rows);
        if (last) disposeTurn(last, current);
        renderedTurns.set(turn.id, current);
        groups.push(group);
      }
    }
    for (const [id, turn] of renderedTurns) if (!inView.has(id)) {
      disposeTurn(turn);
      renderedTurns.delete(id);
    }
    syncChildren(messages, groups);
    if (older) timeline.scrollTop = oldScroll + timeline.scrollHeight - oldHeight;
    else if (pinned) timeline.scrollTop = timeline.scrollHeight;
    else timeline.scrollTop = oldScroll;
    jump.hidden = pinned;
  }
  update();
  const previous = id ? localStorage.getItem(app.storage(':scroll:' + id)) : null;
  if (previous) requestAnimationFrame(() => {
    timeline.scrollTop = Number(previous);
    pinned = timeline.scrollHeight - timeline.clientHeight - timeline.scrollTop < 32;
    jump.hidden = pinned;
  });
  return { key: '', update, dispose: () => {
    resize.disconnect();
    for (const turn of renderedTurns.values()) disposeTurn(turn);
    renderedTurns.clear();
    composer.dispose();
  } };
}
