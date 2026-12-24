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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import { readMessageReceipt, readReceipt, readRestoredQueue } from '@mokrew/contracts/action-results';
import { decodeJson } from '@mokrew/contracts/json-values';
import { createQueueBar } from './composer-queue.js';
import { activeTurn, canSteer, keepQueueEdit, staleQueueEdit, queueEditCommand, composerActionLabels, composerButtons, composerContext, composerModels, composerPermission, composerPermissions as permissions,
  confirmSubmission, hasComposerContent, prepareSubmission, submittingDraft, editDraft, clearDraftRequest } from '@mokrew/workbench/session-ui';
import type { DraftInput, SendMode, Submission } from '@mokrew/workbench/session-ui';
import { approvalForSession } from '@mokrew/workbench/approval-ui';
export type { DraftInput } from '@mokrew/workbench/session-ui';
import type { Input, PermissionMode, Receipt, Session, Thinking, ThinkingCapability, Turn } from '@mokrew/contracts/schema';
import { checkingGoal } from '@mokrew/contracts/schema';
import type { ConversationReference } from '@mokrew/contracts/references';
import { mergeReferences, parseReferences, referenceKey, referenceLabel } from '@mokrew/contracts/references';
import { openSkillReferencePicker, referenceTransfer } from './reference-picker.js';
import { thinkingChoices, type Label } from '@mokrew/workbench/workbench-ui';
import type { SessionHome } from '@mokrew/workbench/workbench';
import { button, cursor, element, icon, resourceIcon, updateIconButton } from '@mokrew/workbench/ui/elements';
import type { Anchor, MenuAction } from '@mokrew/workbench/ui/elements';
import type { Workbench } from './web.js';
import { openPathPicker } from '@mokrew/workbench/ui/path-picker';
import { composerReferenceMenu } from './composer-reference-menu.js';
import { createGoalBar } from './session-goal.js';
import { diagnosticMessage } from '@mokrew/contracts/diagnostics';

export interface ComposerDraft {
  value: DraftInput;
  pending?: 'sending' | 'stopping';
  restoring?: boolean;
  feedback?: { text: string; level: 'error' | 'info' };
  savingPermission?: boolean;
  validatingReferences?: number;
  longform?: boolean;
  caret?: { start: number; end: number; scroll: number };
  update?: () => void;
}

const actionIcons = {
  send: 'arrow-up', queue: 'arrow-up', steer: 'arrow-up', saveQueue: 'check',
  replace: 'rotate-ccw', stop: 'square', retry: 'rotate-cw', sending: 'loader-circle', stopping: 'loader-circle',
} satisfies Record<keyof typeof composerActionLabels, string>;

export function createComposer(app: Workbench, id: string | undefined, accepted: () => void, expanded: (active: boolean) => void, home?: SessionHome) {
  const key = id ?? app.homeDraftKey(home);
  const draft = app.draft(key);
  const connection = element('div', 'composer-connection');
  connection.setAttribute('role', 'status');
  connection.append(element('span', 'dot offline'), app.tr('reconnecting'));
  const editor = element('div', 'composer');
  const edge = element('span', 'composer-edge');
  edge.setAttribute('aria-hidden', 'true');
  const writing = element('div', 'composer-writing');
  const editorText = element('textarea');
  editorText.rows = 2;
  const pendingBar = createQueueBar(app, draft, () => editorText.focus({ preventScroll: true }));
  const editIndicator = element('div', 'edit-indicator');
  editIndicator.append(icon('pencil-line'), element('span', '', app.tr('replaceLast')),
    button(app.tr('cancel'), cancelEdit, 'x'));
  const chips = element('div', 'attachments');
  chips.setAttribute('role', 'group');
  chips.setAttribute('aria-label', app.tr('attach'));
  const directive = button(app.tr('cancelGoalMark'), () => {
    app.putDraft(key, editDraft(draft.value, { directive: undefined }));
    editorText.focus({ preventScroll: true });
  }, undefined, 'composer-directive');
  directive.dataset.directive = 'goal';
  directive.setAttribute('aria-description', app.tr('cancelGoalMarkHint'));
  const mark = element('span');
  mark.append(icon('target'), app.tr('goal'));
  const cancelMark = element('span');
  cancelMark.append(icon('x'), app.tr('cancelGoalMark'));
  directive.replaceChildren(mark, cancelMark);
  const tagRow = element('div', 'composer-tags');
  const overflow = button('', () => {
    expandedRefs = !expandedRefs;
    fitReferences();
  }, undefined, 'composer-overflow');
  overflow.hidden = true;
  const invalid = new Set<string>();
  let expandedRefs = false;
  let lastRefs = '';
  let measure = 0;
  tagRow.append(directive, editIndicator, chips, overflow);
  writing.append(tagRow, editorText);
  const resizeTags = new ResizeObserver(() => scheduleFit());
  resizeTags.observe(tagRow);

  const feedback = element('div', 'composer-feedback');
  const feedbackText = element('span');
  const keepEdit = button(app.tr('queueDraft'), () => app.act(async () => {
    if (!draft.value.queueEdit || draft.pending) return;
    delete draft.feedback;
    app.putDraft(key, keepQueueEdit(draft.value));
    editorText.focus();
  }), undefined, 'queue-keep');
  feedback.append(feedbackText, keepEdit);
  const bar = element('div', 'composer-actions');
  const options = element('div', 'composer-options');
  const commands = element('div', 'composer-commands');
  const approvalAction = element('div', 'composer-approval-action');
  const attach = button(app.tr('attach'), chooseReferences, 'plus', 'composer-attach');
  attach.setAttribute('aria-haspopup', 'dialog');
  const permissionLabel = element('span', 'composer-model-name');
  const permission = button(app.tr('permissionMode'), showPermissions, undefined, 'composer-model composer-permission');
  permission.replaceChildren(permissionLabel, icon('chevron-down'));
  permission.setAttribute('aria-haspopup', 'menu');

  const modelName = element('span', 'composer-model-name');
  const effort = element('span', 'composer-effort');
  const effortArrow = icon('chevron-down');
  const models = button(app.tr('chooseModel'), () => showModels(), undefined, 'composer-model');
  models.replaceChildren(modelName, icon('chevron-down'));
  models.setAttribute('aria-haspopup', 'menu');
  const thinking = button(app.tr('thinkingOptions'), () => {
    const choice = selectedChoice();
    if (choice) app.popups.menu(thinking.offsetWidth ? thinking : settings, thinkingActions(choice), { session: true });
  }, undefined, 'composer-model composer-thinking');
  thinking.replaceChildren(effort, effortArrow);
  thinking.setAttribute('aria-haspopup', 'menu');
  const configure = button(app.tr('configureModel'), () => {
    app.openManagement('settings', 'providers');
  }, undefined, 'composer-model configure-model');
  configure.replaceChildren(icon('plug'), element('span', 'composer-model-name', app.tr('configureModel')));
  options.append(attach, permission, models, thinking, configure);

  const long = button(app.tr('longForm'), () => setLongForm(!draft.longform), 'maximize-2', 'composer-long');
  const budget = button(app.tr('context'), () => showContext(), undefined, 'icon-button context-button');
  budget.setAttribute('aria-haspopup', 'dialog');
  budget.dataset.hint = app.tr('context');
  app.popups.setHintRenderer(budget, contextPanel);
  const ring = element('span', 'context-ring');
  ring.setAttribute('aria-hidden', 'true');
  const readout = element('span');
  ring.append(readout);
  budget.replaceChildren(ring);
  let steerTurnId: string | undefined;
  let closeTurnMenu: (() => void) | undefined;
  let displayedTurnId: string | undefined;
  const picker = element('span', 'composer-picker');
  picker.append(icon('chevron-down'));
  picker.dataset.hint = app.tr('turnActions') + ' · Alt+↓';
  const primary = button(app.tr('send'), event => {
    if (event.target instanceof Node && picker.contains(event.target) || primary.hasAttribute('data-menu-only')) {
      showTurnActions();
    } else if (primary.dataset.action === 'stop') {
      const turnId = displayedTurnId;
      if (turnId && event.detail < 2) app.act(() => stopTurn(turnId));
    } else app.act(sendDraft);
  }, 'arrow-up', 'primary-button composer-primary');
  const settings = button(app.tr('more'), () => app.popups.menu(settings, [
    { label: permission.dataset.hint ?? app.tr('permissionMode'), run: () => showPermissions() },
    { label: models.dataset.hint ?? app.tr('chooseModel'), run: () => showModels() },
    ...(!thinking.hidden && !thinking.disabled ? [{ label: thinking.dataset.hint ?? app.tr('thinkingOptions'), run: () => thinking.click() }] : []),
  ], { session: true }), 'sliders-horizontal', 'composer-settings');
  options.append(settings);
  commands.append(long, budget, primary);
  bar.append(options, commands, feedback);
  const goalBar = createGoalBar(app, id, () => editorText.focus({ preventScroll: true }));
  editor.append(edge, goalBar.element, writing, bar);

  const labels = new Map<string, { name: string; mime?: string; node: HTMLElement }>();
  const tokenCount = new Intl.NumberFormat(app.language);
  const percent = new Intl.NumberFormat(app.language, { style: 'percent', maximumFractionDigits: 0 });
  const currentSession = () => id ? app.session(id) : undefined;
  const awaitingApproval = (session = currentSession()) => editor.hidden || Boolean(approvalForSession(app.state, session));
  const selection = () => composerModels(app.state, currentSession()).selection;
  const hasDraft = () => hasComposerContent(draft.value);
  function showFeedback(text: string, level: 'error' | 'info' = 'error'): void {
    if (app.isCurrentComposer(key)) draft.feedback = { text, level };
  }
  const completion = composerReferenceMenu(app, editorText, () => id ? { session: id } : { ...optionalField('workspace', attachmentWorkspace()) },
    () => !awaitingApproval() && !draft.pending, async (reference, text) => {
      if (reference.kind !== 'directive') return appendReferences([reference], text);
      if (draft.value.queueEdit) { showFeedback(app.tr('queueConflict')); draft.update?.(); return false }
      if (currentSession()?.goal) {
        app.putDraft(key, editDraft(draft.value, { directive: undefined, text }));
        goalBar.reveal();
        return false;
      }
      app.putDraft(key, editDraft(draft.value, { directive: reference.directive, text, replace: undefined }));
      return true;
    });
  function selectedPermission(session = currentSession()): PermissionMode {
    return composerPermission(draft.value, session);
  }
  function syncPermission(session?: Session): void {
    const mode = selectedPermission(session);
    if (permission.dataset.mode !== mode) {
      const currentPermission = permissions.find(([value]) => value === mode);
    if (!currentPermission) throw new Error('未知权限模式 ' + mode);
    const label = app.tr(currentPermission[1]);
      permissionLabel.textContent = label;
      permission.dataset.mode = mode;
      permission.dataset.hint = app.tr('permissionMode') + ' · ' + label;
      permission.setAttribute('aria-label', permission.dataset.hint);
    }
    permission.disabled = Boolean(draft.savingPermission || !id && draft.value.submission);
  }
  function showPermissions(): void {
    const mode = selectedPermission();
    app.popups.menu(permission.offsetWidth ? permission : settings, permissions.map(([value, label]) => ({
      label: app.tr(label),
      checked: value === mode,
      ...(value === mode ? { icon: 'check' } : {}),
      run: () => {
        permission.focus({ preventScroll: true });
        if (value === mode) return;
        if (!id) {
          app.putDraft(key, editDraft(draft.value, { permissionMode: value }));
          return;
        }
        draft.savingPermission = true;
        draft.update?.();
        app.act(async () => {
          try {
            await app.api('session.permissionMode', { id, mode: value });
            await app.refresh();
            if (currentSession() && selectedPermission() !== value) await app.refresh();
          } finally {
            delete draft.savingPermission;
            draft.update?.();
          }
        });
      },
    })), { session: true });
  }

  function revise(text: string, references: ConversationReference[], replace?: DraftInput['replace']): void {
    delete draft.feedback;
    app.putDraft(key, editDraft(draft.value, { text, references, replace, directive: replace ? undefined : draft.value.directive }));
  }

  function sendSteer(): void {
    const session = currentSession();
    if (!canSteer(session, draft.value) || !session?.activeTurnId || !hasDraft() || actionState(session).disabled) return;
    app.act(() => send(submission('steer', session.activeTurnId)));
  }

  function cancelEdit(): void {
    if (draft.pending) return;
    if (draft.value.queueEdit) {
      delete draft.feedback;
      app.putDraft(key, draft.value.queueEdit.previous);
    } else revise(draft.value.text, draft.value.references);
    editorText.focus();
  }

  async function markInvalid(value: DraftInput) {
    invalid.clear();
    for (const ref of value.references) {
      if (value !== draft.value || !editor.isConnected) return;
      try { await app.validateDraftReferences(key, [ref]) }
      catch (error) {
        if (error instanceof TypeError || error instanceof Error && /^(TimeoutError|AbortError)$/u.test(error.name)) return;
        if (value === draft.value) invalid.add(referenceKey(ref));
      }
    }
    if (invalid.size && value === draft.value && Array.from(invalid).some(key => labels.get(key)?.node.hidden)) {
      expandedRefs = true;
      scheduleFit();
    }
  }

  async function saveEdit(): Promise<void> {
    const value = draft.value;
    if (!id || !value.queueEdit || draft.pending || draft.validatingReferences || pendingBar.busy || awaitingApproval() || !hasDraft()) return;
    draft.pending = 'sending';
    delete draft.feedback;
    draft.update?.();
    try {
      const saved = await app.flushDraft(key, value);
      const result = readRestoredQueue(await app.api('message.queue', {
        ...queueEditCommand(id, value), destination: 'composer', draftRevision: saved?.revision,
      }));
      if (draft.value === value) app.restoredDraft(result.restored);
      await app.refresh();
      pendingBar.reveal();
    } catch (error) {
      await markInvalid(value);
      showFeedback(diagnosticMessage(error));
    } finally { delete draft.pending; draft.update?.(); editorText.focus() }
  }

  function setLongForm(active: boolean): void {
    draft.longform = active;
    renderLongForm(active, true);
  }

  function renderLongForm(active: boolean, focus = false): void {
    const scroll = editorText.scrollTop;
    expanded(active);
    editor.toggleAttribute('data-longform', active);
    const label = app.tr(active ? 'collapse' : 'longForm');
    updateIconButton(long, label, active ? 'minimize-2' : 'maximize-2');
    long.setAttribute('aria-label', label);
    long.setAttribute('aria-expanded', String(active));
    if (focus) editorText.focus({ preventScroll: true });
    editorText.scrollTop = scroll;
  }

  let visitingGoal = false;
  goalBar.element.addEventListener('focusin', () => { visitingGoal = true; syncAction() });
  editorText.addEventListener('focus', () => { visitingGoal = false; syncAction() });
  function actionState(session = currentSession()) {
    return composerButtons(draft.value, session, Boolean(selection()), draft.pending, Boolean(draft.validatingReferences), steerTurnId);
  }
  function syncAction(session = currentSession()): void {
    const state = actionState(session);
    const { action: normal, active, turnId, waiting, retry, busy: pending, disabled, menu } = state;
    if (normal !== 'steer') steerTurnId = undefined;
    const approval = editor.hidden && !!turnId;
    const preventStop = visitingGoal && !goalBar.element.hidden && !approval && !waiting && normal === 'stop';
    const action = approval && !pending ? 'stop' : preventStop ? 'send' : normal;
    const hasMenu = !approval && menu.length > 0;
    const menuOnly = !approval && state.menuOnly;
    const label = app.tr(menuOnly ? 'turnActions' : composerActionLabels[action]);
    if (displayedTurnId !== turnId || primary.dataset.action !== action || primary.contains(picker) !== hasMenu
      || primary.hasAttribute('data-menu-only') !== menuOnly) {
      closeTurnMenu?.();
      displayedTurnId = turnId;
      updateIconButton(primary, label, actionIcons[action]);
      if (action === 'queue' || action === 'steer') {
        const mode = icon(action === 'queue' ? 'menu' : 'plus');
        mode.classList.add('composer-mode');
        primary.append(mode);
      }
      if (hasMenu) primary.append(picker);
      primary.dataset.action = action;
      primary.toggleAttribute('data-menu-only', menuOnly);
      if (hasMenu) {
        primary.setAttribute('aria-haspopup', 'menu');
        primary.setAttribute('aria-expanded', 'false');
        primary.setAttribute('aria-keyshortcuts', 'Alt+ArrowDown Shift+F10');
      } else {
        primary.removeAttribute('aria-haspopup');
        primary.removeAttribute('aria-expanded');
        primary.removeAttribute('aria-keyshortcuts');
      }
    }
    primary.disabled = preventStop || !menuOnly && (approval ? !!pending : disabled);
    const hint = action === 'stop' ? app.tr(state.stopLabel) : menuOnly ? picker.dataset.hint
      : label + (pending ? '' : ' · Enter') + (action === 'steer' ? ' / ⌘+Enter / Ctrl+Enter' : '');
    if (primary.dataset.hint !== hint) primary.dataset.hint = hint;
    const slot = approval ? approvalAction : commands;
    if (primary.parentElement !== slot) slot.append(primary);
    pendingBar.update(session);
    const phase = pending ?? (retry ? 'error' : active?.status ?? (checkingGoal(session) ? 'running' : 'idle'));
    if (editor.dataset.phase !== phase) editor.dataset.phase = phase;
    const stale = staleQueueEdit(session, draft.value);
    keepEdit.hidden = !stale;
    const notice = stale ? { level: 'error', text: app.tr('queueStale') } : draft.feedback;
    feedback.hidden = Boolean(pending) || waiting || !notice;
    feedback.dataset.level = notice?.level ?? '';
    if (notice) {
      feedbackText.setAttribute('role', notice.level === 'error' ? 'alert' : 'status');
      if (feedbackText.textContent !== notice.text) feedbackText.textContent = notice.text;
    }
  }

  function submission(mode: SendMode, turnId?: string): Submission {
    return prepareSubmission(draft.value, mode, () => crypto.randomUUID(), home, !id ? app.language : undefined, turnId);
  }

  function sendDraft(): Promise<void> {
    if (draft.value.queueEdit) return saveEdit();
    if (steerTurnId) {
      if (actionState().action !== 'steer') return Promise.resolve();
      return send(submission('steer', steerTurnId));
    }
    const request = draft.value.submission ?? submission(draft.value.replace ? 'replace' : 'send');
    return send(request);
  }

  async function send(request: Submission): Promise<void> {
    if (pendingBar.busy || draft.pending || draft.validatingReferences || awaitingApproval() || activeTurn(currentSession())?.status === 'stopping' || !hasDraft()) return;
    if (!draft.value.submission && !selection()) {
      showFeedback(app.tr('chooseModel'));
      draft.update?.();
      return;
    }
    const value = submittingDraft(draft.value, request);
    const submittedFrom = app.state;
    draft.pending = 'sending';
    delete draft.feedback;
    try {
      // Persist the request ID with its draft so a lost response can be retried idempotently.
      app.putDraft(key, value);
      let result: Receipt;
      try {
        const saved = await app.flushDraft(key, value);
        result = await confirmSubmission(signal => app.api('message.send', {
          composer: saved ? { key: saved.key, revision: saved.revision } : undefined,
          ...request, session: id, homeWorkspace: id ? undefined : request.workspace,
          text: value.text, references: parseReferences(value.references),
          expectedTurnId: value.replace?.turnId, expectedInputId: value.replace?.requestId,
        }, signal).then(readReceipt), async signal => (readMessageReceipt(await app.api('message.receipt',
          { requestId: request.requestId, optional: true }, signal)))?.receipt, { reconcile: Boolean(value.pendingRequestId) });
      } catch (error) {
        if (draft.value === value) await markInvalid(value);
        showFeedback(app.tr('sendFailed') + ' · ' + diagnosticMessage(error));
        if (request.directive && id) await app.refresh();
        return;
      }
      if (value.pendingRequestId && result.submissionId !== request.submissionId) {
        if (draft.value === value) app.putDraft(key, clearDraftRequest(value));
        showFeedback(app.tr('previousDraftAccepted'), 'info');
        await app.refresh();
        return;
      }
      if (draft.value === value) {
        draft.longform = false;
        app.acceptDraft(key);
      }
      accepted();
      if (id) await app.refresh();
      else await app.openSentSession(result.sessionId, key, submittedFrom);
    } finally { delete draft.pending; draft.update?.() }
  }

  async function stopTurn(turnId: string): Promise<void> {
    if (!id || draft.pending || pendingBar.busy || actionState().turnId !== turnId) return;
    draft.pending = 'stopping';
    delete draft.feedback;
    draft.update?.();
    try {
      await app.api('session.stop', { id, turnId });
      await app.refresh();
    } catch (error) {
      showFeedback(diagnosticMessage(error));
    } finally { delete draft.pending; draft.update?.() }
  }

  function showTurnActions(): void {
    const { turnId, menu, action, disabled, stopLabel } = actionState();
    if (!turnId || !menu.length || awaitingApproval() || closeTurnMenu) return;
    const items: MenuAction[] = menu.map(mode => mode === 'stop' ? {
      label: app.tr(stopLabel), icon: 'square', separated: menu.length > 1, danger: true,
      run: () => app.act(() => stopTurn(turnId)),
    } : {
      label: app.tr(composerActionLabels[mode]), checked: mode === action, checkedRole: 'menuitemradio', disabled,
      icon: mode === 'queue' ? 'list-plus' : 'message-square-plus',
      run: () => {
        const latest = actionState();
        if (latest.turnId !== turnId || !latest.menu.includes(mode)) return;
        steerTurnId = mode === 'steer' ? turnId : undefined;
        syncAction();
        editorText.focus({ preventScroll: true });
      },
    });
    primary.setAttribute('aria-expanded', 'true');
    closeTurnMenu = app.popups.menu(primary, items, { session: true, initialFocus: Math.max(0, menu.indexOf(action === 'steer' ? 'steer' : 'queue')),
      onClose: () => { closeTurnMenu = undefined; primary.setAttribute('aria-expanded', 'false') } });
  }

  function contextUsage(ratio?: number): string {
    return ratio === undefined ? '' : ratio > 0 && ratio < .01 ? '<1%' : percent.format(ratio);
  }

  function syncContext(session: Session | undefined): void {
    const { turn, estimate, limit, ratio } = composerContext(session, selection());
    budget.hidden = !selection() && estimate === undefined && !turn?.usage;
    const usage = contextUsage(ratio);
    readout.textContent = usage.replace(/\s/g, '');
    ring.style.setProperty('--context-fill', ((ratio ?? 0) * 100) + '%');
    ring.dataset.level = ratio === undefined ? 'unknown' : ratio >= .9 ? 'high' : 'normal';
    if (estimate !== undefined && limit !== undefined) budget.setAttribute('aria-description',
      [usage, app.tr('inputEstimate') + ' ' + tokenCount.format(estimate), app.tr('inputBudget') + ' ' + tokenCount.format(limit)].join(', '));
    else budget.removeAttribute('aria-description');
  }

  function contextPanel(): HTMLElement {
    const { turn, estimate, limit, ratio } = composerContext(currentSession(), selection());
    const panel = element('div', 'context-popover');
    const heading = element('div', 'context-heading', app.tr('context'));
    panel.append(heading);
    if (ratio !== undefined) {
      heading.append(element('strong', '', contextUsage(ratio)));
      const meter = element('div', 'context-meter');
      meter.setAttribute('aria-hidden', 'true');
      meter.style.setProperty('--context-fill', ratio * 100 + '%');
      if (ratio >= .9) panel.dataset.level = 'high';
      panel.append(meter);
    }
    const rows: [Label, number | undefined][] = [['inputEstimate', estimate], ['inputBudget', limit]];
    if (turn?.usage?.input !== undefined) rows.push(['providerInput', turn.usage.input]);
    if (turn?.usage?.total !== undefined) rows.push(['providerTotal', turn.usage.total]);
    const unreported = turn?.usageAttempts?.filter(attempt => attempt.usage?.total === undefined).length;
    if (unreported) rows.push(['providerUnreported', unreported]);
    const stats = element('dl');
    for (const [label, value] of rows) {
      stats.append(element('dt', '', app.tr(label)), element('dd', '', value === undefined ? '—' : tokenCount.format(value)));
    }
    panel.append(stats);
    return panel;
  }

  function showContext(): void {
    const panel = contextPanel();
    panel.classList.add('menu', 'menu--animated');
    panel.setAttribute('role', 'dialog');
    panel.setAttribute('aria-label', app.tr('context'));
    panel.tabIndex = -1;
    app.popups.open(budget, panel);
    panel.focus({ preventScroll: true });
  }

  function referenceChip(item: ConversationReference, name: string, mime: string | undefined): HTMLElement {
    const ref = referenceKey(item);
    const badge = item.kind === 'skill' ? icon('book-open') : item.kind === 'directory' ? icon('folder') : resourceIcon(name, mime);
    const chip = element('span', 'composer-attachment');
    chip.dataset.kind = badge.dataset.kind ?? item.kind;
    chip.dataset.referenceKind = item.kind;
    chip.dataset.hint = 'path' in item && item.path || name;
    const filename = element('span', 'attachment-name');
    const [base = name, ...anchor] = name.split(' · ');
    const dot = base.lastIndexOf('.');
    const split = dot > 0 && dot < base.length - 1;
    filename.append(element('span', 'attachment-stem', split ? base.slice(0, dot) : base));
    if (split) filename.append(element('span', 'attachment-extension', base.slice(dot)));
    if (anchor.length) filename.append(element('span', 'attachment-anchor', anchor.join(' · ')));
    const remove = button(app.tr('removeAttachment', { name }), () => {
      revise(draft.value.text, draft.value.references.filter(value => referenceKey(value) !== ref), draft.value.replace);
      editorText.focus();
    }, 'x');
    const open = button(name, () => app.act(() => app.openConversationReference(item, currentSession())), undefined, 'composer-reference-open');
    open.replaceChildren(badge, filename);
    const duration = item.kind === 'resource' && app.state?.resources.find(asset => asset.id === item.id)?.duration;
    if (duration) open.append(element('small', '', Math.floor(duration / 60) + ':' + String(Math.floor(duration % 60)).padStart(2, '0')));
    chip.append(open, remove);
    return chip;
  }

  function scheduleFit(): void {
    if (!measure) measure = requestAnimationFrame(() => { measure = 0; fitReferences() });
  }

  // Count actual line boxes so font changes, long filenames and narrow Docks
  // reserve room for the overflow button without hiding a partial row.
  function fitReferences(): void {
    const children = Array.from(chips.children).filter(node => node instanceof HTMLElement);
    overflow.hidden = true;
    if (!children.length || !tagRow.clientWidth) return;
    for (const child of children) child.hidden = false;
    tagRow.toggleAttribute('data-expanded', expandedRefs);
    const first = !directive.hidden ? directive : !editIndicator.hidden ? editIndicator : itemAt(children, 0);
    const max = first.offsetTop + first.offsetHeight * 2 + 10;
    const fits = (node: HTMLElement) => node.offsetTop + node.offsetHeight <= max;
    if (fits(itemAt(children, children.length - 1)) && !expandedRefs) return;
    overflow.hidden = false;
    overflow.setAttribute('aria-expanded', String(expandedRefs));
    const title = expandedRefs ? app.tr('collapse') : app.tr('moreReferences', { count: children.length });
    overflow.dataset.hint = title;
    overflow.setAttribute('aria-label', title);
    overflow.textContent = expandedRefs ? title : '+' + children.length;
    if (expandedRefs) return;
    let visible = children.findIndex(child => !fits(child));
    if (visible < 0) visible = children.length;
    for (let i = visible; i < children.length; i++) itemAt(children, i).hidden = true;
    while (visible > 0 && !fits(overflow)) itemAt(children, --visible).hidden = true;
    overflow.textContent = '+' + (children.length - visible);
  }

  function drawReferences(): void {
    const retained = new Map(draft.value.references.map(item => [referenceKey(item), item]));
    for (const [key, label] of labels) {
      if (retained.has(key)) continue;
      label.node.remove();
      labels.delete(key);
      invalid.delete(key);
    }
    let next = chips.firstElementChild;
    for (const [key, item] of retained) {
      const asset = item.kind === 'resource' ? app.state?.resources.find(entry => entry.id === item.id) : undefined;
      const name = asset?.name ?? referenceLabel(item);
      let label = labels.get(key);
      if (!label || name !== label.name || asset?.mime !== label.mime) {
        const node = referenceChip(item, name, asset?.mime);
        label?.node.replaceWith(node);
        if (label?.node === next) next = node;
        label = { name, ...optionalField('mime', asset?.mime), node };
        labels.set(key, label);
      }
      label.node.toggleAttribute('data-invalid', invalid.has(key));
      label.node.setAttribute('aria-invalid', String(invalid.has(key)));
      label.node.dataset.hint = invalid.has(key) ? app.tr('invalidReference') + ' · ' + name : 'path' in item && item.path || name;
      if (label.node === next) next = next.nextElementSibling;
      else chips.insertBefore(label.node, next);
    }
    chips.hidden = !retained.size;
    editIndicator.hidden = !draft.value.replace && !draft.value.queueEdit;
    const editing = draft.value.queueEdit ? app.tr('queueEdit', { id: draft.value.queueEdit.target.id }) : app.tr('replaceLast');
    if (itemAt(editIndicator.children, 1).textContent !== editing) itemAt(editIndicator.children, 1).textContent = editing;
    tagRow.hidden = !retained.size && editIndicator.hidden && directive.hidden;
    const signature = JSON.stringify([directive.hidden, editIndicator.hidden, editing, ...retained.keys()]);
    if (signature !== lastRefs) {
      lastRefs = signature;
      if (!retained.size) expandedRefs = false;
      scheduleFit();
    }
  }

  function attachmentWorkspace(): string | undefined { return id ? currentSession()?.workspaceId : home?.workspace }
  async function appendReferences(items: ConversationReference[], replacement?: string): Promise<boolean> {
    if (!items.length || awaitingApproval() || draft.pending) return false;
    const previous = draft.value.text;
    const references = await app.validateDraftReferences(key, items);
    if (!editor.isConnected || awaitingApproval() || draft.pending) return false;
    const unchanged = draft.value.text === previous;
    revise(unchanged && replacement !== undefined ? replacement : draft.value.text,
      mergeReferences(draft.value.references, references), draft.value.replace);
    return unchanged;
  }
  async function dropLocalPaths(transfer: DataTransfer): Promise<void> {
    if (awaitingApproval() || draft.pending) return;
    const items = [...transfer.items].filter(item => item.kind === 'file');
    const references = [...transfer.files].map((file, index): ConversationReference => {
      const path = app.localRuntime ? window.mokrew?.localFilePath?.(file) : undefined;
      if (!path) throw new Error(app.tr('referenceSelectOnRuntime'));
      return { kind: items[index]?.webkitGetAsEntry()?.isDirectory ? 'directory' : 'file', path, ...optionalField('workspaceId', attachmentWorkspace()) };
    });
    await appendReferences(references);
  }
  function choosePaths(kind: 'file' | 'directory'): void {
    if (awaitingApproval() || draft.pending) return;
    const workspace = attachmentWorkspace();
    openPathPicker(app, { kind, title: app.tr(kind === 'file' ? 'pickerAttachments' : 'referenceDirectory'),
      accept: app.tr('pickerAddAttachments'), multiple: kind === 'file', ...(workspace !== undefined && { workspace }),
      confirm: async paths => { await appendReferences(paths.map(path => ({ kind, path, ...optionalField('workspaceId', workspace) }))) },
    });
  }
  function chooseSkills(): void {
    if (awaitingApproval() || draft.pending) return;
    openSkillReferencePicker(app, editorText, async item => { await appendReferences([item]) });
  }
  function chooseReferences(): void {
    if (awaitingApproval() || draft.pending) return;
    app.popups.menu(attach, [
      { label: app.tr('referenceFiles'), icon: 'file', run: () => choosePaths('file') },
      { label: app.tr('referenceDirectory'), icon: 'folder', run: () => choosePaths('directory') },
      { label: app.tr('chooseSkillReference'), icon: 'book-open', run: () => chooseSkills() },
    ]);
  }

  function showEditMenu(anchor: Anchor): void {
    const start = editorText.selectionStart;
    const end = editorText.selectionEnd;
    const selected = editorText.value.slice(start, end);
    const replaceSelection = (value: string) => {
      editorText.setRangeText(value, start, end, 'end');
      editorText.dispatchEvent(new Event('input'));
      editorText.focus();
    };
    app.popups.menu(anchor, [
      { label: app.tr('copy'), shortcut: 'Ctrl+C', disabled: !selected,
        run: () => app.act(() => navigator.clipboard.writeText(selected)) },
      { label: app.tr('cut'), shortcut: 'Ctrl+X', disabled: !selected, run: () => app.act(async () => {
        await navigator.clipboard.writeText(selected); replaceSelection('');
      }) },
      { label: app.tr('paste'), shortcut: 'Ctrl+V', run: () => app.act(async () => replaceSelection(await navigator.clipboard.readText())) },
      { label: app.tr('selectAll'), shortcut: 'Ctrl+A', run: () => { editorText.focus(); editorText.select() } },
      ...(actionState().turnId ? [{ label: app.tr('tuiQueue'), separated: true, run: pendingBar.reveal }] : []),
    ], { session: true });
  }

  let choices: { providerId: string; modelId: string; label: string; thinking: ThinkingCapability }[] = [];
  let controlsVersion = '';
  async function setModel(choice: { providerId: string; modelId: string }, thinking?: Thinking): Promise<void> {
    await app.api('model.use', { provider: choice.providerId, modelId: choice.modelId, session: id, thinking, currentProvider: true });
    await app.refresh();
  }

  function currentThinking(options: ReturnType<typeof thinkingChoices>, current = selection()?.thinking) {
    return options.find(({ thinking }) => thinking && (thinking.level !== undefined
      ? thinking.level === current?.level : thinking.mode === current?.mode)) ?? options[0];
  }

  function thinkingActions(choice: typeof choices[number]): MenuAction[] {
    const options = thinkingChoices(choice.thinking);
    const current = currentThinking(options);
    return options.map(option => ({ label: option.label, ...(current === option ? { icon: 'check' } : {}),
      run: () => {
        thinking.focus({ preventScroll: true });
        app.act(() => setModel(choice, option.thinking));
      },
    }));
  }

  const selectedChoice = () => {
    const model = selection();
    return choices.find(choice => choice.providerId === model?.providerId && choice.modelId === model?.modelId);
  };
  function showModels(): void {
    const current = selectedChoice();
    const items: MenuAction[] = choices.map(choice => ({
      label: choice.label, ...(current === choice ? { icon: 'check' } : {}),
      run: () => {
        models.focus({ preventScroll: true });
        if (current !== choice) app.act(() => setModel(choice));
      },
    }));
    app.popups.menu(models.offsetWidth ? models : settings, items, { session: true });
  }

  function updateModels(): void {
    const { provider, selection: model, choices: modelsAvailable } = composerModels(app.state, currentSession());
    const stamp = JSON.stringify([provider, model]);
    if (controlsVersion === stamp) return;
    controlsVersion = stamp;
    choices = provider ? modelsAvailable.map(value => ({
      providerId: provider.id, modelId: value.id, thinking: value.thinking, label: value.label,
    })) : [];
    const current = selectedChoice();
    const label = current?.label ?? app.tr('chooseModel');
    modelName.textContent = label;
    const options = current ? thinkingChoices(current.thinking) : [];
    effort.textContent = currentThinking(options, model?.thinking)?.label ?? 'default';
    thinking.hidden = !current;
    thinking.disabled = options.length < 2;
    effortArrow.toggleAttribute('hidden', thinking.disabled);
    if (thinking.disabled) thinking.removeAttribute('aria-haspopup');
    else thinking.setAttribute('aria-haspopup', 'menu');
    thinking.dataset.hint = app.tr('thinkingOptions') + ' · ' + effort.textContent;
    thinking.setAttribute('aria-label', thinking.dataset.hint);
    models.dataset.hint = label;
    models.setAttribute('aria-label', label);
    models.hidden = !choices.length;
    configure.hidden = Boolean(choices.length);
  }

  function update(session = currentSession()): void {
    if (session?.goal && draft.value.directive && !draft.pending) {
      const requestId = draft.value.submission?.requestId;
      const acceptedHere = requestId && (requestId === session.goal.pendingRequestId ||
        session.turns.some(turn => turn.input.requestId === requestId));
      if (!acceptedHere) {
        showFeedback(app.tr('goalConflict'), 'info');
        app.putDraft(key, editDraft(draft.value, { directive: undefined }));
        return;
      }
    }
    if (editorText.value !== draft.value.text) {
      editorText.value = draft.value.text;
    }
    const waiting = awaitingApproval(session);
    if (waiting || draft.pending) completion.close();
    const longform = Boolean(draft.longform) && !waiting;
    if (editor.hasAttribute('data-longform') !== longform) renderLongForm(longform);
    editor.inert = !!draft.restoring;
    writing.inert = editorText.disabled = attach.disabled = long.disabled = waiting || !!(draft.pending && draft.value.queueEdit);
    const goalDraft = !session?.goal && draft.value.directive === 'goal';
    directive.hidden = !goalDraft;
    directive.disabled = Boolean(draft.pending);
    const placeholder = app.tr(goalDraft ? 'goalPlaceholder' : canSteer(session, draft.value) ? 'queuePrompt' : 'messagePlaceholder');
    if (editorText.placeholder !== placeholder) {
      editorText.placeholder = placeholder;
      editorText.setAttribute('aria-label', app.tr(goalDraft ? 'goal' : 'messageInput'));
    }
    goalBar.update(session);
    if (goalBar.element.hidden) visitingGoal = false;
    drawReferences();
    updateModels();
    syncPermission(session);
    syncContext(session);
    syncAction(session);
  }

  primary.addEventListener('contextmenu', event => {
    if (!primary.contains(picker)) return;
    event.preventDefault();
    showTurnActions();
  });
  editor.addEventListener('keydown', event => {
    if (event.isComposing || event.defaultPrevented || !primary.contains(picker)) return;
    if (!(event.altKey && event.key === 'ArrowDown' && (event.target === editorText || event.target === primary))
      && !(event.target === primary && (event.key === 'ContextMenu' || event.shiftKey && event.key === 'F10'))) return;
    event.preventDefault();
    showTurnActions();
  });
  editorText.addEventListener('input', event => {
    if (!awaitingApproval() && editorText.value !== draft.value.text) revise(editorText.value, draft.value.references, draft.value.replace);
    if (!(event instanceof InputEvent && event.isComposing)) completion.update();
  });
  editorText.addEventListener('paste', event => {
    if (event.clipboardData?.files.length && !event.clipboardData.getData('text/plain')) {
      event.preventDefault();
      void dropLocalPaths(event.clipboardData).catch((error: unknown) => app.alert(error));
    }
  });
  editor.addEventListener('keydown', event => {
    if (event.key !== 'Escape' || event.isComposing || event.defaultPrevented) return;
    if (draft.longform) setLongForm(false);
    else if (expandedRefs) { expandedRefs = false; fitReferences() }
    else if (draft.value.queueEdit) cancelEdit();
    else return;
    event.preventDefault();
  });
  editorText.addEventListener('contextmenu', event => {
    event.preventDefault(); event.stopPropagation(); showEditMenu(cursor(event));
  });
  editorText.addEventListener('keydown', event => {
    if (completion.key(event)) return;
    if (event.key === 'ContextMenu' || event.shiftKey && event.key === 'F10') {
      event.preventDefault(); showEditMenu(editorText);
    }
    if (event.key !== 'Enter' || event.isComposing || event.keyCode === 229 || event.shiftKey) return;
    event.preventDefault();
    if ((event.metaKey || event.ctrlKey) && canSteer(currentSession(), draft.value)) sendSteer();
    else app.act(sendDraft);
  });
  editor.addEventListener('dragover', event => {
    if (!event.dataTransfer?.types.some(type => type === 'Files' || type === referenceTransfer)) return;
    event.preventDefault();
    if (awaitingApproval()) return;
    editor.toggleAttribute('data-dragging', true);
  });
  editor.addEventListener('dragleave', event => {
    if (!(event.relatedTarget instanceof Node && editor.contains(event.relatedTarget))) delete editor.dataset.dragging;
  });
  editor.addEventListener('drop', event => {
    if (!event.dataTransfer?.types.some(type => type === 'Files' || type === referenceTransfer)) return;
    event.preventDefault();
    event.stopPropagation();
    delete editor.dataset.dragging;
    const internal = event.dataTransfer.getData(referenceTransfer);
    if (internal) app.act(() => appendReferences(decodeJson(internal,parseReferences)));
    else void dropLocalPaths(event.dataTransfer).catch((error: unknown) => app.alert(error));
  });
  draft.update = update;
  update();
  if (!editor.hasAttribute('data-longform')) renderLongForm(false);
  if (draft.caret) {
    editorText.setSelectionRange(draft.caret.start, draft.caret.end);
    editorText.scrollTop = draft.caret.scroll;
  }
  return {
    connection, editor, update, queue: pendingBar.element, approvalAction,
    focus: () => editorText.focus({ preventScroll: true }),
    viewGoal: () => goalBar.reveal(),
    edit(value: Input, turn: Turn) {
      if (value.directive === 'goal') {
        if (turn.goalId && currentSession()?.goal?.id === turn.goalId) goalBar.reveal(true);
        return;
      }
      if (awaitingApproval() || draft.value.queueEdit || draft.pending || draft.restoring) return;
      revise(value.text, parseReferences(value.references), { turnId: turn.id, requestId: value.requestId });
      editorText.focus();
    },
    dispose() {
      closeTurnMenu?.();
      cancelAnimationFrame(measure);
      resizeTags.disconnect();
      completion.close();
      draft.caret = { start: editorText.selectionStart, end: editorText.selectionEnd, scroll: editorText.scrollTop };
      if (draft.update === update) delete draft.update;
      app.savePendingDraft(key);
    },
  };
}
