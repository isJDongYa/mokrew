import type { GoalCheck, Session } from '@mokrew/contracts/schema';
import { goalCheckLabel, goalStateLabel } from '@mokrew/workbench/session-ui';
import type { Label } from '@mokrew/workbench/workbench-ui';
import { describeTool } from './conversation-tools.js';
import { button, element, icon } from './dom.js';
import type { Workbench } from './web.js';

export function createGoalBar(app: Workbench, id: string | undefined, focusMessage: () => void) {
  const bar = element('div', 'composer-goal');
  bar.tabIndex = -1;
  bar.setAttribute('role', 'group');
  bar.setAttribute('aria-label', app.tr('goal'));
  const row = element('div', 'composer-goal-row');
  const title = element('span', 'composer-goal-title');
  title.append(icon('target'), app.tr('goal'));
  const objective = element('span', 'composer-goal-objective');
  const state = element('span', 'composer-goal-status');
  state.setAttribute('role', 'status');
  const actions = element('div', 'composer-goal-actions');
  const control = button('', () => change(bar.dataset.action === 'pause' ? 'pause' : 'resume'), undefined, 'composer-goal-control');
  const more = button(app.tr('goalMore'), showMenu, 'ellipsis');
  more.setAttribute('aria-haspopup', 'menu');
  const close = button(app.tr('close'), collapse, 'x');
  actions.append(control, more, close);
  row.append(title, objective, state, actions);

  const prompt = element('div', 'composer-goal-confirm');
  const question = element('span');
  const cancel = button(app.tr('cancel'), dismiss);
  const clear = button(app.tr('goalClear'), () => change('clear'), undefined, 'danger');
  prompt.append(question, cancel, clear);
  bar.append(row, prompt);
  prompt.hidden = true;
  const editor = element('div', 'composer-goal-editor');
  const editTitle = element('span', 'composer-goal-title');
  editTitle.append(icon('target'), app.tr('goalEdit'));
  const input = element('textarea');
  input.setAttribute('aria-label', app.tr('goalEdit'));
  input.rows = 2;
  const save = button(app.tr('save'), saveEdit, undefined, 'composer-goal-save');
  const discard = button(app.tr('cancel'), dismiss);
  const warning = element('span', 'composer-goal-warning', app.tr('goalChanged'));
  warning.setAttribute('role', 'alert');
  const editActions = element('div', 'composer-goal-buttons');
  editActions.append(discard, save);
  editor.append(editTitle, editActions, input, warning);
  let editing: number | undefined;
  let currentId: string | undefined;
  let busy = false;
  let revealed = false;
  function collapse() {
    revealed = false;
    update(id ? app.session(id) : undefined);
    focusMessage();
  }
  function dismiss() {
    if (busy) return;
    editing = undefined;
    editor.remove();
    prompt.hidden = true;
    row.hidden = false;
    update(id ? app.session(id) : undefined);
    if (bar.hidden) focusMessage();
    else more.focus({ preventScroll: true });
  }
  bar.addEventListener('keydown', event => {
    if (event.isComposing || event.keyCode === 229) return;
    if (event.key === 'Escape') {
      event.stopPropagation();
      if (editing !== undefined || !prompt.hidden) dismiss();
      else collapse();
    } else if (event.target === input && event.key === 'Enter' && (event.ctrlKey || event.metaKey)) {
      event.preventDefault();
      event.stopPropagation();
      saveEdit();
    }
  });
  input.addEventListener('input', () => update(id ? app.session(id) : undefined));
  function reveal(edit = false) {
    const session = id ? app.session(id) : undefined;
    if (!session?.goal || busy) return;
    update(session);
    revealed = session.goal.status === 'complete' || session.goal.status === 'partial';
    if (edit && editing === undefined) {
      editing = session.goal.revision ?? 0;
      input.value = session.goal.objective;
      prompt.hidden = true;
      row.hidden = true;
      bar.append(editor);
    }
    update(session);
    (editing !== undefined ? input : prompt.hidden ? bar : cancel).focus({ preventScroll: true });
  }
  function saveEdit() {
    if (!id || !currentId || editing === undefined || save.disabled || busy) return;
    const goalId = currentId;
    const revision = editing;
    const text = input.value.trim();
    busy = true;
    update(app.session(id));
    app.act(async () => {
      try {
        await app.api('goal.edit', { session: id, goalId, revision, text });
        editing = undefined;
        editor.remove();
        row.hidden = false;
        revealed = false;
        await app.refresh();
        focusMessage();
      } finally {
        busy = false;
        update(app.session(id));
      }
    });
  }
  function showMenu() {
    const goal = id && app.session(id)?.goal;
    if (!goal) return;
    app.popups.menu(more, [
      { label: app.tr('goalEdit'), icon: 'pencil-line', run: () => {
        if (goal.id === currentId) reveal(true);
      } },
      { label: app.tr('goalCopy'), icon: 'copy', run: () => app.act(() => navigator.clipboard.writeText(goal.objective)) },
      { label: app.tr('goalClear') + '…', danger: true, icon: 'trash-2', run: () => {
        if (goal.id !== currentId || bar.hidden) return;
        row.hidden = true;
        prompt.hidden = false;
        cancel.focus({ preventScroll: true });
      } },
    ], { session: true });
  }
  function change(action: 'pause' | 'resume' | 'clear') {
    if (!id || busy || !currentId) return;
    const goalId = currentId;
    busy = true;
    update(app.session(id));
    app.act(async () => {
      try {
        await app.api('goal.' + action, { session: id, goalId });
        await app.refresh();
      } finally {
        busy = false;
        update(app.session(id));
      }
    });
  }
  function update(session?: Session) {
    const goal = session?.goal;
    if (currentId !== goal?.id) {
      currentId = goal?.id;
      editing = undefined;
      editor.remove();
      revealed = false;
      row.hidden = false;
      prompt.hidden = true;
    }
    const finished = goal?.status === 'complete' || goal?.status === 'partial';
    if (!finished) revealed = false;
    bar.hidden = !goal || finished && !revealed && editing === undefined && prompt.hidden;
    if (bar.hidden || !goal || !session) return;
    const active = goal.status === 'active';
    const blocked = goal.status === 'blocked';
    control.hidden = finished;
    close.hidden = !finished;
    if (editing !== undefined) {
      const label = app.tr(finished || blocked ? 'goalSaveRun' : 'save');
      if (save.textContent !== label) {
        save.textContent = label;
        save.setAttribute('aria-label', label);
      }
      warning.hidden = busy || editing === (goal.revision ?? 0);
      input.readOnly = discard.disabled = busy;
      save.disabled = busy || !warning.hidden || !input.value.trim() || input.value.trim() === goal.objective;
    }
    const retry = goalStateLabel(session) === 'goalCheckFailed';
    const label: Label = active ? 'goalPauseShort' : blocked ? 'goalRetry' : retry ? 'goalRetryCheck' : 'goalResumeShort';
    const glyph = active ? 'pause' : retry || blocked ? 'refresh-cw' : 'play';
    bar.dataset.action = active ? 'pause' : 'resume';
    bar.dataset.status = goal.status;
    if (objective.textContent !== goal.objective) objective.textContent = objective.title = goal.objective;
    const status = app.tr(goalStateLabel(session));
    if (state.textContent !== status) state.textContent = status;
    state.title = goal.reason ?? status;
    question.textContent = app.tr(goal.pendingRequestId ? 'goalClearQueued' : active ? 'goalClearRunning' : 'goalClearPrompt');
    control.disabled = more.disabled = clear.disabled = cancel.disabled = busy;
    if (control.dataset.label !== label || control.textContent !== app.tr(label)) {
      control.dataset.label = label;
      control.replaceChildren(icon(glyph), app.tr(label));
      control.setAttribute('aria-label', app.tr(active ? 'goalPause' : label === 'goalResumeShort' ? 'goalResume' : label));
    }
  }
  return { element: bar, update, reveal };
}

function checkLog(app: Workbench, session: Session, check: GoalCheck) {
  const log = element('div', 'conversation-goal-log');
  for (const { item, evidence } of check.result?.skipped ?? []) {
    const entry = element('div', 'conversation-goal-entry');
    entry.append(icon('file-search'), element('span', '', item + ' · ' + evidence));
    log.append(entry);
  }
  const seen = new Set<string>();
  for (const step of check.steps ?? []) {
    if (step.kind !== 'assistant') continue;
    for (const call of step.tools) {
      if (call.name === 'goal_check_result') continue;
      const parent = call.name === 'goal_read_parent_turns';
      const { title, target, statusText } = describeTool(app, session, call);
      const name = parent ? app.tr('goalReadTurn') : target && call.name !== 'terminal_run' ? title + ' · ' + target : title;
      const key = name + ' ' + statusText;
      if (seen.has(key)) continue;
      seen.add(key);
      const entry = element('div', 'conversation-goal-entry');
      entry.append(icon(parent ? 'messages-square' : call.name === 'terminal_run' ? 'terminal' : 'file-text'),
        element('span', '', name), element('span', 'muted', statusText));
      log.append(entry);
    }
  }
  if (check.usage?.total !== undefined) log.append(element('span', 'muted', app.tr('goalUsage') + ' · ' + check.usage.total.toLocaleString(app.language)));
  const missing = check.usageAttempts?.filter(attempt => attempt.usage?.total === undefined).length;
  if (missing) log.append(element('span', 'muted', app.tr('providerUnreported') + ' · ' + missing));
  return log;
}

export function goalFooter(app: Workbench, session: Session, check: GoalCheck, previous?: HTMLDetailsElement, viewGoal?: () => void) {
  const panel = previous ?? element('details', 'conversation-goal-check');
  const { result } = check;
  const status = result?.outcome ?? check.status;
  const changed = panel.dataset.check !== check.turnId;
  const latest = session.turns.at(-1)?.goalCheck?.turnId === check.turnId;
  if (changed || panel.dataset.status !== status) {
    panel.open = latest && (status === 'blocked' || status === 'failed' || status === 'partial');
    delete panel.dataset.log;
  }
  panel.dataset.check = check.turnId;
  panel.dataset.status = status;
  const summary = element('summary');
  const skipped = result?.skipped ?? [];
  const brief = [result?.gaps[0], skipped.length ? app.tr('goalSkippedCount', { count: skipped.length }) : ''].filter(Boolean).join(' · ');
  summary.append(icon('target'), element('span', '', app.tr('goalCheck')),
    element('strong', 'conversation-goal-status', app.tr(goalCheckLabel(check))));
  if (brief) summary.append(element('span', 'conversation-goal-brief', brief));
  summary.append(icon('chevron-down'));

  const detail = element('div', 'conversation-goal-detail');
  const facts = element('div', 'conversation-goal-facts');
  const seen = new Set([brief]);
  function fact(glyph: string, label: Label, text: string) {
    if (seen.has(text)) return;
    seen.add(text);
    const row = element('div', 'conversation-goal-entry');
    row.dataset.kind = label;
    const marker = icon(glyph);
    marker.removeAttribute('aria-hidden');
    marker.setAttribute('role', 'img');
    marker.setAttribute('aria-label', app.tr(label));
    row.append(marker, element('span', '', text));
    facts.append(row);
  }
  for (const text of result?.evidence ?? []) fact('check', 'goalEvidence', text);
  for (const text of result?.gaps.slice(1) ?? []) fact('circle-dashed', 'goalGaps', text);
  for (const { item, reason } of skipped) fact('circle-minus', 'goalSkipped', item + ' · ' + reason);
  for (const text of result?.notes ?? []) fact('info', 'goalNotes', text);
  if (status === 'failed') fact('circle-alert', 'goalCheckFailed', app.tr('goalCheckUnavailable'));
  if (status === 'running') fact('file-search', 'goalChecking', app.tr('goalCheckingNow'));
  const log = checkLog(app, session, check);
  if (!facts.childElementCount && !log.childElementCount) {
    log.append(element('span', 'muted', app.tr('goalNoLog')));
  }
  detail.append(facts, log);
  panel.ontoggle = null;
  if (log.childElementCount && facts.childElementCount) {
    const audit = button('', () => {
      if (panel.dataset.log) delete panel.dataset.log;
      else panel.dataset.log = 'true';
      display();
    }, undefined, 'conversation-goal-audit');
    function display() {
      facts.hidden = Boolean(panel.dataset.log);
      log.hidden = !facts.hidden;
      const label = app.tr(facts.hidden ? 'goalDetails' : 'goalAudit');
      audit.setAttribute('aria-label', label);
      if (facts.hidden) audit.replaceChildren(icon('arrow-left'), label);
      else audit.replaceChildren(label, icon('arrow-right'));
    }
    display();
    panel.ontoggle = () => {
      if (panel.open || !panel.dataset.log) return;
      delete panel.dataset.log;
      display();
    };
    detail.append(audit);
  }
  if (viewGoal) detail.append(button(app.tr('goalView'), viewGoal, undefined, 'conversation-goal-audit'));
  panel.replaceChildren(summary, detail);
  return panel;
}
