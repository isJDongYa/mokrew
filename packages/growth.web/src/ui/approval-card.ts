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
import { approvalForSession, createApprovalReview, type ApprovalRange } from '@mokrew/workbench/approval-ui';
import type { Session } from '@mokrew/contracts/schema';
import { button, element, icon } from '@mokrew/workbench/ui/elements';
import type { Workbench } from './web.js';

function detail(label: string, text: string): HTMLElement {
  const disclosure = element('details', 'session-approval-detail');
  const summary = element('summary');
  summary.append(icon('chevron-right'), label);
  disclosure.append(summary, element('pre', '', text));
  return disclosure;
}

function scopePicker(app: Workbench, range: ApprovalRange, content: HTMLElement, footer: HTMLElement) {
  const { targets, scopes, labels } = range;
  const settings = element('div');
  settings.id = 'approval-choices-' + crypto.randomUUID();
  const choices = element('div', 'session-approval-choices');
  choices.hidden = true;
  const hint = element('div', 'session-approval-hint');
  hint.setAttribute('aria-live', 'polite');
  const summary = element('span');
  const editable = targets.length > 1 || scopes.length > 1;
  const toggle = button('', event => {
    choices.hidden = !choices.hidden;
    sync();
    if (!choices.hidden && event.detail === 0) choices.querySelector<HTMLInputElement>('input:checked')?.focus({ preventScroll: true });
  }, undefined, 'session-approval-range');
  toggle.setAttribute('aria-controls', settings.id);
  toggle.append(icon('sliders-horizontal'), summary, icon('chevron-down'));
  function options<T extends keyof typeof labels>(key: string, name: string, values: readonly T[], select: (value: T) => void) {
    if (values.length < 2) return;
    const group = element('div', 'session-approval-options');
    group.setAttribute('role', 'radiogroup');
    group.setAttribute('aria-label', name);
    group.append(element('span', '', name));
    for (const value of values) {
      const label = element('label');
      const radio = element('input');
      radio.type = 'radio';
      radio.name = settings.id + '-' + key;
      radio.value = value;
      radio.checked = value === values[0];
      radio.addEventListener('change', () => { if (radio.checked) { select(value); sync() } });
      label.append(radio, labels[value]);
      group.append(label);
    }
    choices.append(group);
  }
  function sync(): void {
    const text = range.summary;
    summary.textContent = text;
    toggle.setAttribute('aria-label', app.tr('approvalAdjust') + ' · ' + text);
    toggle.setAttribute('aria-expanded', String(!choices.hidden));
    hint.hidden = !range.wider && choices.hidden;
    hint.toggleAttribute('data-wide', range.wider);
    hint.replaceChildren(element('p', '', range.hint));
    for (const path of range.directories) hint.append(element('div', 'session-approval-target', path));
    if (settings.isConnected && (!choices.hidden || range.wider)) settings.scrollIntoView({ block: 'nearest' });
  }
  options('target', app.tr('approvalTarget'), targets, value => { range.target = value });
  options('scope', app.tr('approvalScope'), scopes, value => { range.scope = value });
  settings.append(choices, hint);
  content.append(settings);
  footer.append(editable ? toggle : summary);
  sync();
}

export function createApprovalCard(app: Workbench, turnAction: HTMLElement) {
  const card = element('section', 'session-approval');
  card.dataset.approvalCard = '';
  card.tabIndex = -1;
  card.hidden = true;
  const titleId = 'approval-' + crypto.randomUUID();
  card.setAttribute('aria-labelledby', titleId);
  let requestId: string | undefined;
  const focus = () => card.focus({ preventScroll: true });

  function update(session?: Session): boolean {
    const source = approvalForSession(app.state, session);
    const id = source?.id;
    if (requestId === id) return Boolean(id);
    const hadFocus = card.contains(document.activeElement);
    requestId = id;
    card.hidden = !id;
    card.replaceChildren();
    if (!source || !app.state) return false;
    const model = createApprovalReview(app.state, source, (key, values) => app.tr(key, values));

    const review = element('div', 'session-approval-review');
    const header = element('div', 'session-approval-header');
    const heading = element('h3', 'session-approval-title');
    heading.id = titleId;
    const content = element('div', 'session-approval-content');
    const controls = element('div', 'session-approval-controls');
    const feedback = element('p', 'session-approval-feedback');
    feedback.setAttribute('role', 'alert');
    feedback.hidden = true;
    const actions = element('div', 'session-approval-actions');
    const deny = button(model.deny, () => decide(false), undefined, 'session-approval-deny');
    const allow = button(model.allow, () => decide(true), undefined, 'session-approval-allow');
    deny.dataset.approvalDeny = '';
    allow.dataset.approvalAllow = '';
    const stop = model.kind === 'stop';
    if (stop) allow.classList.add('session-approval-stop');
    heading.append(icon(model.kind === 'connection' ? 'monitor' : stop ? 'circle-stop' : 'shield-question-mark'), model.title);
    for (const { kind, text } of model.lines) {
      const tag = kind === 'command' ? 'pre' : kind === 'reason' || kind === 'coverage' ? 'p' : 'div';
      content.append(element(tag, kind === 'command' ? 'session-approval-target session-approval-command' : 'session-approval-' + kind, text));
    }
    const pending = source.pending;
    if (pending?.request.targets.some(entry => entry.kind === 'operation') &&
        !/^(?:file|document)_/u.test(pending.call.name) && Object.keys(pending.call.input).length) {
      content.append(detail(app.tr('approvalCommandDetails'), JSON.stringify(pending.call.input, null, 2)));
    }
    if (model.range) scopePicker(app, model.range, content, controls);
    else if (model.note) {
      const note = element('span', 'session-approval-note');
      note.append(icon(model.kind === 'connection' ? 'unplug' : 'clock'), model.note);
      controls.append(note);
    }
    actions.append(deny, allow);
    controls.append(actions);
    header.append(heading, turnAction);
    review.append(header, content);
    card.append(review, feedback, controls);
    if (hadFocus) focus();

    function decide(confirmed: boolean): void {
      if (requestId !== id || allow.disabled) return;
      const { action, args } = model.resolve(confirmed);
      const inputs = card.querySelectorAll<HTMLInputElement | HTMLButtonElement>('button, input');
      if (card.contains(document.activeElement)) focus();
      feedback.hidden = true;
      for (const input of inputs) input.disabled = true;
      app.act(async () => {
        try {
          await app.api(action, args);
          await app.refresh();
        } catch (error) {
          if (requestId !== id) return;
          feedback.textContent = error instanceof Error ? error.message : String(error);
          feedback.hidden = false;
        } finally {
          for (const input of inputs) input.disabled = false;
        }
      });
    }
    return true;
  }

  return { element: card, update, focus };
}
