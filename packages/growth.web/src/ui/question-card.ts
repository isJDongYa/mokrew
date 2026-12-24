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
import type { Session } from '@mokrew/contracts/schema';
import { answerLimit } from '@mokrew/contracts/questions';
import { QuestionForms } from '@mokrew/workbench/question-ui';
import { button, element, icon } from '@mokrew/workbench/ui/elements';
import type { Workbench } from './web.js';

const drafts = new WeakMap<Workbench, Map<string, QuestionForms>>();

export function createQuestionCard(app: Workbench, layout: (submitted?: boolean) => void) {
  const cache = drafts.get(app) ?? new Map<string, QuestionForms>();
  drafts.set(app, cache);
  const card = element('section', 'session-questions');
  card.hidden = true;
  card.setAttribute('aria-label', app.tr('askUser'));
  const header = element('div', 'question-header');
  const body = element('div', 'question-body');
  const footer = element('div', 'question-footer');
  const group = element('span', 'question-group');
  const prevGroup = button(app.tr('questionPrevBatch'), () => move(-1), 'chevron-left');
  const nextGroup = button(app.tr('questionNextBatch'), () => move(1), 'chevron-right');
  const toggle = button(app.tr('askUser'), () => {
    forms.collapsed = !forms.collapsed;
    render();
  }, undefined, 'question-toggle');
  const summary = element('span', 'question-summary');
  header.append(toggle, summary, prevGroup, group, nextGroup);
  card.append(header, body, footer);
  let forms = new QuestionForms();
  let rendered: string | undefined;
  let busy: string | undefined;

  function move(delta: number) {
    forms.move(delta);
    forms.collapsed = false;
    render();
  }

  function headerState() {
    const total = forms.items.length;
    group.textContent = app.tr('questionGroup', { n: forms.index + 1, total });
    group.hidden = prevGroup.hidden = nextGroup.hidden = total < 2;
    summary.textContent = forms.collapsed ? forms.current?.current.question ?? '' : app.tr('questionOptional');
  }

  function render() {
    const form = forms.current;
    rendered = form?.request.requestId;
    card.hidden = !form;
    body.replaceChildren();
    footer.replaceChildren();
    if (!form) return;
    headerState();
    toggle.replaceChildren(icon('message-circle-question-mark'), app.tr('askUser'), icon(forms.collapsed ? 'chevron-down' : 'chevron-up'));
    toggle.setAttribute('aria-expanded', String(!forms.collapsed));
    body.hidden = footer.hidden = forms.collapsed;
    if (forms.collapsed) { layout(); return }
    const { current, index, answers } = form;
    const single = answers.length === 1;
    const skipped = form.skipped.has(index);
    const go = (i: number) => {
      form.index = i;
      render();
      body.focus({ preventScroll: true });
    };
    body.tabIndex = -1;
    const row = element('div', 'question-heading');
    const title = element('h3', '', current.question);
    title.id = 'question-' + crypto.randomUUID();
    body.setAttribute('aria-labelledby', title.id);
    row.append(title, element('span', 'question-type', app.tr(form.label)));
    body.append(row);
    const options = element('div', 'question-options');
    const multiple = current.type === 'multiple';
    options.setAttribute('role', multiple ? 'group' : 'radiogroup');
    options.setAttribute('aria-labelledby', title.id);
    const field = element('textarea', 'question-text');
    field.rows = 2;
    field.maxLength = answerLimit;
    field.placeholder = app.tr('questionPlaceholder');
    field.setAttribute('aria-labelledby', title.id);
    field.value = form.answer.text;
    field.hidden = !form.customInput || skipped;
    const submit = button(app.tr('questionSubmit'), () => send(false), undefined, 'question-submit');
    const next = button(app.tr('questionNext'), () => go(index + 1));
    const skipItem = button(app.tr(skipped ? 'questionUndo' : 'questionSkipItem'), () => {
      form.skipItem();
      render();
    });
    const sync = () => {
      submit.disabled = !form.complete || busy === rendered;
      next.hidden = form.last || form.complete;
      submit.hidden = !single && !form.last && !form.complete;
      field.hidden = !form.customInput || form.skipped.has(index);
      field.value = form.answer.text;
      for (const input of options.querySelectorAll('input')) {
        input.checked = !form.skipped.has(index) && (input.value === '' ? form.customInput : form.answer.selected.includes(input.value));
      }
    };
    field.addEventListener('input', () => { form.setText(field.value); sync() });
    if (skipped) {
      body.append(element('div', 'question-skipped', app.tr('questionSkipped')));
    } else if (current.type !== 'text') {
      for (const option of [...current.options, undefined]) {
        const label = element('label', 'question-option');
        const box = element('input');
        box.type = multiple ? 'checkbox' : 'radio';
        box.name = title.id;
        box.value = option?.label ?? '';
        box.addEventListener('change', () => {
          form.choose(option?.label);
          sync();
          layout();
          if (!option && !field.hidden) {
            field.focus({ preventScroll: true });
            field.scrollIntoView({ block: 'nearest' });
          }
        });
        label.append(box, element('span', '', option?.label ?? app.tr('questionCustom')));
        if (option?.recommended) label.append(element('small', 'question-recommended', app.tr('questionRecommended')));
        if (option?.description) label.append(element('span', 'question-description', option.description));
        options.append(label);
      }
      body.append(options);
    }
    body.append(field);
    footer.append(button(app.tr(single ? 'questionSkip' : 'questionSkipBatch'), () => send(true), undefined, 'question-skip'));
    if (!single) {
      const pages = element('div', 'question-pages');
      answers.forEach((_, i) => {
        const page = button(app.tr('questionNumber', { n: i + 1, total: answers.length }), () => go(i));
        page.textContent = String(i + 1);
        page.setAttribute('aria-current', String(i === index));
        if (form.skipped.has(i)) page.dataset.state = 'skipped';
        else if (form.ready(i)) page.dataset.state = 'complete';
        pages.append(page);
      });
      footer.append(pages);
      if (index > 0) footer.append(button(app.tr('questionPrevious'), () => go(index - 1)));
      footer.append(skipItem, next);
    }
    footer.append(submit);
    sync();
    body.scrollTop = 0;
    layout();

    function send(skip: boolean) {
      if (!form || busy || form !== forms.current || !skip && !form.complete) return;
      const args = form.args(skip);
      if (args.answers.some(Boolean)) layout(true);
      busy = args.requestId;
      card.inert = true;
      app.act(async () => {
        try {
          await app.api('question.answer', args);
        } finally {
          busy = undefined;
          card.inert = false;
          await app.refresh();
        }
      });
    }
  }
  function update(session: Session | undefined, approval: boolean) {
    if (!session) { card.hidden = true; return }
    const key = app.state?.tree + '/' + session.id;
    forms = cache.get(key) ?? new QuestionForms();
    forms.sync(session);
    if (forms.current) cache.set(key, forms);
    else cache.delete(key);
    if (rendered !== forms.current?.request.requestId) render();
    else if (forms.current) headerState();
    card.hidden = approval || !forms.current;
  }
  return { element: card, update };
}
