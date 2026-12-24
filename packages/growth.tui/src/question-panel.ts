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
import { itemAt } from '@mokrew/contracts/field-values';
import { answerLimit } from '@mokrew/contracts/questions';
import type { TuiInput, TuiTextEditor } from '@mokrew/contracts/tui';
import type { QuestionForms, QuestionForm } from '@mokrew/workbench/question-ui';
import type { Label } from '@mokrew/workbench/workbench-ui';
import type { Choice, Pages, Tone, View } from './view.js';
import { clean } from './conversation.js';

type Line = { text: string; tone: Tone; choice?: Choice };

export class QuestionPanel {
  private pages: Pages = { v: 0, h: 0 };
  private inputPages: Pages = { v: 0, h: 0 };
  private showing = '';
  private busy = false;
  editor: TuiTextEditor | undefined;

  constructor(readonly forms: QuestionForms, private tr: (key: Label, values?: Record<string, number>) => string,
    private submit: (form: QuestionForm, skip: boolean) => Promise<void>) {}

  edit(event: TuiInput, view: View) {
    if (view.focusId !== 'answer-input' || !this.editor || event.kind === 'mouse') return false;
    if (event.kind === 'key' && (event.name === 'tab' || event.name === 'enter' && !event.shift && !event.ctrl)) {
      if (event.name === 'enter') {
        const form = this.forms.current;
        if (form?.complete) view.focus('submit');
        else if (form && !form.last) form.index++;
        else view.focus('prev');
        return true;
      }
      return false;
    }
    const input = event.kind === 'paste' ? { ...event, text: clean(event.text.replace(/\r\n?/gu, '\n')) } : event;
    const before = this.editor.value;
    this.editor.edit(input, true, view.fieldAt('answer-input')?.width);
    if (this.editor.value.length > answerLimit) this.editor.value = before;
    this.forms.current?.setText(this.editor.value);
    return true;
  }

  paint(view: View, active: boolean) {
    const form = this.forms.current;
    if (!form) return;
    const { surface, frame } = view;
    const { current, index, answers } = form;
    const tr = this.tr;
    const total = this.forms.items.length;
    const multi = answers.length > 1;
    const skipped = form.skipped.has(index);
    const field = form.customInput && !skipped;
    const key = form.request.requestId + '/' + index + '/' + field;
    const changed = this.showing !== key;
    if (changed) {
      this.showing = key;
      this.pages.v = 0;
      this.inputPages.v = 0;
      this.editor = field ? surface.editor(form.answer.text) : undefined;
    }
    const width = Math.min(frame.columns - 2, 84);
    const inner = width - (width < 44 ? 4 : 6);
    const lines: Line[] = [];
    const add = (text: string, tone: Tone, choice?: Choice) => {
      for (const part of surface.wrap(clean(text), inner)) {
        lines.push({ text: part, tone, ...(choice !== undefined && { choice }) });
      }
    };
    const option = (id: string, text: string, checked: boolean, label?: string) => {
      const mark = current.type === 'multiple' ? checked ? '[x]' : '[ ]' : checked ? '●' : '○';
      const tone = checked ? 'accent' : 'secondary';
      add(' ' + mark + ' ' + text, tone, { id, label: text, tone, close: false, use: () => form.choose(label) });
    };
    add(current.question, 'normal');
    if (skipped) add(tr('questionSkipped'), 'muted');
    else if (current.type !== 'text') {
      add('', 'normal');
      current.options.forEach((opt, i) => {
        option('option-' + i, opt.label + (opt.recommended ? '  · ' + tr('questionRecommended') : ''), form.answer.selected.includes(opt.label), opt.label);
        if (opt.description) add('    ' + opt.description, 'muted');
      });
      option('custom', tr('questionCustom'), field);
    }
    const send = async (skip: boolean) => {
      if (this.busy || this.forms.current !== form || !skip && !form.complete) return;
      this.busy = true;
      try { await this.submit(form, skip) } finally { this.busy = false }
    };
    const actions: Choice[] = [];
    const action = (id: string, label: Label, use: Choice['use'], disabled = false) =>
      actions.push({ id, label: tr(label), use, close: false, tone: id === 'submit' ? 'accent' : 'normal', disabled });
    action('skip-group', multi ? 'questionSkipBatch' : 'questionSkip', () => send(true));
    if (multi) {
      if (index) action('prev', 'questionPrevious', () => { form.index-- });
      action('skip-item', skipped ? 'questionUndo' : 'questionSkipItem', () => form.skipItem());
      if (!form.last) action('next', 'questionNext', () => { form.index++ });
    }
    if (form.last || form.complete) action('submit', 'questionSubmit', () => send(false), !form.complete);
    let rows = 1, used = 0;
    for (const item of actions) {
      const cells = Math.min(inner, surface.textWidth(item.label) + 2);
      if (used && used + cells > inner) { rows++; used = 0 }
      used += cells + 1;
    }
    const inputHeight = field ? frame.rows > 16 ? 3 : 1 : 0;
    const padding = frame.rows > 15 ? 1 : 0;
    const progress = (multi ? tr('questionNumber', { n: index + 1, total: answers.length }) + ' · ' : '') + tr(form.label);
    const group = total > 1 ? tr('questionGroup', { n: this.forms.index + 1, total }) : '';
    const stacked = group && surface.textWidth(progress) + surface.textWidth(group) + 9 > inner ? 1 : 0;
    const fixed = 3 + rows + inputHeight + padding * 2 + stacked;
    const visible = Math.max(1, Math.min(lines.length, frame.rows - fixed - 2));
    const height = fixed + visible;
    const area = { x: Math.floor((frame.columns - width) / 2), y: Math.max(0, Math.floor((frame.rows - height) / 2)), width, height };
    const x = area.x + (width - inner) / 2, y = area.y + 1;
    view.bounds = area;
    view.clear(area);
    view.box(area, ' ' + tr('askUser') + ' ', 'muted');
    let lineY = y + 1 + padding + stacked;
    const page = view.page('questions', { x, y: lineY, width: inner, height: visible },
      lines.length, 0, this.pages, ' ' + tr('askUser') + ' ', undefined, area.y);
    view.text(x, y, progress, inner, 'accent');
    if (group) {
      const n = Math.min(surface.textWidth(group), inner - 8);
      const left = x + inner - n - 8;
      view.control(left, y + stacked, 3, { id: 'previous-group', label: ' ‹ ', close: false, use: () => this.forms.move(-1) });
      view.text(left + 4, y + stacked, group, n, 'secondary');
      view.control(left + 5 + n, y + stacked, 3, { id: 'next-group', label: ' › ', close: false, use: () => this.forms.move(1) });
    }
    let firstChoice: string | undefined;
    for (let i = page.start; i < page.end; i++) {
      const line = itemAt(lines, i);
      if (line.choice) {
        const id = line.choice.id + '-' + i;
        firstChoice ??= id;
        view.control(x, lineY, inner, { ...line.choice, id }, line.text);
      } else view.text(x, lineY, line.text, inner, line.tone);
      lineY++;
    }
    if (this.editor) {
      view.field({ x, y: lineY, width: inner, height: inputHeight }, {
        id: 'answer-input', label: tr('questionText'), close: false, use() {},
      }, this.editor, this.inputPages, { editing: true, placeholder: tr('questionPlaceholder') });
    }
    view.buttons({ x, y: lineY + inputHeight + padding, width: inner }, actions);
    const preferred = field ? 'answer-input' : firstChoice ?? (form.complete ? 'submit' : 'skip-item');
    view.finish(changed ? preferred : undefined, active);
  }
}
