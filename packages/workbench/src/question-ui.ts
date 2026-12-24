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

import { pendingQuestions, validAnswer, type PendingQuestion, type UserAnswer } from '@mokrew/contracts/questions';
import type { Session } from '@mokrew/contracts/schema';

export class QuestionForm {
  index = 0;
  readonly answers: UserAnswer[];
  readonly skipped = new Set<number>();
  private readonly custom = new Set<number>();
  constructor(readonly request: PendingQuestion) {
    this.answers = request.questions.map(() => ({ selected: [], text: '' }));
  }
  get current() { return itemAt(this.request.questions, this.index) }
  get answer() { return itemAt(this.answers, this.index) }
  get last() { return this.index === this.answers.length - 1 }
  get customInput() { return this.current.type === 'text' || this.custom.has(this.index) }
  get label() { return this.current.type === 'single' ? 'questionSingle' : this.current.type === 'multiple' ? 'questionMultiple' : 'questionText' }
  ready(i: number) {
    const answer = itemAt(this.answers, i);
    return this.skipped.has(i) || ((!this.custom.has(i) || Boolean(answer.text.trim())) && validAnswer(itemAt(this.request.questions, i), answer));
  }
  get complete() { return this.answers.every((_, i) => this.ready(i)) }
  choose(label?: string) {
    this.skipped.delete(this.index);
    if (this.current.type === 'single') {
      this.answer.selected = label === undefined ? [] : [label];
      if (label === undefined) this.custom.add(this.index);
      else this.clearCustom();
    } else if (label === undefined) {
      if (this.customInput) this.clearCustom();
      else this.custom.add(this.index);
    } else {
      const list = this.answer.selected;
      const at = list.indexOf(label);
      if (at < 0) list.push(label);
      else list.splice(at, 1);
    }
  }
  private clearCustom() {
    this.custom.delete(this.index);
    this.answer.text = '';
  }
  setText(text: string) {
    this.skipped.delete(this.index);
    this.answer.text = text;
  }
  skipItem() {
    if (this.skipped.delete(this.index)) return;
    this.skipped.add(this.index);
    if (!this.last) this.index++;
  }
  args(skip = false) {
    const { sessionId, turnId, requestId } = this.request;
    if (!skip && !this.complete) throw new Error('请先回答或跳过每道题');
    const answers = this.answers.map((a, i) => skip || this.skipped.has(i) ? null : { text: a.text, selected: [...a.selected] });
    return { sessionId, turnId, requestId, answers };
  }
}

// Keep unsubmitted choices local. Incoming batches and background updates never change the selected batch.
export class QuestionForms {
  items: QuestionForm[] = [];
  index = 0;
  collapsed = false;
  get current() { return this.items[this.index] }
  move(delta: number) {
    const size = this.items.length;
    if (size) this.index = (this.index + delta + size) % size;
  }
  sync(session?: Session) {
    const previous = this.current;
    const saved = new Map(this.items.map(item => [item.request.requestId, item]));
    this.items = pendingQuestions(session).map(batch => saved.get(batch.requestId) ?? new QuestionForm(batch));
    this.index = previous && this.items.includes(previous) ? this.items.indexOf(previous) : Math.max(0, Math.min(this.index, this.items.length - 1));
    if (!this.items.length) this.collapsed = false;
  }
}
