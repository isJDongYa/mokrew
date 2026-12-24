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
import { isList, strings } from './field-values.js';
import { record, type Session } from './schema.js';

export interface UserQuestion {
  question: string;
  type: 'single' | 'multiple' | 'text';
  options: { label: string; description?: string; recommended?: boolean }[];
}
export interface UserAnswer { selected: string[]; text: string }
// A null entry is an explicit skip. An absent answers array means the batch is open.
export interface QuestionRequest { id: string; questions: UserQuestion[]; answers?: (UserAnswer | null)[] }
export interface PendingQuestion { sessionId: string; turnId: string; requestId: string; questions: UserQuestion[] }
export const answerLimit = 2000;

export function pendingQuestions(session?: Session): PendingQuestion[] {
  const batches: PendingQuestion[] = [];
  if (!session || session.archive) return batches;
  for (const turn of session.turns) {
    if (turn.status === 'stopping' || turn.status === 'stopped' || turn.id === session.replacement?.targetTurnId) continue;
    for (const step of turn.steps) {
      if (step.kind !== 'assistant') continue;
      for (const { question } of step.tools) {
        if (question && !question.answers) batches.push({
          sessionId: session.id, turnId: turn.id, requestId: question.id, questions: question.questions,
        });
      }
    }
  }
  return batches;
}

export function validAnswer(question: UserQuestion, answer: UserAnswer): boolean {
  const text = answer.text.trim();
  const selected = answer.selected;
  if (answer.text.length > answerLimit || !text && !selected.length) return false;
  if (question.type === 'single' && selected.length + Number(Boolean(text)) !== 1) return false;
  if (question.type === 'text' && selected.length) return false;
  return new Set(selected).size === selected.length && selected.every(label => question.options.some(item => item.label === label));
}

export function parseAnswers(questions: UserQuestion[], input: unknown): (UserAnswer | null)[] {
  if (!isList(input) || input.length !== questions.length) throw new Error('请回答或跳过每一道题后再提交');
  return questions.map((question, index) => {
    if (input[index] === null) return null;
    const item = record(input[index], '回答');
    const selected = item.selected === undefined ? [] : item.selected;
    const text = item.text === undefined ? '' : item.text;
    if (typeof text !== 'string' || !strings(selected) || selected.length > question.options.length ||
      Object.keys(item).some(key => key !== 'selected' && key !== 'text') || !validAnswer(question, { selected, text })) {
      throw new Error('第 ' + (index + 1) + ' 题的回答无效');
    }
    return { selected: [...selected], text: text.trim() };
  });
}

export function answerText(answer: UserAnswer): string {
  return [...answer.selected, answer.text].filter(Boolean).join('、');
}

export function questionHistory(request: QuestionRequest, skipped = '已跳过'): string {
  return request.questions.map(({ question }, index) => {
    const answer = request.answers?.[index];
    return question + (answer === undefined ? '' : '  →  ' + (answer ? answerText(answer) : skipped));
  }).join('\n');
}
