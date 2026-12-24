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
import { readSession } from '@mokrew/contracts/action-results';
import { flag, reader, shape } from '@mokrew/contracts/response-checks';
import { createInterface } from 'node:readline/promises';
import { answerText, pendingQuestions, validAnswer, type PendingQuestion } from '@mokrew/contracts/questions';
import { QuestionForms, type QuestionForm } from '@mokrew/workbench/question-ui';
import type { Context } from './context.js';
import { interactiveTerminal, safeTerminal, type Result } from './conversation.js';

const key = (context: Context) => 'questions:' + context.needSession().id;
const types = { single: '单选', multiple: '多选', text: '自由回答' };

export function listQuestions(context: Context): Result {
  const entries = context.numbered(key(context), pendingQuestions(context.session).map(batch => ({ ...batch, id: batch.requestId })));
  const text = entries.map(({ number, questions }) => number + '. ' + questions.map(q => q.question).join(' / ')).join('\n');
  return { data: entries, text: text ? text + '\n运行 mk que ans <序号> 回答，或用 mk que skip <序号> 跳过。' : '当前会话没有待回答的问题' };
}

async function submit(context: Context, request: PendingQuestion, answers: unknown): Promise<Result> {
  const { sessionId, turnId, requestId } = request;
  const data = await context.call('question.answer', { sessionId, turnId, requestId, answers }).then(reader(shape({ skipped: flag })));
  return { data, text: data.skipped ? '已跳过此组问题' : '已提交整组回答。用 mk ss wait 等待回复，或用 mk ss ct 查看结果。' };
}

export async function answerQuestions(context: Context, json: boolean, selector?: string, skip = false,
  supplied?: { answers: unknown }): Promise<Result> {
  const slot = key(context);
  const requests = pendingQuestions(context.session);
  const id = selector && context.selector(slot, selector, 'question list').id;
  const target = selector === undefined ? requests[0] : requests.find(item => item.requestId === id);
  if (!target) throw new Error('找不到待回答的提问，请运行 mk que ls');
  if (skip || supplied) {
    if (!selector) throw new Error('需要指定提问 ID 或列表序号');
    return submit(context, target, !skip && supplied ? supplied.answers : target.questions.map(() => null));
  }
  if (!interactiveTerminal(json)) throw new Error('非交互模式请使用 mk que ans <ID|序号> --from <JSON 文件或 ->');
  const tty = createInterface({ input: process.stdin, output: process.stderr, terminal: true });
  const stop = new AbortController();
  tty.on('SIGINT', () => stop.abort());
  tty.on('close', () => stop.abort());
  const signal = AbortSignal.any([stop.signal, context.signal]);
  const print = (value: string) => process.stderr.write(safeTerminal(value) + '\n');
  const forms = new QuestionForms();
  forms.sync(context.session);
  forms.index = requests.indexOf(target);
  const touched = new Set<QuestionForm>();
  try {
    print('输入选项序号，多选用逗号分隔，其他答案直接输入。:s 跳过此题  :p 上一题  :n 下一题');
    print(':g 查看各组  :g 组号 切换提问  :skip 跳过整组  :send 提交整组  :q 退出');
    while (!signal.aborted && forms.current) {
      const form = forms.current;
      const { current, index, answers } = form;
      print('\n◆ 第 ' + (forms.index + 1) + '/' + forms.items.length + ' 组  ·  第 ' + (index + 1) + '/' + answers.length + ' 题  ·  ' + types[current.type]);
      print(current.question);
      current.options.forEach((item, i) => print('  ' + (i + 1) + '. ' + item.label +
        (item.recommended ? '（推荐）' : '') + (item.description ? '  ' + item.description : '')));
      if (form.ready(index)) print('  当前选择  ' + (form.skipped.has(index) ? '已跳过' : answerText(form.answer)));
      const line = (await tty.question(form.complete ? '回车提交整组，或输入新回答 › ' : '回答 › ', { signal })).trim();
      if (line === ':q') break;
      const choose = /^:g\s*(\d+)$/u.exec(line);
      if (line === ':g' || choose) {
        forms.sync(await context.call('session.show', { id: target.sessionId }).then(readSession));
        if (!forms.current) return { data: null, notice: '当前会话没有待回答的问题' };
        if (choose) {
          const next = Number(choose[1]) - 1;
          if (forms.items[next]) forms.index = next;
          else print('组号无效');
        } else forms.items.forEach((item, i) => print((i + 1) + '. ' + item.request.questions.map(q => q.question).join(' / ')));
        continue;
      }
      if (line === ':p' || line === ':n') {
        form.index = (index + (line === ':p' ? -1 : 1) + answers.length) % answers.length;
        continue;
      }
      if (line === ':skip' || line === ':send' || !line && form.complete) {
        if (line !== ':skip' && !form.complete) { print('请先回答或跳过每一道题'); continue }
        const result = await submit(context, form.request, form.args(line === ':skip').answers);
        touched.delete(form);
        const next = forms.items.find(item => touched.has(item));
        if (!next) return result;
        if (result.text !== undefined) print(result.text);
        forms.items.splice(forms.index, 1);
        forms.index = forms.items.indexOf(next);
        continue;
      }
      if (line === ':s') { form.skipItem(); touched.add(form); continue }
      const numbers = current.type !== 'text' && /^\d+(?:[,， ]+\d+)*$/u.test(line);
      const selected = numbers ? line.split(/[,， ]+/u).map(n => current.options[Number(n) - 1]?.label ?? '') : [];
      const answer = { selected, text: numbers ? '' : line.replace(/^=/u, '') };
      if (!validAnswer(current, answer)) { print('回答无效，请核对选项，自定义数字可在前面加 ='); continue }
      form.skipped.delete(index);
      answers[index] = answer;
      touched.add(form);
      if (!form.last) form.index++;
    }
  } catch (error) {
    if (!signal.aborted) throw error;
  } finally { tty.close() }
  return { data: null, notice: '已退出，未提交的回答不会发送。' };
}
