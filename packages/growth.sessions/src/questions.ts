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
import { isList } from '@mokrew/contracts/field-values';
import { randomUUID } from 'node:crypto';
import { tool } from '@mokrew/contracts/tool';
import { record, string } from '@mokrew/contracts/schema';
import type { UserQuestion } from '@mokrew/contracts/questions';

const maxQuestions = 6;
const maxOptions = 8;
const fields = {
  question: { type: 'string', maxLength: 400 },
  type: { type: 'string', enum: ['single', 'multiple', 'text'] },
  options: { type: 'array', maxItems: maxOptions, description: '选择题给出 2 至 8 个选项。界面会自动提供自定义输入，文本题无需选项。', items: {
    type: 'object', additionalProperties: false, required: ['label'], properties: {
      label: { type: 'string', maxLength: 100 }, description: { type: 'string', maxLength: 200 },
      recommended: { type: 'boolean', description: '标记建议选项，不自动选择。' },
    },
  } },
};
function line(value: unknown, max: number) {
  const text = string(value, '提问内容').trim();
  if (text.length > max || /[\x00-\x1f\x7f-\x9f\u202a-\u202e\u2066-\u2069]/u.test(text)) throw new Error('问题或选项过长或包含控制字符');
  return text;
}
function parseQuestion(value: unknown): UserQuestion {
  const item = record(value, '问题');
  const { type } = item;
  if (Object.keys(item).some(key => !Object.hasOwn(fields, key)) || type !== 'single' && type !== 'multiple' && type !== 'text') {
    throw new Error('请指定 single、multiple 或 text 问题类型');
  }
  const options = item.options === undefined ? [] : item.options;
  if (!isList(options) || (type === 'text' ? options.length : options.length < 2 || options.length > maxOptions)) {
    throw new Error('选择题需要 2 至 8 个选项，文本题无需选项');
  }
  const labels = new Set<string>();
  return { question: line(item.question, fields.question.maxLength), type, options: options.map(raw => {
    const entry = record(raw, '选项');
    const label = line(entry.label, fields.options.items.properties.label.maxLength);
    if (labels.has(label) || Object.keys(entry).some(key => !Object.hasOwn(fields.options.items.properties, key))
      || entry.recommended !== undefined && typeof entry.recommended !== 'boolean') throw new Error('选项重复或格式无效');
    labels.add(label);
    const description = entry.description === undefined ? undefined : line(entry.description, fields.options.items.properties.description.maxLength);
    return { label, ...(description !== undefined && { description }), recommended: entry.recommended === true };
  }) };
}

export const askUser = tool('ask_user',
  '用用户的语言异步询问偏好或关键决策。每次调用是一组，相关问题统一提交，独立问题可分组调用。立即继续可执行的工作，未获回答时自行合理判断，不等待、不轮询、不重复询问。回答以 [USER ANSWERS] 消息整组送达，answer 为 null 表示该题已跳过，整组跳过不会收到消息。提问不能替代授权，不要索取密码。',
  { questions: { type: 'array', minItems: 1, maxItems: maxQuestions, items: {
    type: 'object', properties: fields, required: ['question', 'type'], additionalProperties: false,
  } } }, ['questions'], ({ questions }, context) => {
    if (!context.callId) throw new Error('只能在会话轮次中提问');
    if (!isList(questions) || !questions.length || questions.length > maxQuestions) throw new Error('每次可提 1 至 6 个问题');
    const question = { id: randomUUID(), questions: questions.map(parseQuestion) };
    return { canRetry: true, question, execute: () => ({
      ok: true, text: '已发出可选提问，请继续任务。用户可能不回答，无需等待或再次询问。',
      value: { requestId: question.id, status: 'sent' },
    }) };
  }, true);
