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
import { array, obj, str } from './json-values.js';
import type { Obj } from './json-values.js';

export function reasoningParts(value: unknown, type: string): string[] {
  return array(value).map(part => {
    const entry = obj(part);
    return entry.type === type ? str(entry.text) ?? '' : '';
  });
}

export function joinReasoning(sections: string[]): string {
  return sections.filter(section => section.trim()).join('\n\n');
}

export function reasoningFromContinuation(continuation?: Obj): string | undefined {
  if (!continuation) return undefined;
  const chat = str(continuation.chatReasoning);
  if (chat?.trim()) return chat;
  const responses = joinReasoning(array(continuation.responsesItems).map(item => {
    const entry = obj(item);
    return entry.type === 'reasoning'
      ? joinReasoning(reasoningParts(entry.summary, 'summary_text')) || joinReasoning(reasoningParts(entry.content, 'reasoning_text'))
      : '';
  }));
  if (responses) return responses;
  const anthropic = joinReasoning(array(continuation.anthropicBlocks).map(item => {
    const block = obj(item);
    return block.type === 'thinking' ? str(block.thinking) ?? '' : '';
  }));
  if (anthropic) return anthropic;
  const gemini = array(continuation.geminiParts).map(item => {
    const part = obj(item);
    return part.thought === true ? str(part.text) ?? '' : '';
  }).join('');
  return gemini.trim() ? gemini : undefined;
}
