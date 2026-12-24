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
import { decodeJson, obj } from '@mokrew/contracts/json-values';
import { itemAt, isList } from '@mokrew/contracts/field-values';
import type { Input, ToolCall } from '@mokrew/contracts/schema';
import type { HistoryBlock } from './history-compression.js';

// Count only the extra bytes inside a JSON string on the conversation wire.
export function digestBytes(text: string): number {
  return Buffer.byteLength(JSON.stringify(text)) - 2;
}

export function excerpt(text: string, bytes: number): string {
  if (bytes < 3) return '';
  if (text.length <= bytes && digestBytes(text) <= bytes) return text;
  let end = 0, remaining = bytes - 3;
  for (const character of text) {
    remaining -= digestBytes(character);
    if (remaining < 0) break;
    end += character.length;
  }
  const prefix = text.slice(0, end);
  const boundary = Math.max(prefix.lastIndexOf('\n'), prefix.lastIndexOf('。'), prefix.lastIndexOf('. '));
  return (boundary >= end * .65 ? prefix.slice(0, boundary + 1) : prefix).trimEnd() + '…';
}

// Keep the closing conclusion as well as the initial points when a second
// model pass still cannot fit the draft. Only break at complete code points.
export function condenseDraft(text: string, bytes: number): string {
  if (digestBytes(text) <= bytes || bytes < 96) return excerpt(text, bytes);
  const tailBudget = Math.floor(bytes / 3);
  const characters = Array.from(text.slice(-tailBudget));
  let start = characters.length, size = 0;
  while (start > 0) {
    const cost = digestBytes(itemAt(characters, start - 1));
    if (size + cost > tailBudget) break;
    size += cost;
    start--;
  }
  const tail = characters.slice(start).join('');
  const boundary = tail.search(/[\n。！？]|\.\s/u);
  const closing = boundary >= 0 && boundary < tail.length * .6 ? tail.slice(boundary + 1).trimStart() : tail;
  return excerpt(text, bytes - digestBytes(closing) - 2) + '\n' + closing;
}

function useful(text: unknown): string {
  if (typeof text !== 'string') return '';
  const clean = text.trim();
  if (!/[\p{L}\p{N}]/u.test(clean)) return '';
  if (/^(?:invalid (?:output|json)|not (?:valid )?json|error\b|failed\b|unavailable\b|undefined\b|null\b|<[!?/a-z]|(?:tool_calls?|function_call)\b)/iu.test(clean) ||
    /^(?:sorry\b|i (?:cannot|can't|am unable)\b|抱歉|对不起|无法(?:提供|总结|生成|完成)|出错|错误[：:])/iu.test(clean)) return '';
  return clean;
}

// Walk only the expected top-level fields. Never complete a cut-off string or
// recover a "summary" nested in an error object, a tool call or quoted prose.
function partialFields(json: string): string[] {
  const lines: string[] = [];
  let offset = 0;
  const take = (pattern: RegExp) => {
    pattern.lastIndex = offset;
    const match = pattern.exec(json);
    if (match) offset = pattern.lastIndex;
    return match;
  };
  const read = () => {
    const match = take(/\s*("(?:[^"\\\x00-\x1f]|\\(?:["\\/bfnrt]|u[\da-fA-F]{4}))*")/y);
    return match?.[1] ? decodeJson(match[1], useful) : null;
  };
  if (!take(/^\s*\{/y)) return [];
  do {
    const key = take(/\s*"(summary|points)"\s*:/y);
    if (!key) return /^\s*"(?:calls|tool|function|error|refusal)/u.test(json.slice(offset)) ? [] : lines;
    if (key[1] === 'summary') {
      const value = read();
      if (!value) break;
      lines.push(value);
    } else {
      if (!take(/\s*\[/y)) break;
      while (!take(/\s*\]/y)) {
        const value = read();
        if (!value) return lines;
        lines.push('- ' + value);
        if (!take(/\s*,/y)) {
          if (!take(/\s*\]/y)) return lines;
          break;
        }
      }
    }
  } while (take(/\s*,/y));
  return lines;
}

export function decodeSummary(text: string, truncated = false): string {
  const body = text.trim().replace(/^\x60{3}(?:json|text)?\s*\n?/iu, '').replace(/\s*\x60{3}$/u, '').trim();
  if (!body.startsWith('{')) {
    if (truncated || /^[\["\x60]/u.test(body) || /"(?:tool_calls?|function_call)"\s*:/u.test(body)) return '';
    if (!/\p{Script=Han}{3}|\p{L}[.,:!?]?\s+\p{L}/u.test(body)) return '';
    return useful(body);
  }
  let value: Record<string,unknown>;
  try { value = decodeJson(body, obj) }
  catch { return partialFields(body).join('\n') }
  if (value.error || value.tool_calls || value.function_call || (isList(value.calls) || typeof value.calls==='string' ? value.calls.length : obj(value.calls).length) || value.refusal) return '';
  const points: string[] = isList(value.points) ? value.points.map(useful).filter(Boolean) : [];
  return [[...new Set(points)].map(point => '- ' + point).join('\n'), useful(value.summary)].filter(Boolean).join('\n\n');
}

export function evidencePrompt(input: Input): string {
  return input.references.some(ref => ref.kind === 'document' && ref.transientPdf) ? input.text : input.prompt;
}

function toolOutcome(call: ToolCall): string {
  const { id, name, input, result, state } = call;
  const status = result?.ok ? 'ok' : result?.failure ?? (result ? 'failed' : state);
  const label = name + ' ' + id + ' ' + status;
  if (result?.transientPdf) return label;
  const path = [input.path, input.file, input.id].find(value => typeof value === 'string');
  const refs = [...new Set([result?.detailResource, ...(result?.resources ?? []),
    ...(result?.outputFiles?.map(file => file.resource) ?? [])].filter(Boolean))];
  return [label, path, ...refs.slice(0, 3), result?.text && excerpt(result.text, 240)].filter(Boolean).join(' ');
}

// Select excerpts by priority, then restore their original order. Only derived
// text is shortened. The session and the recovery IDs stay intact.
export function localDigest(blocks: HistoryBlock[], bytes: number): string {
  const candidates: { priority: number; order: number; anchor: string; text: string }[] = [];
  const seen = new Set<string>();
  const latest = new Set<string>();
  for (let i = blocks.length - 1; i >= 0; i--) {
    const { turn, position } = itemAt(blocks, i);
    const step = turn.steps[position - 1];
    const add = (priority: number, role: string, text: string) => {
      const content = text.trim();
      if (!content || seen.has(role + content)) return;
      seen.add(role + content);
      // Reserve a place for the latest request, outcome and tool state before
      // filling the rest with earlier constraints, decisions and supporting detail.
      const rank = latest.has(role) ? priority + 3 : priority;
      latest.add(role);
      candidates.push({ priority: rank, order: i, anchor: '[' + turn.id + '#' + position + ' ' + role + '] ', text: content });
    };
    if (!step || step.kind === 'supplement') {
      const input = step ? step.input : turn.input;
      add(0, 'user', input.text || evidencePrompt(input));
    } else {
      add(1, 'assistant', step.text);
      for (const tool of step.tools) add(2, 'tool', toolOutcome(tool));
    }
  }
  const selected: { order: number; line: string }[] = [];
  const perLine = Math.min(1536, Math.max(128, Math.floor(bytes / Math.min(8, candidates.length || 1))));
  for (const { order, anchor, text } of candidates.sort((a, b) => a.priority - b.priority)) {
    const available = Math.min(perLine, bytes - digestBytes(anchor) - (selected.length ? 2 : 0));
    if (available < 12) continue;
    const line = anchor + excerpt(text, available);
    bytes -= digestBytes(line) + (selected.length ? 2 : 0);
    selected.push({ order, line });
  }
  return selected.sort((a, b) => a.order - b.order).map(item => item.line).join('\n');
}
