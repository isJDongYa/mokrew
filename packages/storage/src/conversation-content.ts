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
import { omitUndefined, optionalField } from '@mokrew/contracts/field-values';
import type { ConversationReference } from '@mokrew/contracts/references';
import { userPrompt } from '@mokrew/contracts/references';
import type { AssistantStep, Input, Session, ToolCall, ToolResult, Turn, UncertainEffect } from '@mokrew/contracts/schema';
import { parseJson, isToolResult } from '@mokrew/contracts/json-values';
import { assistantFields, inputFields, isConversationReference, sessionFields, toolCallFields, turnFields } from '@mokrew/contracts/action-results';
import { choice, either, isObject, list, optional, shape, text } from '@mokrew/contracts/response-checks';
import { storedRecord } from './record-checks.js';

type ContentRef = { contentId: string };
type StoredText = string | ContentRef;
type StoreText = (text: string) => ContentRef;
type LoadText = (text: StoredText) => string;
type SkillRef = Extract<ConversationReference, { kind: 'skill' }>;
type TextRef = Extract<ConversationReference, { kind: 'text' }>;
type OfficeRef = Extract<ConversationReference, { kind: 'document' }>;
type OtherRef = Exclude<ConversationReference, SkillRef | TextRef | OfficeRef>;
type StoredReference = OtherRef | (Omit<SkillRef, 'content'> & { content?: ContentRef })
  | (Omit<TextRef, 'excerpt'> & { excerpt?: ContentRef }) | (Omit<OfficeRef, 'excerpt'> & { excerpt?: ContentRef });
type StoredInput = Omit<Input, 'prompt' | 'references' | 'referenceText'> & {
  prompt?: string; references: StoredReference[]; referenceText?: { resourceId: string; text: ContentRef }[];
};
type StoredResult = Omit<ToolResult, 'text'> & { text: StoredText; jsonValue?: true };
type StoredPayload = { input: ToolCall['input']; result?: StoredResult; writtenContent?: ContentRef };
type StoredCall = Omit<ToolCall, 'input' | 'result'> & StoredPayload;
type StoredEffect = Omit<UncertainEffect, 'input' | 'result'> & StoredPayload;
type StoredStep = Omit<AssistantStep, 'tools'> & { tools: StoredCall[] } | { kind: 'supplement'; input: StoredInput };
type StoredTurn = Omit<Turn, 'input' | 'steps' | 'supplements' | 'cancelledSupplements'> & {
  input: StoredInput; steps: StoredStep[]; supplements: StoredInput[]; cancelledSupplements: StoredInput[];
};
type SessionRecord = Omit<Session, 'turns'>;
type StoredSession = Omit<SessionRecord, 'queue' | 'replacement' | 'queueHistory'> & {
  queueHistory?: (Omit<NonNullable<Session['queueHistory']>[number], 'input'> & { input: StoredInput })[];
  queue: StoredInput[]; replacement?: { targetTurnId: string; input: StoredInput };
};

const contentRef = shape<ContentRef>({ contentId: text });
const storedText = either(text, contentRef);
function isStoredReference(value: unknown): value is StoredReference {
  if (!isObject(value)) return false;
  if (value.kind === 'skill') return optional(contentRef)(value.content) && isConversationReference({ ...value, content: undefined });
  if (value.kind === 'text' || value.kind === 'document') {
    return optional(contentRef)(value.excerpt)
      && isConversationReference({ ...value, excerpt: undefined });
  }
  return isConversationReference(value);
}
function storedResult(value: unknown): value is StoredResult {
  return isObject(value) && storedText(value.text) && (value.jsonValue === undefined || value.jsonValue === true)
    && isToolResult({ ...value, text: '' });
}
const storedInput = shape<StoredInput>({
  ...inputFields, prompt: optional(text), references: list(isStoredReference),
  referenceText: optional(list(shape({ resourceId: text, text: contentRef }))),
});
const payload = { input: isObject, result: optional(storedResult), writtenContent: optional(contentRef) };
const storedCall = shape<StoredCall>({ ...toolCallFields, ...payload });
export const isStoredEffect = shape<StoredEffect>({ sessionId: text, turnId: text, callId: text, tool: text, ...payload });
export const isStoredTurn = storedRecord<StoredTurn>({
  ...turnFields, input: storedInput,
  supplements: list(storedInput), cancelledSupplements: list(storedInput),
  steps: list(either(shape({ ...assistantFields, tools: list(storedCall) }), shape({ kind: choice('supplement'), input: storedInput }))),
});
const sessionRecord = shape<StoredSession>({
  ...sessionFields, queue: list(storedInput), replacement: optional(shape({ targetTurnId: text, input: storedInput })),
  queueHistory: optional(list(shape({ action: choice('edit', 'remove', 'withdraw', 'clear'), at: text, input: storedInput }))),
});

export function isStoredSession(value: unknown): value is StoredSession {
  return sessionRecord(value) && value.queue.every(input =>
    input.directive !== 'goal' || input.requestId === value.goal?.pendingRequestId);
}

function packInput(input: Input, store: StoreText): StoredInput {
  const { prompt, referenceText, references, ...attributes } = input;
  return {
    ...attributes,
    ...(!(referenceText || references.some(ref=>ref.kind==='document' && ref.transientPdf) || prompt === userPrompt(input)) && { prompt }),
    ...optionalField('referenceText', referenceText?.map(item => ({ ...item, text: store(item.text) }))),
    references: references.map(reference => {
      if (reference.kind === 'skill') {
        const { content, ...rest } = reference;
        return content === undefined ? rest : { ...rest, content: store(content) };
      }
      if (reference.kind === 'text' || reference.kind === 'document') {
        const { excerpt, ...rest } = reference;
        return excerpt === undefined || (reference.kind === 'document' && reference.transientPdf)
          ? rest : { ...rest, excerpt: store(excerpt) };
      }
      return reference;
    }),
  };
}

function unpackInput(input: StoredInput, load: LoadText): Input {
  const { prompt, references, referenceText, ...attributes } = input;
  const parts = {
    ...attributes, ...optionalField('referenceText', referenceText?.map(item => ({ ...item, text: load(item.text) }))),
    references: references.map((reference): ConversationReference => {
      if (reference.kind === 'skill') {
        const { content, ...rest } = reference;
        return content === undefined ? rest : { ...rest, content: load(content) };
      }
      if (reference.kind === 'text' || reference.kind === 'document') {
        const { excerpt, ...rest } = reference;
        return excerpt === undefined ? rest : { ...rest, excerpt: load(excerpt) };
      }
      return reference;
    }),
  };
  return { ...parts, prompt: prompt ?? userPrompt(parts) };
}

function packPayload(name: string, { input, result }: Pick<ToolCall, 'input' | 'result'>, store: StoreText, protectedIds?:ReadonlySet<string>): StoredPayload {
  if (name.startsWith('document_') && (result?.transientPdf || typeof input.id==='string' && protectedIds?.has(input.id))) {
    return {input:{id:input.id},...optionalField('result', result && {ok:result.ok,transientPdf:true,text:'受保护 PDF 内容仅在当前会话可用，请重新授权后读取。'})};
  }
  let writtenContent: ContentRef | undefined;
  let savedInput = input;
  if (name === 'file_write' && typeof input.content === 'string') {
    const { content, ...argumentsWithoutContent } = input;
    writtenContent = store(content);
    savedInput = argumentsWithoutContent;
  }
  let savedResult: StoredResult | undefined = result;
  if (result && (result.page || /^(file|document|skill|prompt)_/u.test(name))) {
    const jsonValue = result.value !== undefined && JSON.stringify(result.value) === result.text;
    savedResult = { ...result, text: store(result.text), value: jsonValue ? undefined : result.value, ...optionalField('jsonValue', jsonValue || undefined) };
  }
  return omitUndefined({ input: savedInput, result: savedResult, writtenContent });
}

function unpackPayload({ writtenContent, input, result }: StoredPayload, load: LoadText): Pick<ToolCall, 'input' | 'result'> {
  let restored: ToolResult | undefined;
  if (result) {
    const { jsonValue, text: storedText, ...output } = result;
    const text = load(storedText);
    restored = { ...output, text, value: jsonValue ? parseJson(text) : output.value };
  }
  return { input: writtenContent ? { ...input, content: load(writtenContent) } : input, ...optionalField('result', restored) };
}

function unpackCall({ input, result, writtenContent, ...call }: StoredCall, load: LoadText): ToolCall {
  return { ...call, ...unpackPayload(omitUndefined({ input, result, writtenContent }), load) };
}

export function packEffect(effect: UncertainEffect, store: StoreText, protectedIds?:ReadonlySet<string>): StoredEffect {
  return { ...effect, ...packPayload(effect.tool, effect, store, protectedIds) };
}

export function unpackEffect({ input, result, writtenContent, ...effect }: StoredEffect, load: LoadText): UncertainEffect {
  return { ...effect, ...unpackPayload(omitUndefined({ input, result, writtenContent }), load) };
}

export function packTurn(turn: Turn, store: StoreText, protectedIds?:ReadonlySet<string>): StoredTurn {
  return { ...turn, input: packInput(turn.input, store), supplements: turn.supplements.map(input => packInput(input, store)),
    cancelledSupplements: turn.cancelledSupplements.map(input => packInput(input, store)),
    steps: turn.steps.map(step => step.kind === 'supplement' ? { ...step, input: packInput(step.input, store) }
      : { ...step, tools: step.tools.map(call => ({ ...call, ...packPayload(call.name, call, store, protectedIds) })) }) };
}

export function unpackTurn(turn: StoredTurn, load: LoadText): Turn {
  return { ...turn, input: unpackInput(turn.input, load), supplements: turn.supplements.map(input => unpackInput(input, load)),
    cancelledSupplements: turn.cancelledSupplements.map(input => unpackInput(input, load)),
    steps: turn.steps.map(step => step.kind === 'supplement' ? { ...step, input: unpackInput(step.input, load) }
      : { ...step, tools: step.tools.map(call => unpackCall(call, load)) }) };
}

export function packSession(session: SessionRecord, store: StoreText): StoredSession {
  const { replacement, queue, queueHistory, ...rest } = session;
  return { ...rest, ...optionalField('queueHistory', queueHistory?.map(entry => ({ ...entry, input: packInput(entry.input, store) }))),
    queue: queue.map(input => packInput(input, store)),
    ...(replacement && { replacement: { ...replacement, input: packInput(replacement.input, store) } }) };
}

export function unpackSession(session: StoredSession, load: LoadText): SessionRecord {
  const { replacement, queue, queueHistory, ...rest } = session;
  return { ...rest, ...optionalField('queueHistory', queueHistory?.map(entry => ({ ...entry, input: unpackInput(entry.input, load) }))),
    queue: queue.map(input => unpackInput(input, load)),
    ...(replacement && { replacement: { ...replacement, input: unpackInput(replacement.input, load) } }) };
}
