import type { ConversationReference } from '@mokrew/contracts/references';
import { userPrompt } from '@mokrew/contracts/references';
import type { AssistantStep, Input, Session, ToolCall, ToolResult, Turn, UncertainEffect } from '@mokrew/contracts/schema';
import { obj, parseJson, isToolResult } from '@mokrew/contracts/json-values';
import { assistantFields, inputFields, isConversationReference, sessionFields, toolCallFields, turnFields } from '@mokrew/contracts/action-results';
import { choice, either, isObject, list, optional, shape, text } from '@mokrew/contracts/response-checks';
import { conversationEvidenceVersion } from '@mokrew/contracts/diagnostics';

type ContentRef = { contentId: string };
type StoredText = string | ContentRef;
type StoreText = (text: string) => ContentRef;
type LoadText = (text: StoredText) => string;
type SkillRef = Extract<ConversationReference, { kind: 'skill' }>;
type TextRef = Extract<ConversationReference, { kind: 'text' }>;
type OfficeRef = Extract<ConversationReference, { kind: 'document' }>;
type OtherRef = Exclude<ConversationReference, SkillRef | TextRef | OfficeRef>;
type StoredReference = OtherRef | (Omit<SkillRef, 'content'> & { content?: StoredText })
  | (Omit<TextRef, 'excerpt'> & { excerpt: StoredText }) | (Omit<OfficeRef, 'excerpt'> & { excerpt?: StoredText });
type StoredInput = Omit<Input, 'prompt' | 'references' | 'referenceText'> & {
  prompt?: string; references: StoredReference[]; referenceText?: { resourceId: string; text: StoredText }[];
};
type StoredResult = Omit<ToolResult, 'text'> & { text: StoredText; jsonValue?: true };
type StoredPayload = { input: ToolCall['input']; result?: StoredResult; writtenContent?: ContentRef };
type StoredCall = Omit<ToolCall, 'input' | 'result'> & StoredPayload;
type StoredEffect = Omit<UncertainEffect, 'input' | 'result'> & StoredPayload;
type StoredStep = Omit<AssistantStep, 'tools'> & { tools: StoredCall[] } | { kind: 'supplement'; input: StoredInput };
type StoredTurn = Omit<Turn, 'input' | 'steps' | 'supplements' | 'cancelledSupplements'> & {
  input: StoredInput; steps: StoredStep[]; supplements?: StoredInput[]; cancelledSupplements?: StoredInput[];
  error?: string;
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
  if (value.kind === 'skill') return optional(storedText)(value.content) && isConversationReference({ ...value, content: undefined });
  if (value.kind === 'text' || value.kind === 'document') {
    return (value.kind === 'text' ? storedText(value.excerpt) : optional(storedText)(value.excerpt))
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
  referenceText: optional(list(shape({ resourceId: text, text: storedText }))),
});
const payload = { input: isObject, result: optional(storedResult), writtenContent: optional(contentRef) };
const storedCall = shape<StoredCall>({ ...toolCallFields, ...payload });
export const isStoredEffect = shape<StoredEffect>({ sessionId: text, turnId: text, callId: text, tool: text, ...payload });
export const isStoredTurn = shape<StoredTurn>({
  ...turnFields, input: storedInput, error: optional(text),
  supplements: optional(list(storedInput)), cancelledSupplements: optional(list(storedInput)),
  steps: list(either(shape({ ...assistantFields, tools: list(storedCall) }), shape({ kind: choice('supplement'), input: storedInput }))),
});
export const isStoredSession = shape<StoredSession>({
  ...sessionFields, queue: list(storedInput), replacement: optional(shape({ targetTurnId: text, input: storedInput })),
  queueHistory: optional(list(shape({ action: choice('edit', 'remove', 'withdraw', 'clear'), at: text, input: storedInput }))),
});

function packInput(input: Input, store: StoreText): StoredInput {
  const { prompt, referenceText, references, ...attributes } = input;
  return {
    ...attributes,
    prompt: referenceText || references.some(ref=>ref.kind==='document' && ref.transientPdf) || prompt === userPrompt(input) ? undefined : prompt,
    referenceText: referenceText?.map(item => ({ ...item, text: store(item.text) })),
    references: references.map(reference => {
      if (reference.kind === 'skill' && reference.content !== undefined) return { ...reference, content: store(reference.content) };
      if (reference.kind==='document' && reference.transientPdf) return {...reference,excerpt:undefined};
      if (reference.kind === 'text' || reference.kind === 'document' && reference.excerpt !== undefined) {
        return { ...reference, excerpt: store(reference.excerpt!) };
      }
      return reference;
    }),
  };
}

function unpackInput(input: StoredInput, load: LoadText): Input {
  const { prompt, references, referenceText, ...attributes } = input;
  const parts = {
    ...attributes, referenceText: referenceText?.map(item => ({ ...item, text: load(item.text) })),
    references: references.map((reference): ConversationReference => {
      if (reference.kind === 'skill') return { ...reference, content: reference.content === undefined ? undefined : load(reference.content) };
      if (reference.kind === 'text') return { ...reference, excerpt: load(reference.excerpt) };
      if (reference.kind === 'document') return { ...reference, excerpt: reference.excerpt === undefined ? undefined : load(reference.excerpt) };
      return reference;
    }),
  };
  return { ...parts, prompt: prompt ?? userPrompt(parts) };
}

function packPayload(name: string, { input, result }: Pick<ToolCall, 'input' | 'result'>, store: StoreText, protectedIds?:ReadonlySet<string>): StoredPayload {
  if (name.startsWith('document_') && (result?.transientPdf || typeof input.id==='string' && protectedIds?.has(input.id))) {
    return {input:{id:input.id},result:result && {ok:result.ok,transientPdf:true,text:'受保护 PDF 内容仅在当前会话可用，请重新授权后读取。'}};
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
    savedResult = { ...result, text: store(result.text), value: jsonValue ? undefined : result.value, jsonValue: jsonValue || undefined };
  }
  return { input: savedInput, result: savedResult, writtenContent };
}

function unpackPayload({ writtenContent, input, result }: StoredPayload, load: LoadText): Pick<ToolCall, 'input' | 'result'> {
  let restored: ToolResult | undefined;
  if (result) {
    const { jsonValue, text: storedText, ...output } = result;
    const text = load(storedText);
    restored = { ...output, text, value: jsonValue ? parseJson(text) : output.value };
  }
  return { input: writtenContent ? { ...input, content: load(writtenContent) } : input, result: restored };
}

function unpackCall({ input, result, writtenContent, ...call }: StoredCall, load: LoadText): ToolCall {
  return { ...call, ...unpackPayload({ input, result, writtenContent }, load) };
}

export function packEffect(effect: UncertainEffect, store: StoreText, protectedIds?:ReadonlySet<string>): StoredEffect {
  return { ...effect, ...packPayload(effect.tool, effect, store, protectedIds) };
}

export function unpackEffect({ input, result, writtenContent, ...effect }: StoredEffect, load: LoadText): UncertainEffect {
  return { ...effect, ...unpackPayload({ input, result, writtenContent }, load) };
}

export function packTurn(turn: Turn, store: StoreText, protectedIds?:ReadonlySet<string>): StoredTurn {
  return { ...turn, input: packInput(turn.input, store), supplements: (turn.supplements ?? []).map(input => packInput(input, store)),
    cancelledSupplements: (turn.cancelledSupplements ?? []).map(input => packInput(input, store)),
    steps: turn.steps.map(step => step.kind === 'supplement' ? { ...step, input: packInput(step.input, store) }
      : { ...step, tools: step.tools.map(call => ({ ...call, ...packPayload(call.name, call, store, protectedIds) })) }) };
}

export function unpackTurn(turn: StoredTurn, load: LoadText): Turn {
  const { error: _legacyNotice, ...content } = turn;
  return { ...content, input: unpackInput(turn.input, load), supplements: (turn.supplements ?? []).map(input => unpackInput(input, load)),
    cancelledSupplements: (turn.cancelledSupplements ?? []).map(input => unpackInput(input, load)),
    steps: turn.steps.map(step => step.kind === 'supplement' ? { ...step, input: unpackInput(step.input, load) }
      : { ...step, tools: step.tools.map(call => unpackCall(call, load)) }) };
}

export function packSession(session: SessionRecord, store: StoreText): StoredSession {
  const { replacement, queue } = session;
  return { ...session, queueHistory: session.queueHistory?.map(entry => ({ ...entry, input: packInput(entry.input, store) })),
    queue: queue.map(input => packInput(input, store)),
    replacement: replacement && { ...replacement, input: packInput(replacement.input, store) } };
}

export function unpackSession(session: StoredSession, load: LoadText): SessionRecord {
  const { replacement, queue } = session;
  return { ...session, queueHistory: session.queueHistory?.map(entry => ({ ...entry, input: unpackInput(entry.input, load) })),
    summaries: session.summaries?.filter(item => item.evidenceVersion === conversationEvidenceVersion),
    queue: queue.map(input => unpackInput(input, load)),
    replacement: replacement && { ...replacement, input: unpackInput(replacement.input, load) } };
}

export const collaborationReadTools = new Set(['session_read_turns', 'subtask_read_turns', 'session_wait', 'subtask_wait']);

export function removeCopiedDiagnostics(result: ToolResult): ToolResult {
  if (!result.ok) return result;
  let body = obj(result.value);
  if (result.value === undefined) {
    try { body = obj(parseJson(result.text)) } catch { return result }
  }
  let changed = Object.hasOwn(body, 'error');
  const { error: _notice, ...value } = body;
  if (Array.isArray(value.turns)) value.turns = value.turns.map(turn => {
    if (!Object.hasOwn(obj(turn), 'error')) return turn;
    const { error: _notice, ...content } = obj(turn);
    changed = true;
    return content;
  });
  return changed ? { ...result, value, text: JSON.stringify(value) } : result;
}
