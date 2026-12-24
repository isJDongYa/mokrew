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
import { omitUndefined, isList } from '@mokrew/contracts/field-values';
import { dedicatedMedia, MediaOutputCollector } from './media-output.js';
import { jsonFrames } from '@mokrew/contracts/streams';
import { randomUUID } from 'node:crypto';
import { DiagnosticError, diagnosticMessage } from '@mokrew/contracts/diagnostics';
import { ModelLimitError, type ModelBudgetRequest, type ModelRequestBudget, type ProviderEndpoint } from '@mokrew/contracts/model-providers';
import type { ContextOptions, Model, ModelCall, ModelMessage, ModelReply, Thinking, ToolResult, Usage } from '@mokrew/contracts/schema';
import { joinReasoning, reasoningFromContinuation, reasoningParts } from '@mokrew/contracts/model-reasoning';
import { modelRequestPath } from './catalog.js';
import { apiUrl, endpoint, headersFor, isContextLimitError, providerErrorMessage, requestFailure, serviceOf } from './providers.js';
import { decodeJson, array, integer, obj, str } from '@mokrew/contracts/json-values';
import type { Obj } from '@mokrew/contracts/json-values';

function at(record: Obj, path: string, value: unknown): void {
  const keys = path.split('.');
  const last = keys.pop();
  if (last === undefined) throw new Error("模型设置字段路径为空");
  let target = record;
  for (const key of keys) {
    const next = obj(target[key]);
    target[key] = next;
    target = next;
  }
  target[last] = value;
}

function applyThinking(body: Obj, provider: ProviderEndpoint, model: Model, thinking?: Thinking): number {
  if (!thinking) return 0;
  const { level, mode, budget } = thinking;
  let fixedBudget = budget ?? 0;
  const fields = model.thinking.fields ?? {};
  if (level !== undefined && fields.level) at(body, fields.level, level);
  if (mode !== undefined && fields.mode) {
    const value = fields.mode === 'thinking.type'
      ? { on: 'enabled', off: 'disabled', auto: 'auto' }[mode]
      : fields.mode === 'reasoning_effort'
        ? (mode === 'off' ? 'none' : 'high')
        : mode === 'auto' ? 'auto' : mode === 'on';
    at(body, fields.mode, value);
  }
  if (budget !== undefined && fields.budget) at(body, fields.budget, budget);
  switch (provider.protocol) {
    case 'openai-chat':
      if (level !== undefined && !fields.level) body.reasoning_effort = level;
      if (mode !== undefined && !fields.mode) body.thinking = { type: { on: 'enabled', off: 'disabled', auto: 'auto' }[mode] };
      if (budget !== undefined && !fields.budget) body.thinking_budget = budget;
      break;
    case 'openai-responses':
      if (level !== undefined && !fields.level) at(body, 'reasoning.effort', level);
      if (mode !== undefined && !fields.mode) at(body, 'reasoning.enabled', mode !== 'off');
      if (budget !== undefined && !fields.budget) at(body, 'reasoning.max_tokens', budget);
      break;
    case 'anthropic-messages':
      if (level !== undefined && !fields.level) at(body, 'output_config.effort', level);
      if ((!fields.mode && mode !== undefined) || (!fields.budget && budget !== undefined)) {
        const type = mode === 'off' ? 'disabled' : mode === 'auto' ? 'adaptive' : 'enabled';
        fixedBudget = type === 'enabled' ? budget ?? model.thinking.budget?.min ?? 1024 : 0;
        body.thinking = type === 'enabled' ? { type, budget_tokens: fixedBudget } : { type };
      }
      break;
    case 'gemini-generate':
      if (level !== undefined && !fields.level) at(body, 'generationConfig.thinkingConfig.thinkingLevel', level.toUpperCase());
      if (budget !== undefined && !fields.budget) at(body, 'generationConfig.thinkingConfig.thinkingBudget', budget);
      else if (mode !== undefined && !fields.mode) {
        at(body, 'generationConfig.thinkingConfig.thinkingBudget', mode === 'off' ? 0 : -1);
      }
      break;
  }
  return mode === 'off' || level === 'none' ? 0 : fixedBudget;
}

export function requestBudget(provider: ProviderEndpoint, model: Model, thinking?: Thinking,
  request?: ModelBudgetRequest): ModelRequestBudget {
  const level = thinking?.mode === 'off' ? 'none' : thinking?.level ?? model.thinking.defaultLevel;
  const limits = model.thinking.limitsByLevel?.[level ?? 'default'] ?? model.thinking.limitsByLevel?.default;
  const inputLimit = Math.min(limits?.inputLimit ?? Infinity, model.inputLimit ?? Infinity);
  const modelWindow = model.contextWindow ?? (inputLimit === Infinity ? 32_768 : Infinity);
  const contextWindow = Math.min(modelWindow, request?.windowLimit ?? Infinity);
  const capacity = Math.min(inputLimit, contextWindow);
  const safety = Math.min(16_000, Math.ceil(capacity * .03));

  // Some compatible APIs cap the visible answer and thinking independently.
  const thinkingOutsideOutput = provider.protocol === 'openai-chat' && model.thinking.budgetOutsideOutput;
  const thinkingReserve = thinkingOutsideOutput && level !== 'none' ? thinking?.budget ?? model.thinking.budget?.max ?? 0 : 0;
  const window = contextWindow - thinkingReserve;
  const fixedThinking = thinkingOutsideOutput ? 0 : applyThinking({}, provider, model, thinking);
  const minimum = provider.protocol === 'openai-responses' && serviceOf(apiUrl(provider.url)) === 'openai' ? 16 : 1;
  // OpenCode and Claude Code use 32,000 for unknown models. Leave room for input in small shared windows.
  const fallback = Math.min(32_000, Math.floor(window / 4));
  const preferred = model.thinking.outputTokensByLevel?.[level ?? 'default'] ?? model.defaultOutputTokens;
  // A cap can make the provider's default output consume the entire window.
  const documented = contextWindow < modelWindow && preferred !== undefined && preferred >= window - safety ? fallback : preferred;
  const automatic = documented ?? fallback;
  let target = request?.outputTokens ?? Math.max(automatic, fixedThinking > 0 ? fixedThinking + 1024 : minimum);
  if (request?.summaryTokens !== undefined) {
    const visibleAndFixed = request.summaryTokens + fixedThinking;
    const adaptive = fixedThinking === 0 && level !== 'none';
    if (request.adaptiveThinkingTokens === undefined) {
      target = Math.max(visibleAndFixed, adaptive && model.thinking.reasoning ? documented ?? 0 : 0);
    } else {
      const usesReasoning = model.thinking.reasoning ?? Boolean(thinking?.level || thinking?.mode);
      const thinkingEnabled = level !== 'none' || thinking?.mode === 'on' || thinking?.mode === 'auto';
      const sharesOutput = fixedThinking === 0 && thinkingEnabled && usesReasoning && !thinkingOutsideOutput && thinking?.budget !== 0;
      target = visibleAndFixed + (sharesOutput ? request.adaptiveThinkingTokens : 0);
    }
  }
  if (!Number.isSafeInteger(target) || target < 1) throw new Error('模型请求输出预算需要是正整数');

  const maxOutput = Math.min(limits?.outputLimit ?? Infinity, model.outputLimit ?? Infinity, window - safety - 1);
  if (maxOutput < minimum) throw new DiagnosticError('model-configuration', '模型上下文预算无效');
  const reserved = Math.min(Math.max(minimum, target), maxOutput);
  if (reserved <= fixedThinking) {
    throw new DiagnosticError('model-configuration', `模型输出预算无法容纳思考额度 ${fixedThinking} token 和正文`);
  }
  const inputTokens = request?.inputTokens ?? 1;
  const maxInput = Math.min(inputLimit, window - Math.max(minimum, fixedThinking + 1)) - safety;
  if (inputTokens > maxInput) {
    throw new DiagnosticError('context-budget', `上下文估算 ${inputTokens} token，超出模型输入预算 ${maxInput} token`);
  }
  const outputBudget = Math.min(reserved, window - safety - inputTokens);
  return { inputBudget: Math.min(inputLimit, window - outputBudget) - safety, outputBudget };
}

function toolText(result: ToolResult): string {
  const { ok, text, failure, summary, resources, value, page, detailResource, outputFiles } = result;
  return JSON.stringify({ ok, text, failure, summary, resources, value, page, detailResource, outputFiles });
}
function chatMessage(message: ModelMessage): Obj {
  if (message.role === 'tool') return { role: 'tool', tool_call_id: message.callId, content: toolText(message.result) };
  if (message.role === 'assistant') {
    return {
      role: 'assistant', content: message.text || (message.calls?.length ? null : ''),
      tool_calls: message.calls?.length ? message.calls.map(call => ({
        id: call.id, type: 'function', function: { name: call.name, arguments: JSON.stringify(call.input) },
      })) : undefined,
      reasoning_content: message.continuation?.chatReasoning,
    };
  }
  if (!message.images?.length && !message.media?.length) return { role: message.role, content: message.text };
  return {
    role: message.role, content: [
      { type: 'text', text: message.text },
      ...(message.media ?? []).map(part => part.type === 'audio'
        ? { type: 'input_audio', input_audio: { data: part.data, format: part.mime === 'audio/mpeg' ? 'mp3' : 'wav' } }
        : { type: 'video_url', video_url: { url: 'data:' + part.mime + ';base64,' + part.data } }),
      ...(message.images ?? []).map(image => ({ type: 'image_url', image_url: { url: 'data:' + image.mime + ';base64,' + image.data } })),
    ],
  };
}
function responsesItems(message: ModelMessage): Obj[] {
  if (message.role === 'tool') return [{ type: 'function_call_output', call_id: message.callId, output: toolText(message.result) }];
  if (message.role === 'assistant') {
    const preserved = array(message.continuation?.responsesItems);
    if (preserved.length) return preserved.map(obj);
    return [
      ...(message.text ? [{ role: message.role, content: message.text }] : []),
      ...(message.calls ?? []).map(call => ({
        type: 'function_call', call_id: call.id, name: call.name, arguments: JSON.stringify(call.input),
      })),
    ];
  }
  if (!message.images?.length) return [{ role: message.role, content: message.text }];
  return [{ role: message.role, content: [
    { type: 'input_text', text: message.text },
    ...message.images.map(image => ({ type: 'input_image', image_url: 'data:' + image.mime + ';base64,' + image.data })),
  ] }];
}

function appendContent(rows: { role: string; content: Obj[] }[], role: string, content: Obj[]): void {
  const last = rows.at(-1);
  if (last?.role === role) last.content.push(...content);
  else rows.push({ role, content });
}
function anthropicMessages(messages: ModelMessage[]): Obj[] {
  const rows: { role: string; content: Obj[] }[] = [];
  for (const message of messages) {
    if (message.role === 'tool') {
      appendContent(rows, 'user', [{ type: 'tool_result', tool_use_id: message.callId, content: toolText(message.result), is_error: !message.result.ok }]);
    } else if (message.role === 'assistant') {
      const blocks = array(message.continuation?.anthropicBlocks).map(obj);
      appendContent(rows, 'assistant', blocks.length ? blocks : [
        ...(message.text ? [{ type: 'text', text: message.text }] : []),
        ...(message.calls ?? []).map(call => ({ type: 'tool_use', id: call.id, name: call.name, input: call.input })),
      ]);
    } else {
      appendContent(rows, 'user', [
        { type: 'text', text: message.text },
        ...(message.images ?? []).map(image => ({ type: 'image', source: { type: 'base64', media_type: image.mime, data: image.data } })),
      ]);
    }
  }
  return rows;
}

function geminiContents(messages: ModelMessage[]): Obj[] {
  const rows: { role: string; content: Obj[] }[] = [];
  const callIds = new Map<string, string | undefined>();
  for (const message of messages) {
    if (message.role === 'tool') {
      appendContent(rows, 'user', [{
        functionResponse: { id: callIds.get(message.callId), name: message.name, response: { result: message.result } },
      }]);
    } else if (message.role === 'assistant') {
      const preserved = array(message.continuation?.geminiParts).map(obj);
      const modelCalls = preserved.filter(part => part.functionCall).map(part => obj(part.functionCall));
      (message.calls ?? []).forEach((call, i) => callIds.set(call.id, str(modelCalls[i]?.id)));
      appendContent(rows, 'model', preserved.length ? preserved : [
        ...(message.text ? [{ text: message.text }] : []),
        ...(message.calls ?? []).map(call => ({ functionCall: { name: call.name, args: call.input } })),
      ]);
    } else {
      appendContent(rows, 'user', [
        { text: message.text },
        ...(message.media ?? []).map(part => ({ inlineData: { mimeType: part.mime, data: part.data } })),
        ...(message.images ?? []).map(image => ({ inlineData: { mimeType: image.mime, data: image.data } })),
      ]);
    }
  }
  return rows.map(({ role, content }) => ({ role, parts: content }));
}

export function requestFor(provider: ProviderEndpoint, model: Model, options: ContextOptions): { url: URL; body: Obj } {
  const max = options.budget;
  const { system, messages, tools } = options;
  const generation = options.generate;
  const caps = model.media;
  for (const message of messages) {
    if (message.role !== 'user' && message.role !== 'system') continue;
    for (const input of message.media ?? []) {
      if (!['openai-chat', 'gemini-generate'].includes(provider.protocol) || !(input.type === 'audio' ? caps?.audioInput : caps?.videoInput)) {
        throw new Error('当前协议或模型不支持所选原生媒体');
      }
    }
  }
  let body: Obj;
  switch (provider.protocol) {
    case 'openai-chat':
      body = { model: model.id, stream: true,
        messages: [{ role: 'system', content: system }, ...messages.map(chatMessage)],
        tools: tools.length ? tools.map(tool => ({ type: 'function', function: tool })) : undefined };
      break;
    case 'openai-responses':
      body = { model: model.id, stream: true, store: false, include: ['reasoning.encrypted_content'],
        instructions: system, max_output_tokens: max, input: messages.flatMap(responsesItems),
        tools: tools.length ? tools.map(tool => ({ type: 'function', ...tool })) : undefined };
      break;
    case 'anthropic-messages':
      body = { model: model.id, stream: true, max_tokens: max ?? requestBudget(provider, model, options.select.thinking).outputBudget, system,
        messages: anthropicMessages(messages), tools: tools.length ? tools.map(tool => ({
          name: tool.name, description: tool.description, input_schema: tool.parameters,
        })) : undefined };
      break;
    case 'gemini-generate':
      body = { systemInstruction: { parts: [{ text: system }] }, contents: geminiContents(messages),
        generationConfig: max ? { maxOutputTokens: max } : undefined,
        tools: tools.length ? [{ functionDeclarations: tools.map(tool => ({
          name: tool.name, description: tool.description, parametersJsonSchema: tool.parameters,
        })) }] : undefined };
      break;
  }
  if (provider.protocol === 'openai-responses' && (generation?.type === 'image' ||
    (options.allowImageTool !== false && options.onMedia && caps?.imageOutput && caps.imageApi !== 'images'))) {
    body.tools = [...array(body.tools), { type: 'image_generation', partial_images: 2, size: generation?.size }];
    if (generation) body.tool_choice = { type: 'image_generation' };
  } else if (generation && provider.protocol === 'gemini-generate') {
    const voice = generation.voice || caps?.voice;
    at(body, 'generationConfig.responseModalities', generation.type === 'image' ? ['TEXT', 'IMAGE'] : ['AUDIO']);
    if (generation.type === 'audio' && voice) at(body, 'generationConfig.speechConfig.voiceConfig.prebuiltVoiceConfig.voiceName', voice);
    if (!system) delete body.systemInstruction;
  } else if (generation && provider.protocol === 'openai-chat') {
    body.modalities = ['text', generation.type];
    if (generation.type === 'audio') body.audio = { voice: generation.voice || caps?.voice || 'alloy', format: 'pcm16' };
  } else if (generation) throw new Error('该协议不支持所选生成方式');
  if (!generation) applyThinking(body, provider, model, options.select.thinking);
  const url = endpoint(provider, modelRequestPath(provider.protocol, model.id));
  const service = serviceOf(url);
  if (provider.protocol === 'openai-chat') {
    const field = model.chatOutputLimitField
      ?? (['openai', 'azure', 'compatible', 'kimi', 'groq', 'cerebras'].includes(service) ? 'max_completion_tokens' : 'max_tokens');
    if (max !== undefined) body[field] = max;
    if (service === 'openai' || service === 'deepseek') body.stream_options = { include_usage: true };
  }
  const thinking = options.select.thinking;
  if (options.onReasoning && thinking?.mode !== 'off' && thinking?.level !== 'none' && thinking?.budget !== 0) {
    const capable = model.thinking.reasoning === true || model.thinking.reasoning !== false && Boolean(thinking);
    if (provider.protocol === 'openai-responses' && service === 'openai' && capable) at(body, 'reasoning.summary', 'auto');
    if (provider.protocol === 'gemini-generate' && service === 'gemini' && capable) at(body, 'generationConfig.thinkingConfig.includeThoughts', true);
    if (provider.protocol === 'anthropic-messages' && service === 'anthropic') {
      const type = obj(body.thinking).type;
      if (type === 'enabled' || type === 'adaptive') at(body, 'thinking.display', 'summarized');
    }
  }
  if (provider.protocol === 'gemini-generate') url.searchParams.set('alt', 'sse');
  return { url, body };
}

function usageOf(value: unknown): Usage | undefined {
  const raw = obj(value);
  const input = integer(raw.prompt_tokens ?? raw.input_tokens ?? raw.promptTokenCount);
  const cache = (integer(raw.cache_read_input_tokens) ?? 0) + (integer(raw.cache_creation_input_tokens) ?? 0);
  const output = integer(raw.completion_tokens ?? raw.output_tokens);
  const candidates = integer(raw.candidatesTokenCount);
  const thoughts = integer(raw.thoughtsTokenCount);
  const total = integer(raw.total_tokens ?? raw.totalTokenCount);
  const generated = output ?? (candidates !== undefined || thoughts !== undefined ? (candidates ?? 0) + (thoughts ?? 0) : undefined);
  return input !== undefined || generated !== undefined || total !== undefined
    ? omitUndefined({ input: input === undefined ? undefined : input + cache, output: generated, total }) : undefined;
}
function mergeUsage(base: Usage | undefined, delta: Usage | undefined): Usage | undefined {
  return delta ? omitUndefined({ input: delta.input ?? base?.input, output: delta.output ?? base?.output, total: delta.total ?? base?.total }) : base;
}
function inputOf(value: unknown): Obj {
  if (typeof value === 'string') return value.trim() ? decodeJson(value,obj) : {};
  return obj(value);
}
function stringOutput(value: unknown): string {
  return typeof value === 'string' ? value : array(value).map(item => str(obj(item).text) ?? '').join('');
}

function orderedValues<T>(map: ReadonlyMap<number, T>): T[] {
  return [...map].sort(([left], [right]) => left - right).map(([, value]) => value);
}

async function* modelFrames(response: Response, signal: AbortSignal, onDone?: () => void): AsyncGenerator<Obj, void, void> {
  try { yield* jsonFrames(response, onDone) }
  catch (error) {
    signal.throwIfAborted();
    if (error instanceof TypeError) throw new DiagnosticError('model-network', '模型连接中断 · ' + diagnosticMessage(error), true);
    throw error;
  }
}

export async function complete(provider: ProviderEndpoint, key: string | undefined, model: Model, options: ContextOptions,
  request: (input: string | URL | Request, init?: RequestInit) => Promise<Response>): Promise<ModelReply> {
  const kind = options.generate?.type;
  if (kind && !(kind === 'image' ? model.media?.imageOutput : model.media?.audioOutput)) throw new Error('尚未配置所选媒体生成能力');
  if ((kind === 'image' && model.media?.imageApi === 'images') || (kind === 'audio' && model.media?.audioApi === 'speech')) {
    return dedicatedMedia(provider, key, model, options, request);
  }
  if (options.mediaJob) throw new Error('当前接口无法查询原生成任务，未重新提交请求');
  const { url, body } = requestFor(provider, model, options);
  if (kind) options.onMedia?.({ type: kind, phase: 'generating' });
  if (kind || array(body.tools).some(item => obj(item).type === 'image_generation')) options.onModelProgress?.(true);
  let attemptId: string | undefined;
  let usage: Usage | undefined;
  const report = () => {
    if (!attemptId) return;
    const id = attemptId;
    attemptId = undefined;
    options.onUsage?.({ id, ...(usage !== undefined && { usage }) });
    usage = undefined;
  };
  const send = async (body: string) => {
    options.signal.throwIfAborted();
    const headers = headersFor(provider, key, url);
    if (options.onUsage) attemptId = randomUUID();
    try {
      return await request(url, {
        method: 'POST', headers, redirect: 'error', body, signal: options.signal,
      });
    } catch (error) {
      options.signal.throwIfAborted();
      if (error instanceof TypeError) {
        const cause = error.cause;
        const code = cause && typeof cause === 'object' && 'code' in cause ? cause.code : undefined;
        const reason = code === 'ECONNREFUSED' ? '连接被拒绝，请检查服务地址和端口'
          : code === 'UND_ERR_CONNECT_TIMEOUT' || code === 'ETIMEDOUT' ? '建立连接超时，请检查网络和服务状态'
          : code === 'ENOTFOUND' ? '无法解析主机名，请检查服务地址' : diagnosticMessage(error);
        throw new DiagnosticError('model-network', '无法连接模型服务 · ' + reason, true);
      }
      throw error;
    }
  };
  try {
    const json = JSON.stringify(body);
    let response = await send(json);
    if (options.onReasoning && [400, 403, 422].includes(response.status)) {
      const { onReasoning: _reasoning, ...withoutReasoning } = options;
      const fallback = JSON.stringify(requestFor(provider, model, withoutReasoning).body);
      if (fallback !== json) {
        const error = await requestFailure(response, '模型请求失败', key);
        if (!/reasoning[._ ]summar(?:y|ies)|thinking[.\w: ]*display|include[_. ]?thoughts/iu.test(error.message)) throw error;
        report();
        response = await send(fallback);
      }
    }
    if (!response.ok) throw await requestFailure(response, '模型请求失败', key);
    return await completeResponse(provider, response, key, options, new MediaOutputCollector(provider, key, options, request), reported => { usage = reported });
  } finally {
    report();
  }
}

async function completeResponse(provider: ProviderEndpoint, response: Response, key: string | undefined, options: ContextOptions,
  media: MediaOutputCollector, recordUsage: (value: Usage | undefined) => void): Promise<ModelReply> {
  let text = '';
  let reasoning = '';
  let chatReasoning = '';
  let usage: Usage | undefined;
  const use = (value: unknown) => {
    usage = mergeUsage(usage, usageOf(value));
    recordUsage(usage);
  };
  let terminal = false;
  let chatTruncated = false;
  const parts = new Map<number, Obj>();
  const partialCalls = new Map<number, { id: string; name: string; json: string }>();
  type ReasoningChannel = 'summary' | 'content';
  const responseReasoning = new Map<number, Record<ReasoningChannel, Map<number, string>>>();
  const geminiParts: Obj[] = [];
  const geminiCalls: ModelCall[] = [];
  const append = (delta: string) => {
    if (!delta) return;
    options.onModelProgress?.(true);
    media.text(delta);
    text += delta;
    options.onDelta?.(delta);
  };
  const updateReasoning = (value: string) => {
    if (value === reasoning) return;
    reasoning = value;
    if (value) options.onModelProgress?.(true);
    options.onReasoning?.(reasoning);
  };
  const responseSections = (index: number, channel: ReasoningChannel) => {
    let item = responseReasoning.get(index);
    if (!item) {
      item = { summary: new Map<number, string>(), content: new Map<number, string>() };
      responseReasoning.set(index, item);
    }
    return item[channel];
  };
  const rememberReasoningItem = (index: number, item: Obj) => {
    if (item.type !== 'reasoning') return;
    reasoningParts(item.summary, 'summary_text').forEach((value, slot) => {
      if (value) responseSections(index, 'summary').set(slot, value);
    });
    reasoningParts(item.content, 'reasoning_text').forEach((value, slot) => {
      if (value) responseSections(index, 'content').set(slot, value);
    });
  };
  const publishResponseReasoning = () => updateReasoning(joinReasoning(orderedValues(responseReasoning).map(({ summary, content }) =>
    joinReasoning(orderedValues(summary)) || joinReasoning(orderedValues(content)))));
  const publishAnthropicReasoning = () => updateReasoning(reasoningFromContinuation({ anthropicBlocks: orderedValues(parts) }) ?? '');
  const limitError = (limit: ModelLimitError['limit']) => {
    const message = limit === 'context' ? '模型服务报告上下文超限'
      : limit === 'output' ? '模型达到单次输出上限' : '模型因长度限制提前结束';
    const details = options.budget === undefined ? '' : `（本次生成上限 ${options.budget} token）`;
    return new ModelLimitError(limit, message + details, usage);
  };

  const onDone = provider.protocol === 'openai-chat' ? () => { terminal = true } : undefined;
  for await (const frame of modelFrames(response, options.signal, onDone)) {
    const type = str(frame.type);
    if (frame.error || type === 'error' || type === 'response.failed') {
      const remote = obj(frame.error ?? obj(frame.response).error);
      const transient = ['overloaded_error', 'server_error', 'rate_limit_error', 'rate_limit_exceeded'].includes(String(remote.code ?? remote.type));
      const message = providerErrorMessage(frame, key) || '模型服务返回错误';
      if (isContextLimitError(frame, message)) throw new ModelLimitError('context', message, usage);
      throw new DiagnosticError('model-response', message, transient);
    }
    if (type !== 'ping' && Object.keys(frame).length) options.onModelProgress?.();

    switch (provider.protocol) {
      case 'openai-chat': {
        use(frame.usage);
        const choice = obj(array(frame.choices)[0]);
        const message = obj(choice.delta ?? choice.message);
        const native = str(message.reasoning_content);
        const thought = native || str(message.reasoning);
        if (native) chatReasoning = choice.delta ? chatReasoning + native : native;
        if (thought) updateReasoning(choice.delta ? reasoning + thought : thought);
        media.chat(message, append);
        array(message.tool_calls).forEach((entry, index) => {
          options.onModelProgress?.(true);
          const item = obj(entry); const fn = obj(item.function);
          const slot = integer(item.index) ?? index;
          const call = partialCalls.get(slot) ?? { id: '', name: '', json: '' };
          call.id = str(item.id) ?? call.id;
          call.name += str(fn.name) ?? '';
          call.json += str(fn.arguments) ?? '';
          partialCalls.set(slot, call);
        });
        if (choice.finish_reason === 'content_filter') throw new Error('模型在完成该步骤前结束 content_filter');
        chatTruncated ||= choice.finish_reason === 'length';
        terminal ||= Boolean(choice.finish_reason ?? choice.message);
        break;
      }
      case 'openai-responses': {
        const index = integer(frame.output_index) ?? 0;
        if (type === 'response.image_generation_call.partial_image' || type === 'response.image_generation_call.in_progress') {
          const preview = str(frame.partial_image_b64);
          options.onModelProgress?.(true);
          options.onMedia?.({ type: 'image', phase: preview ? 'receiving' : 'generating',
            ...((preview && preview.length < 4 * 1024 * 1024) && { preview }), mime: 'image/png' });
        }
        if (type === 'response.output_text.delta') append(str(frame.delta) ?? '');
        if (type === 'response.output_item.done' || type === 'response.output_item.added') {
          const item = obj(frame.item);
          if (item.type === 'function_call') options.onModelProgress?.(true);
          if (type === 'response.output_item.done' && item.type === 'image_generation_call' && typeof item.result === 'string') {
            options.onModelProgress?.(true);
            options.onMedia?.({ type: 'image', phase: 'saving' });
            media.completedImage(item.result, 'image/' + (str(item.output_format) ?? 'png'), str(item.id) ?? String(index));
          }
          parts.set(index, item);
          if (item.type === 'reasoning') {
            rememberReasoningItem(index, item);
            publishResponseReasoning();
          }
        }
        const reasoningEvent = /^response\.reasoning_(summary_text|text)\.(delta|done)$/u.exec(type ?? '');
        if (reasoningEvent) {
          const summary = reasoningEvent[1] === 'summary_text';
          const sections = responseSections(index, summary ? 'summary' : 'content');
          const slot = integer(summary ? frame.summary_index : frame.content_index) ?? 0;
          const previous = sections.get(slot) ?? '';
          const value = reasoningEvent[2] === 'delta' ? previous + (str(frame.delta) ?? '') : str(frame.text) ?? previous;
          sections.set(slot, value);
          publishResponseReasoning();
        }
        if (type === 'response.function_call_arguments.delta') {
          options.onModelProgress?.(true);
          const item = parts.get(index) ?? {};
          item.arguments = (str(item.arguments) ?? '') + (str(frame.delta) ?? '');
          parts.set(index, item);
        }
        if (type === 'response.incomplete' || type === 'response.completed' || isList(frame.output)) {
          const finished = frame.response ? obj(frame.response) : frame;
          use(finished.usage);
          if (type === 'response.incomplete' || finished.status === 'incomplete') {
            const reason = str(obj(finished.incomplete_details).reason);
            if (reason === 'max_output_tokens') throw limitError('length');
            throw new Error('模型响应未完成' + (reason ? ' · ' + reason : ''));
          }
          if (isList(finished.output)) {
            parts.clear();
            array(finished.output).forEach((entry, index) => {
              const item = obj(entry);
              parts.set(index, item);
              rememberReasoningItem(index, item);
            });
            publishResponseReasoning();
          }
          if (!text) {
            for (const item of parts.values()) {
              if (item.type === 'message') append(stringOutput(item.content));
            }
          }
          terminal = true;
        }
        break;
      }
      case 'anthropic-messages': {
        const index = integer(frame.index) ?? 0;
        if (type === 'message_start') use(obj(frame.message).usage);
        if (type === 'content_block_start') {
          const block = obj(frame.content_block);
          if (block.type === 'tool_use') options.onModelProgress?.(true);
          parts.set(index, block);
          if (block.type === 'text') append(str(block.text) ?? '');
          if (block.type === 'thinking') publishAnthropicReasoning();
        }
        if (type === 'content_block_delta') {
          const delta = obj(frame.delta);
          const block = parts.get(index) ?? {};
          if (delta.type === 'text_delta') {
            const value = str(delta.text) ?? '';
            block.text = (str(block.text) ?? '') + value;
            append(value);
          } else if (delta.type === 'input_json_delta') {
            options.onModelProgress?.(true);
            block.partial = (str(block.partial) ?? '') + (str(delta.partial_json) ?? '');
          } else if (delta.type === 'thinking_delta') {
            block.type ??= 'thinking';
            block.thinking = (str(block.thinking) ?? '') + (str(delta.thinking) ?? '');
          } else if (delta.type === 'signature_delta') block.signature = (str(block.signature) ?? '') + (str(delta.signature) ?? '');
          parts.set(index, block);
          if (delta.type === 'thinking_delta') publishAnthropicReasoning();
        }
        if (type === 'message_delta') {
          use(frame.usage);
          if (obj(frame.delta).stop_reason === 'max_tokens') throw limitError('output');
          if (obj(frame.delta).stop_reason === 'model_context_window_exceeded') throw limitError('context');
        }
        if (type === 'message_stop') terminal = true;
        if (isList(frame.content)) {
          use(frame.usage);
          if (frame.stop_reason === 'max_tokens') throw limitError('output');
          if (frame.stop_reason === 'model_context_window_exceeded') throw limitError('context');
          array(frame.content).forEach((entry, i) => parts.set(i, obj(entry)));
          publishAnthropicReasoning();
          if (!text) for (const block of parts.values()) if (block.type === 'text') append(str(block.text) ?? '');
          terminal = true;
        }
        break;
      }
      case 'gemini-generate': {
        const candidate = obj(array(frame.candidates)[0]);
        use(frame.usageMetadata);
        if (candidate.finishReason === 'MAX_TOKENS') throw limitError('output');
        for (const entry of array(obj(candidate.content).parts)) {
          const part = obj(entry);
          const call = obj(part.functionCall);
          if (part.inlineData || part.inline_data) {
            if (!part.thought) media.inline(obj(part.inlineData ?? part.inline_data));
            continue;
          }
          geminiParts.push(part);
          if (typeof call.name === 'string') {
            options.onModelProgress?.(true);
            geminiCalls.push({ id: str(call.id) ?? randomUUID(), name: call.name, input: inputOf(call.args) });
          } else if (part.thought === true) updateReasoning(reasoning + (str(part.text) ?? ''));
          else append(str(part.text) ?? '');
        }
        const reason = str(candidate.finishReason);
        if (reason && !['STOP', 'FINISH_REASON_UNSPECIFIED'].includes(reason)) throw new Error('模型响应提前结束 ' + reason);
        if (reason === 'STOP') terminal = true;
        if (obj(frame.promptFeedback).blockReason) throw new Error('模型服务拒绝了输入');
        break;
      }
    }
  }
  if (chatTruncated) throw limitError('length');
  if (!terminal) throw new DiagnosticError('model-network', '模型连接在完成步骤前中断', true);
  const ordered = orderedValues(parts);
  if (provider.protocol === 'openai-responses') media.responses(ordered, text);
  const content = await media.finish();
  const output = { text: content ? content.flatMap(block => block.type === 'text' ? [block.text] : []).join('') : text,
    ...(content ? { content } : {}), ...(reasoning.trim() ? { reasoning: reasoning } : {}), ...(usage !== undefined && { usage }) };
  switch (provider.protocol) {
    case 'openai-chat':
      return { ...output, calls: orderedValues(partialCalls).map(call => ({
        id: call.id || randomUUID(), name: call.name, input: inputOf(call.json),
      })), ...(chatReasoning && { continuation: { chatReasoning } }) };
    case 'openai-responses':
      return { ...output, calls: ordered.filter(item => item.type === 'function_call').map(item => ({
        id: str(item.call_id) ?? randomUUID(), name: str(item.name) ?? '', input: inputOf(item.arguments),
      })), continuation: { responsesItems: ordered.filter(item => item.type !== 'image_generation_call') } };
    case 'anthropic-messages': {
      const blocks = ordered.map<Obj>(({ partial, ...block }) => partial === undefined ? block : { ...block, input: inputOf(partial) });
      return { ...output, calls: blocks.filter(item => item.type === 'tool_use').map(item => ({
        id: str(item.id) ?? randomUUID(), name: str(item.name) ?? '', input: inputOf(item.input),
      })), continuation: { anthropicBlocks: blocks } };
    }
    case 'gemini-generate':
      return { ...output, calls: geminiCalls, continuation: { geminiParts } };
  }
}
