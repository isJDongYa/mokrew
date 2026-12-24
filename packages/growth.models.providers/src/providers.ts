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
import { ModelLimitError, type ProviderEndpoint, type ProviderModels } from '@mokrew/contracts/model-providers';
import type { Model, ModelSelection, ThinkingCapability } from '@mokrew/contracts/schema';
import { decodeJson, obj, str } from '@mokrew/contracts/json-values';
import { DiagnosticError } from '@mokrew/contracts/diagnostics';

export function apiUrl(input: string): URL {
  let url: URL;
  try { url = new URL(input) } catch { throw new Error('API 地址无效') }
  if (!['https:', 'http:'].includes(url.protocol) || url.username || url.password || url.hash) {
    throw new Error('API 地址须使用 HTTP 或 HTTPS，凭据通过 API Key 配置');
  }
  return url;
}

export function endpoint(provider: ProviderEndpoint, suffix: string): URL {
  const url = apiUrl(provider.url);
  let path = url.pathname.replace(/\/+$/, '');
  if (path) path = path.replace(/\/(?:chat\/completions|responses|messages|models(?:\/[^/]+)?)$/, '');
  else if (serviceOf(url) !== 'deepseek') path = provider.protocol === 'gemini-generate' ? '/v1beta' : '/v1';
  if (provider.protocol === 'anthropic-messages' && path === '/anthropic' && serviceOf(url) === 'minimax') path += '/v1';
  url.pathname = path + suffix;
  return url;
}

const hosts = {
  openai: /^api\.openai\.com$/,
  anthropic: /^api\.anthropic\.com$/,
  gemini: /^generativelanguage\.googleapis\.com$/,
  deepseek: /^api\.deepseek\.com$/,
  ark: /^ark(?:\.[\w-]+)?\.(?:volces|volcengine)\.com$/,
  qwen: /^(?:(?:[\w-]+\.)?dashscope(?:-intl)?\.aliyuncs\.com|[\w.-]+\.maas\.aliyuncs\.com)$/,
  kimi: /^api\.moonshot\.(?:ai|cn)$/,
  minimax: /^api\.(?:minimax|minimaxi)\.(?:cn|io|com|chat)$/,
  glm: /^open\.bigmodel\.cn$/,
  tencent: /^(?:[\w-]+\.)?(?:tokenhub\.tencentcloudapi\.com|tokenhub\.tencentcloud\.com|tokenhub(?:-intl)?\.tencentmaas\.(?:com|cn)|lkeap\.cloud\.tencent\.com|hunyuan\.tencentcloudapi\.com)$/,
  baidu: /^qianfan\.baidubce\.com$/,
  siliconflow: /^api\.siliconflow\.(?:cn|com)$/,
  mimo: /^api\.xiaomimimo\.com$/,
  stepfun: /^api\.stepfun\.(?:ai|com)$/,
  spark: /^(?:spark-api-open|spark-api)\.xf-yun\.com$/,
  grok: /^api\.x\.ai$/,
  mistral: /^api\.mistral\.ai$/,
  cohere: /^api\.cohere\.(?:com|ai)$/,
  openrouter: /^(?:api\.)?openrouter\.ai$/,
  azure: /\.(?:openai\.azure\.com|services\.ai\.azure\.com)$/,
  bedrock: /^bedrock-(?:mantle|runtime)\.[\w-]+\.(?:amazonaws\.com(?:\.cn)?|api\.aws)$/,
  groq: /^api\.groq\.com$/,
  together: /^api\.together\.(?:xyz|ai)$/,
  fireworks: /^api\.fireworks\.ai$/,
  cerebras: /^api\.cerebras\.ai$/,
  huaweicloud: /^api\.modelarts-maas\.com$/,
  huggingface: /^router\.huggingface\.co$/,
  vercel: /^ai-gateway\.vercel\.sh$/,
} as const;
export type Service = keyof typeof hosts | 'compatible';
function isServiceHost(name: string): name is keyof typeof hosts { return Object.hasOwn(hosts, name) }
export function serviceOf(url: URL): Service {
  const match = Object.entries(hosts).find(([, pattern]) => pattern.test(url.hostname));
  return match && isServiceHost(match[0]) ? match[0] : 'compatible';
}

export function headersFor(provider: ProviderEndpoint, key?: string, url = apiUrl(provider.url)): Headers {
  const headers = new Headers({ 'content-type': 'application/json' });
  if (provider.protocol === 'anthropic-messages') headers.set('anthropic-version', '2023-06-01');
  if (!key) return headers;
  if (serviceOf(url) === 'bedrock') headers.set('authorization', 'Bearer ' + key);
  else if (serviceOf(url) === 'azure') headers.set('api-key', key);
  else if (provider.protocol === 'gemini-generate') headers.set('x-goog-api-key', key);
  else if (provider.protocol === 'anthropic-messages') headers.set('x-api-key', key);
  else headers.set('authorization', 'Bearer ' + key);
  return headers;
}

export function providerErrorMessage(payload: unknown, key?: string): string {
  const body = obj(payload);
  const error = body.error ?? obj(body.response).error;
  const message = (str(obj(error).message) ?? str(error) ?? str(body.message) ?? str(body.detail) ?? str(payload) ?? '').trim();
  return (key ? message.replaceAll(key, '[已隐藏]') : message).slice(0, 4096);
}

export function isContextLimitError(payload: unknown, message: string): boolean {
  const body = obj(payload);
  const error = obj(body.error ?? obj(body.response).error);
  return [error.code, error.type].some(code => ['context_length_exceeded', 'max_context_length_exceeded', 'prompt_too_long'].includes(String(code)))
    || /prompt (?:is )?too long|maximum context length is \d|input token count \([\d,]+\) exceeds/iu.test(message);
}

export async function requestFailure(response: Response, description: string, key?: string): Promise<Error> {
  const body = await response.text().catch(() => '');
  let payload: Record<string,unknown> | string = body;
  try {
    payload=decodeJson(body,value=>typeof value==='string'?value:obj(value));
  } catch { /* Preserve errors from servers that respond with plain text. */ }
  const reason = providerErrorMessage(payload, key);
  const status = response.status;
  if ([400, 413, 422].includes(status) && isContextLimitError(payload, reason)) {
    return new ModelLimitError('context', description + ' · ' + (reason || '模型服务报告上下文超限'));
  }
  const quota = /insufficient[_ ]quota|quota[_ ]exceeded|billing|余额不足|额度耗尽/iu.test(
    [obj(obj(payload).error).code, obj(obj(payload).error).type, reason].join(' '));
  const configuration = quota || [400, 401, 403, 404, 422].includes(status);
  const transient = status === 429 && !quota || [408, 500, 502, 503, 504, 529].includes(status);
  const retry = response.headers.get('retry-after')?.trim();
  const wait = retry ? /^\d+(?:\.\d+)?$/u.test(retry) ? Number(retry) * 1000 : Date.parse(retry) - Date.now() : undefined;
  const retryAfter = wait !== undefined && Number.isFinite(wait) ? Math.max(0, wait) : undefined;
  return new DiagnosticError(configuration ? 'model-configuration' : status === 429 ? 'model-rate-limit' : 'model-http',
    description + ' HTTP ' + status + (reason ? ' ' + reason : ''), transient, retryAfter);
}

const enableThinking = { mode: 'enable_thinking', budget: 'thinking_budget' };
const chatThinkingFields: Partial<Record<Service, ThinkingCapability['fields']>> = {
  openrouter: { level: 'reasoning.effort', mode: 'reasoning.enabled', budget: 'reasoning.max_tokens' },
  qwen: enableThinking,
  baidu: enableThinking,
  siliconflow: enableThinking,
  together: { mode: 'reasoning.enabled' },
};

function modelFor(provider: ProviderModels, id: string): Model {
  const model = provider.models.find(model => model.id === id) ?? provider.manualModels.find(model => model.id === id);
  if (model) return model;
  const fields = provider.protocol === 'openai-chat' ? chatThinkingFields[serviceOf(apiUrl(provider.url))] : undefined;
  return { id, label: id, thinking: fields ? { fields } : {} };
}

export function validateSelection(provider: ProviderModels, selection: ModelSelection): Model {
  const model = modelFor(provider, selection.modelId);
  const thinking = selection.thinking;
  if (!thinking) return model;
  const capability = model.thinking;
  if ((capability.reasoning === false || capability.adjustable === false) && Object.keys(thinking).length) throw new Error('此模型没有可调思考项');
  if (thinking.level !== undefined && capability.levels && !capability.levels.includes(thinking.level)) {
    throw new Error('模型 ' + model.id + ' 不支持思考档位 ' + thinking.level);
  }
  if (thinking.mode !== undefined && capability.modes && !capability.modes.includes(thinking.mode)) {
    throw new Error('模型不支持此思考模式');
  }
  if (thinking.budget !== undefined && (
    !Number.isSafeInteger(thinking.budget) || thinking.budget < (capability.budget?.min ?? 0)
    || thinking.budget > (capability.budget?.max ?? Number.MAX_SAFE_INTEGER)
  )) throw new Error('思考预算超出范围');
  return model;
}
