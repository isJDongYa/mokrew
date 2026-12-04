import type { Model, ModelSelection, Protocol, Provider, Thinking, ThinkingCapability } from '@mokrew/contracts/schema';

import { array, integer, obj, str } from '@mokrew/contracts/json-values';
import type { Obj } from '@mokrew/contracts/json-values';

function list(value: unknown): string[] | undefined {
  return Array.isArray(value) ? value.filter((entry): entry is string => typeof entry === 'string') : undefined;
}

export function apiUrl(input: string): URL {
  let url: URL;
  try { url = new URL(input) } catch { throw new Error('API 地址无效') }
  if (!['https:', 'http:'].includes(url.protocol) || url.username || url.password || url.hash) {
    throw new Error('API 地址须使用 HTTP 或 HTTPS，凭据通过 API Key 配置');
  }
  return url;
}

export function endpoint(provider: Provider, suffix: string): URL {
  const url = apiUrl(provider.url);
  let path = url.pathname.replace(/\/+$/, '');
  path = path.replace(/\/(?:chat\/completions|responses|messages|models(?:\/[^/]+)?)$/, '');
  if (!path) path = provider.protocol === 'gemini-generate' ? '/v1beta' : '/v1';
  url.pathname = path + suffix;
  return url;
}

const hosts = {
  openai: /^api\.openai\.com$/,
  anthropic: /^api\.anthropic\.com$/,
  gemini: /^generativelanguage\.googleapis\.com$/,
  deepseek: /^api\.deepseek\.com$/,
  ark: /^ark(?:\.[\w-]+)?\.(?:volces|volcengine)\.com$/,
  qwen: /^(?:[\w-]+\.)?dashscope(?:-intl)?\.aliyuncs\.com$/,
  kimi: /^api\.moonshot\.(?:ai|cn)$/,
  minimax: /^api\.(?:minimax|minimaxi)\.(?:io|com|chat)$/,
  glm: /^open\.bigmodel\.cn$/,
  tencent: /^(?:[\w-]+\.)?(?:tokenhub\.tencentcloudapi\.com|tokenhub\.tencentcloud\.com|lkeap\.cloud\.tencent\.com|hunyuan\.tencentcloudapi\.com)$/,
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
} as const;
export type Service = keyof typeof hosts | 'compatible';
export function serviceOf(url: URL): Service {
  return (Object.entries(hosts).find(([, pattern]) => pattern.test(url.hostname))?.[0] as Service | undefined) ?? 'compatible';
}

export function catalogUrl(provider: Provider): URL {
  const url = apiUrl(provider.url);
  const service = serviceOf(url);
  switch (service) {
    case 'glm':
    case 'spark':
      throw new Error('此入口请按官方目录手填模型 ID');
    case 'deepseek': url.pathname = '/models'; break;
    case 'ark': url.pathname = '/api/v3/models'; break;
    case 'qwen': url.pathname = '/api/v1/models'; break;
    case 'minimax':
      url.pathname = provider.protocol === 'anthropic-messages' ? '/anthropic/v1/models' : '/v1/models';
      break;
    case 'baidu': url.pathname = '/v2/models'; break;
    case 'siliconflow':
      url.pathname = '/v1/models';
      url.searchParams.set('sub_type', 'chat');
      break;
    case 'openrouter': url.pathname = '/api/v1/models'; break;
    case 'azure':
    case 'groq': url.pathname = '/openai/v1/models'; break;
    case 'gemini':
      if (provider.protocol === 'gemini-generate') url.pathname = '/v1beta/models';
      else return endpoint(provider, '/models');
      break;
    case 'together':
      if (!url.pathname.includes('/v2')) throw new Error('请按官方 Serverless 目录手填模型 ID');
      url.pathname = '/v2/supported-models';
      break;
    case 'fireworks': {
      const account = url.pathname.match(/\/accounts\/([^/]+)/)?.[1];
      if (!account) throw new Error('请提供含账号的目录地址或手填 Fireworks 模型 ID');
      url.pathname = '/v1/accounts/' + account + '/models';
      break;
    }
    case 'bedrock':
      if (url.hostname.startsWith('bedrock-runtime.')) {
        url.hostname = url.hostname.replace(/^bedrock-runtime\./u, 'bedrock.');
        url.pathname = '/foundation-models';
        url.searchParams.set('byOutputModality', 'TEXT');
        break;
      }
      url.pathname = '/v1/models';
      break;
    case 'compatible': return endpoint(provider, '/models');
    default: url.pathname = '/v1/models';
  }
  return url;
}

export function headersFor(provider: Provider, key?: string, url = apiUrl(provider.url)): Headers {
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

function catalogThinking(row: Obj, provider: Provider, id: string): ThinkingCapability {
  const service = serviceOf(apiUrl(provider.url));
  const capabilities = obj(row.capabilities);
  const nested = obj(capabilities.thinking);
  const effort = obj(row.effort ?? capabilities.effort ?? capabilities.reasoning_effort);
  const reasoning = obj(row.reasoning);
  const modeSettings = obj(row.thinking ?? capabilities.thinking);
  const switches = { enabled: 'on', disabled: 'off', adaptive: 'auto', auto: 'auto', on: 'on', off: 'off' } as const;
  const effortFlags = ['minimal', 'low', 'medium', 'high', 'xhigh', 'max'].filter(level =>
    effort[level] === true || obj(effort[level]).supported === true,
  );
  const levels = list(effort.supported_levels ?? reasoning.supported_efforts ?? capabilities.reasoning_effort ?? row.reasoning_effort)
    ?? (effortFlags.length ? effortFlags : undefined);
  const rawModes = list(modeSettings.modes ?? modeSettings.supported_modes);
  const modes = rawModes?.flatMap(mode => {
    const value = switches[mode as keyof typeof switches];
    return value ? [value] : [];
  });
  const option: ThinkingCapability = {
    reasoning: [row.supports_reasoning, row.thinking, capabilities.reasoning]
      .find(value => typeof value === 'boolean') as boolean | undefined,
    adjustable: [modeSettings.adjustable, reasoning.adjustable].find(value => typeof value === 'boolean') as boolean | undefined,
    levels,
    defaultLevel: str(effort.default_level ?? reasoning.default_effort ?? row.default_reasoning_effort ?? capabilities.default_reasoning_effort),
    modes,
    budget: modeSettings.supports_budget === true || reasoning.supports_budget === true || reasoning.max_tokens_supported === true
      ? { min: integer(modeSettings.min_budget), max: integer(modeSettings.max_budget) }
      : undefined,
  };
  if (option.reasoning === undefined && (levels?.length || modes?.length || option.budget
      || list(row.capability_tags ?? row.tags)?.some(tag => tag.toLowerCase() === 'reasoning'))) {
    option.reasoning = true;
  }
  if (service === 'anthropic') {
    const types = obj(nested.types);
    if (obj(types.adaptive).supported === true || nested.adaptive === true) option.modes ??= ['off', 'auto'];
    if (obj(types.enabled).supported === true || nested.enabled === true) {
      option.modes ??= ['off', 'on'];
      option.budget ??= { min: 1024 };
    }
  }
  if (service === 'openrouter' && provider.protocol === 'openai-chat') {
    option.fields = { level: 'reasoning.effort', mode: 'reasoning.enabled', budget: 'reasoning.max_tokens' };
  }
  if (service === 'kimi' && /^kimi-k3(?:$|[-.])/i.test(id)) option.levels ??= ['low', 'high', 'max'];
  if (service === 'stepfun' && /^step-5-preview$/i.test(id)) option.levels ??= ['low', 'medium', 'high'];
  if (service === 'minimax' && /^MiniMax-M3\.1-Flash$/i.test(id)) option.reasoning = true;
  if (service === 'spark' && /spark[-_]?x2/i.test(id)) {
    option.modes ??= ['on', 'off', 'auto'];
    option.fields = { mode: 'thinking.type' };
  }
  if (service === 'siliconflow' || service === 'qwen' || service === 'baidu') {
    if (provider.protocol === 'openai-chat') option.fields = { mode: 'enable_thinking', budget: 'thinking_budget' };
  }
  if (service === 'together' && provider.protocol === 'openai-chat') option.fields = { mode: 'reasoning.enabled' };
  if (service === 'cohere' && (levels?.includes('none') || option.reasoning === true)) {
    option.levels = [];
    option.modes ??= ['off', 'on'];
    option.fields = { mode: 'reasoning_effort' };
  }
  if (option.reasoning === false || modeSettings.fixed === true || reasoning.fixed === true) {
    option.adjustable = false;
    option.levels = undefined; option.modes = undefined; option.budget = undefined;
  } else if (option.levels?.length || option.modes?.length || option.budget) option.adjustable ??= true;
  return option;
}

function acceptsProtocol(row: Obj, protocol: Protocol): boolean {
  const declared = list(row.supported_endpoints ?? row.supported_protocols ?? row.protocols ?? row.supported_api_types);
  if (!declared?.length) return true;
  const normalized = declared.map(value => value.toLowerCase().replaceAll(/[\s_-]+/g, ''));
  const identifiers: Record<Protocol, RegExp> = {
    'openai-responses': /responses/,
    'openai-chat': /chat(?:\/?completions)?|openai/,
    'anthropic-messages': /messages|anthropic/,
    'gemini-generate': /generatecontent|gemini/,
  };
  return normalized.some(value => identifiers[protocol].test(value));
}

export function normalizeModel(row: Obj, provider: Provider): Model | undefined {
  const id = str(row.id ?? row.model_id ?? row.name ?? row.modelId)?.replace(/^models\//, '');
  if (!id || !acceptsProtocol(row, provider.protocol)) return undefined;
  if (provider.protocol === 'openai-chat' && obj(row.capabilities).completion_chat === false) return undefined;
  const generation = list(row.supportedGenerationMethods);
  if (provider.protocol === 'gemini-generate' && generation?.length && !generation.includes('generateContent')) {
    return undefined;
  }
  const capabilities = obj(row.capabilities);
  const modalities = list(row.input_modalities ?? row.inputModalities ?? obj(row.architecture).input_modalities ?? capabilities.input_modalities);
  const supported = [row.supports_vision, row.vision, capabilities.vision, capabilities.image_input]
    .find(value => typeof value === 'boolean');
  return {
    id,
    label: str(row.displayName ?? row.display_name ?? row.modelName ?? row.name) ?? id,
    contextWindow: integer(row.context_window ?? row.context_length ?? row.max_context_length ?? row.inputTokenLimit),
    outputLimit: integer(row.max_output_tokens ?? row.outputTokenLimit),
    vision: typeof supported === 'boolean' ? supported : modalities?.some(mode => ['image', 'vision'].includes(mode.toLowerCase())),
    thinking: catalogThinking(row, provider, id),
  };
}

async function failure(response: Response, description: string, key?: string): Promise<Error> {
  let reason = '';
  try {
    const raw: unknown = JSON.parse(await response.text());
    reason = str(obj(obj(raw).error).message ?? obj(raw).message) ?? '';
  } catch { /* HTTP status still identifies the failed request. */ }
  if (key) reason = reason.replaceAll(key, '[已隐藏]');
  return new Error(description + ' HTTP ' + response.status + (reason ? ' ' + reason.slice(0, 500) : ''));
}
export { failure as requestFailure };

type NetworkRequest = (input: string | URL | Request, init?: RequestInit) => Promise<Response>;
async function bedrockDirectory(provider: Provider, modelUrl: URL, key: string | undefined, request: NetworkRequest): Promise<Model[]> {
  const headers = new Headers();
  if (key) headers.set('authorization', 'Bearer ' + key);
  const fetchPage = async (url: URL) => {
    const response = await request(url, { headers, redirect: 'error', signal: AbortSignal.timeout(12_000) });
    if (!response.ok) throw await failure(response, 'AWS 区域目录查询失败', key);
    return obj(await response.json());
  };
  const foundation = fetchPage(modelUrl).then(page => array(page.modelSummaries).map(obj).filter(model => model.responseStreamingSupported !== false));
  const profiles = (async () => {
    const url = new URL('/inference-profiles', modelUrl);
    const found: Obj[] = [];
    const cursors = new Set<string>();
    for (;;) {
      const response = await fetchPage(url);
      found.push(...array(response.inferenceProfileSummaries).map(obj).filter(profile => profile.status === 'ACTIVE'));
      const cursor = str(response.nextToken);
      if (!cursor || cursors.has(cursor)) return found;
      cursors.add(cursor);
      url.searchParams.set('nextToken', cursor);
    }
  })();
  const [models, routes] = await Promise.allSettled([foundation, profiles]);
  if (models.status === 'rejected' && routes.status === 'rejected') throw new Error(
    '基础模型和推理配置均无法探查。' + String(models.reason) + '。' + String(routes.reason));
  const supported = models.status === 'fulfilled' ? models.value : [];
  const entries = [
    ...supported,
    ...(routes.status === 'fulfilled' ? routes.value.map(route => {
      const backing = str(obj(array(route.models)[0]).modelArn)?.split('/').at(-1);
      const config = supported.find(model => model.modelId === backing);
      return { ...config, modelId: route.inferenceProfileId ?? route.inferenceProfileArn, modelName: route.inferenceProfileName };
    }) : []),
  ];
  return entries.flatMap(row => {
    const model = normalizeModel(row, provider);
    return model ? [model] : [];
  });
}
export async function discover(provider: Provider, key?: string,
  request: NetworkRequest = fetch): Promise<Model[]> {
  const catalog = catalogUrl(provider);
  if (catalog.pathname === '/foundation-models' && serviceOf(apiUrl(provider.url)) === 'bedrock') {
    return bedrockDirectory(provider, catalog, key, request);
  }
  const url = catalog;
  const models = new Map<string, Model>();
  let next: URL | undefined = url;
  for (let page = 0; next && page < 30; page += 1) {
    const response = await request(next, {
      headers: headersFor(provider, key, next), redirect: 'error', signal: AbortSignal.timeout(15_000),
    });
    if (!response.ok) throw await failure(response, '模型目录查询失败', key);
    const raw: unknown = await response.json();
    const body = obj(raw);
    const rows = Array.isArray(raw) ? raw : array(body.data ?? body.models ?? body.items ?? obj(body.result).data);
    for (const row of rows) {
      const entry = normalizeModel(obj(row), provider);
      if (entry) models.set(entry.id, entry);
    }
    const token = str(body.nextPageToken ?? body.next_page_token);
    const cursor = body.has_more === true ? str(body.last_id) : undefined;
    next = token || cursor ? new URL(url) : undefined;
    if (token) next?.searchParams.set('pageToken', token);
    if (cursor) next?.searchParams.set('after_id', cursor);
  }
  if (!models.size) throw new Error('此目录未返回当前协议可用的模型，请手填模型 ID');
  return [...models.values()];
}

export function modelFor(provider: Provider, id: string): Model {
  return provider.models.find(model => model.id === id) ?? provider.manualModels.find(model => model.id === id)
    ?? normalizeModel({ id }, provider)!;
}

export function validateSelection(provider: Provider, selection: ModelSelection): Model {
  const model = modelFor(provider, selection.modelId);
  const thinking = selection.thinking;
  if (!thinking) return model;
  const capability = model.thinking;
  if ((capability.reasoning === false || capability.adjustable === false) && Object.keys(thinking).length) throw new Error('此模型没有可调思考项');
  if (thinking.level !== undefined && capability.levels && !capability.levels.includes(thinking.level)) {
    throw new Error('模型不支持此思考档位');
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

export function thinkingFrom(value: unknown): Thinking | undefined {
  if (value === undefined || value === null) return undefined;
  const raw = obj(value);
  const mode = raw.mode;
  if (mode !== undefined && !(mode === 'on' || mode === 'off' || mode === 'auto')) throw new Error('未知思考模式');
  if (raw.level !== undefined && typeof raw.level !== 'string') throw new Error('思考档位必须是文本');
  if (raw.budget !== undefined && integer(raw.budget) === undefined) throw new Error('思考预算必须是非负整数');
  const result: Thinking = {};
  if (raw.level && raw.level !== 'default') result.level = raw.level as string;
  if (mode) result.mode = mode;
  if (raw.budget !== undefined) result.budget = raw.budget as number;
  return Object.keys(result).length ? result : undefined;
}
