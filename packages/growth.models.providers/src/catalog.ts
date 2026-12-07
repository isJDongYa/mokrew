import type { ProviderCatalog, ProviderPreset } from '@mokrew/contracts/model-providers';
import { protocols } from '@mokrew/contracts/schema';
import type { Model, Protocol, Provider, ThinkingCapability } from '@mokrew/contracts/schema';
import { apiUrl } from './providers.js';

const protocolDetails: Record<Protocol, { name: string; requestPath: string }> = {
  'openai-responses': { name: 'OpenAI Responses', requestPath: '/responses' },
  'openai-chat': { name: 'OpenAI Chat Completions', requestPath: '/chat/completions' },
  'anthropic-messages': { name: 'Anthropic Messages', requestPath: '/messages' },
  'gemini-generate': { name: 'Gemini GenerateContent', requestPath: '/models/{model}:streamGenerateContent' },
};

function model(id: string, thinking: ThinkingCapability = { adjustable: false }, details: Partial<Omit<Model, 'id' | 'thinking'>> = {}): Model {
  return { id, label: id, thinking, ...details };
}

function effort(id: string, levels: readonly string[], details?: Partial<Omit<Model, 'id' | 'thinking'>>): Model {
  return model(id, { reasoning: true, adjustable: true, levels: [...levels] }, details);
}

const standardEffort = ['low', 'medium', 'high'];
const maxEffort = [...standardEffort, 'xhigh', 'max'];
const optionalMaxEffort = ['none', ...maxEffort];
const optionalExtendedEffort = ['none', ...standardEffort, 'xhigh'];
const deepseekEffort = ['low', 'high', 'max'];
const geminiFlashEffort = ['minimal', ...standardEffort];
const gpt62Limits = { contextWindow: 1_050_000, inputLimit: 922_000, outputLimit: 128_000, vision: true };
const gpt62Thinking: ThinkingCapability = { reasoning: true, adjustable: true, levels: maxEffort,
  outputTokensByLevel: { high: 16_384, xhigh: 24_576, max: 32_768 } };
const gemini31Limits = { inputLimit: 1_048_576, outputLimit: 65_536, vision: true };
const qwenModels = [
  effort('qwen4-max', ['none', 'low', 'high', 'xhigh']),
  effort('qwen3.8-flash', ['none', 'low', 'medium', 'xhigh']),
  effort('qwen3.8-max', ['none', 'low', 'medium', 'xhigh']),
];

// Each preset defines the service's API and the local model list for that API.
// Endpoints with user-defined deployment names use an empty model list.
const presets: Record<ProviderPreset['group'], readonly Omit<ProviderPreset, 'group'>[]> = {
  domestic: [
    { id: 'deepseek', name: 'DeepSeek', protocol: 'openai-chat', url: 'https://api.deepseek.com', models: [
      effort('deepseek-flash', ['none', ...deepseekEffort], { contextWindow: 1_000_000, vision: true }),
      effort('deepseek-v4-pro', ['none', ...deepseekEffort], { contextWindow: 1_000_000, vision: false }),
    ] },
    { id: 'kimi', name: 'Kimi（月之暗面）', protocol: 'openai-chat', url: 'https://api.moonshot.cn/v1', models: [
      effort('kimi-k3', deepseekEffort), model('kimi-k2.6', { reasoning: true, modes: ['off', 'on'] }),
    ] },
    { id: 'glm', name: '智谱 GLM', protocol: 'openai-chat', url: 'https://open.bigmodel.cn/api/paas/v4', models: [
      model('glm-5.3', { reasoning: true, modes: ['off', 'on'] }),
      model('glm-5.3-flash', { reasoning: true, modes: ['off', 'on'] }),
    ] },
    { id: 'minimax', name: 'MiniMax', protocol: 'anthropic-messages', url: 'https://api.minimaxi.com/anthropic/v1', models: [
      model('MiniMax-M4', { reasoning: true, adjustable: false }), model('MiniMax-M3', { reasoning: true, adjustable: false }),
      model('MiniMax-M3.1-Flash', { reasoning: true, adjustable: false }),
    ] },
    { id: 'qwen', name: '阿里云百炼（通义千问）', protocol: 'openai-chat', url: 'https://dashscope.aliyuncs.com/compatible-mode/v1', models: qwenModels },
    { id: 'qwen-token-plan', name: '阿里云百炼 Token Plan', protocol: 'openai-chat',
      url: 'https://token-plan.cn-beijing.maas.aliyuncs.com/compatible-mode/v1', models: qwenModels },
    { id: 'ark', name: '火山方舟（豆包）', protocol: 'openai-chat', url: 'https://ark.cn-beijing.volces.com/api/v3', models: [] },
    { id: 'baidu', name: '百度智能云千帆', protocol: 'openai-chat', url: 'https://qianfan.baidubce.com/v2', models: [
      model('ernie-4.5-turbo-128k', undefined, { contextWindow: 128_000 }),
    ] },
    { id: 'tencent', name: '腾讯云 TokenHub', protocol: 'openai-chat', url: 'https://tokenhub.tencentmaas.com/v1', models: [model('hy4')] },
    { id: 'huaweicloud', name: '华为云 MaaS', protocol: 'openai-chat', url: 'https://api.modelarts-maas.com/openai/v1', models: [] },
    { id: 'siliconflow', name: '硅基流动', protocol: 'openai-chat', url: 'https://api.siliconflow.cn/v1', models: [
      model('Qwen/Qwen3-8B', { reasoning: true, modes: ['off', 'on'], fields: { mode: 'enable_thinking' } }),
    ] },
    { id: 'stepfun', name: '阶跃星辰', protocol: 'openai-chat', url: 'https://api.stepfun.com/v1', models: [
      effort('step-5-preview', standardEffort, { vision: true }),
    ] },
    { id: 'mimo', name: '小米 MiMo', protocol: 'openai-chat', url: 'https://api.xiaomimimo.com/v1', models: [
      model('mimo-v2.6-flash'), model('mimo-v2.6-pro'),
    ] },
    { id: 'spark', name: '讯飞星火', protocol: 'openai-chat', url: 'https://spark-api-open.xf-yun.com/v1', models: [model('generalv3.5')] },
  ],
  international: [
    { id: 'openai', name: 'OpenAI', protocol: 'openai-responses', url: 'https://api.openai.com/v1', models: [
      model('gpt-6.2-sol', gpt62Thinking, { label: 'GPT-6.2 Sol', ...gpt62Limits }),
      model('gpt-6.2-astra', gpt62Thinking, { label: 'GPT-6.2 Astra', ...gpt62Limits }),
      effort('gpt-6.1-sol', maxEffort), effort('gpt-6.1-terra', optionalMaxEffort),
      effort('gpt-6-astra', maxEffort), effort('gpt-6-sol', optionalMaxEffort), effort('gpt-6-luna', optionalMaxEffort),
      effort('gpt-5.6', optionalMaxEffort), effort('gpt-5.6-sol', optionalMaxEffort),
      effort('gpt-5.6-terra', optionalMaxEffort), effort('gpt-5.6-luna', optionalMaxEffort),
      effort('gpt-5.5', optionalExtendedEffort), effort('gpt-5.4', optionalExtendedEffort),
      effort('gpt-5.4-mini', optionalExtendedEffort), effort('gpt-5.4-nano', optionalExtendedEffort),
      effort('gpt-5.2', optionalExtendedEffort), effort('gpt-5.1', ['none', ...standardEffort]),
      effort('gpt-5', ['minimal', ...standardEffort]),
      model('gpt-4.1-mini', undefined, { vision: true }), model('gpt-4.1', undefined, { vision: true }),
    ] },
    { id: 'anthropic', name: 'Anthropic', protocol: 'anthropic-messages', url: 'https://api.anthropic.com/v1', models: [
      effort('claude-sonnet-5-5', maxEffort, { vision: true }), effort('claude-opus-5-5', maxEffort, { vision: true }),
      effort('claude-haiku-5-5', maxEffort, { vision: true }), effort('claude-sonnet-5', maxEffort), effort('claude-opus-5', maxEffort),
      effort('claude-opus-4-8', maxEffort), effort('claude-opus-4-7', maxEffort),
      effort('claude-opus-4-6', [...standardEffort, 'max']), effort('claude-sonnet-4-6', [...standardEffort, 'max']),
      model('claude-haiku-4-5'),
    ] },
    { id: 'gemini', name: 'Google Gemini', protocol: 'gemini-generate', url: 'https://generativelanguage.googleapis.com/v1beta', models: [
      effort('gemini-3.1-flash-lite', geminiFlashEffort, gemini31Limits), effort('gemini-3.5-flash-lite', geminiFlashEffort, { vision: true }),
      effort('gemini-3.1-pro-preview', standardEffort, gemini31Limits),
    ] },
    { id: 'vertex-express', name: 'Google Vertex AI Express', protocol: 'gemini-generate',
      url: 'https://aiplatform.googleapis.com/v1/publishers/google', models: [model('gemini-2.5-flash', { reasoning: true, adjustable: false }, { vision: true })] },
    { id: 'xai', name: 'xAI', protocol: 'openai-responses', url: 'https://api.x.ai/v1', models: [
      effort('grok-4.7', [...standardEffort, 'xhigh'], { vision: true, contextWindow: 500_000 }),
      effort('grok-4.6', [...standardEffort, 'xhigh']), effort('grok-4.3', optionalExtendedEffort),
    ] },
    { id: 'mistral', name: 'Mistral AI', protocol: 'openai-chat', url: 'https://api.mistral.ai/openai/v1', models: [model('mistral-small-latest')] },
    { id: 'cohere', name: 'Cohere', protocol: 'openai-chat', url: 'https://api.cohere.ai/compatibility/v1', models: [
      model('command-a-plus-05-2026', { reasoning: true, modes: ['off', 'on'], fields: { mode: 'reasoning_effort' } }),
    ] },
    { id: 'azure', name: 'Azure OpenAI', protocol: 'openai-chat', urlExample: 'https://your-resource.openai.azure.com/openai/v1', models: [] },
    { id: 'bedrock', name: 'Amazon Bedrock', protocol: 'openai-chat',
      urlExample: 'https://bedrock-runtime.us-east-1.amazonaws.com/openai/v1', models: [] },
    { id: 'openrouter', name: 'OpenRouter', protocol: 'openai-chat', url: 'https://openrouter.ai/api/v1', models: [
      model('~anthropic/claude-sonnet-latest'),
      model('openai/gpt-5.4', { reasoning: true, levels: optionalExtendedEffort, fields: { level: 'reasoning.effort' } }),
    ] },
    { id: 'groq', name: 'Groq', protocol: 'openai-chat', url: 'https://api.groq.com/openai/v1', models: [
      effort('openai/gpt-oss-20b', standardEffort), effort('openai/gpt-oss-120b', standardEffort),
    ] },
    { id: 'together', name: 'Together AI', protocol: 'openai-chat', url: 'https://api.together.ai/v1', models: [model('openai/gpt-oss-120b')] },
    { id: 'fireworks', name: 'Fireworks AI', protocol: 'openai-chat', url: 'https://api.fireworks.ai/inference/v1', models: [
      model('accounts/fireworks/models/glm-5p3-flash'),
    ] },
    { id: 'huggingface', name: 'Hugging Face Inference Providers', protocol: 'openai-chat', url: 'https://router.huggingface.co/v1', models: [
      model('deepseek-ai/DeepSeek-V4-Flash'),
    ] },
    { id: 'vercel', name: 'Vercel AI Gateway', protocol: 'openai-chat', url: 'https://ai-gateway.vercel.sh/v1', models: [model('alibaba/qwen3-coder')] },
    { id: 'cerebras', name: 'Cerebras', protocol: 'openai-chat', url: 'https://api.cerebras.ai/v1', models: [
      effort('gpt-oss-120b', standardEffort), effort('zai-glm-5.3-flash', deepseekEffort),
    ] },
  ],
  local: [
    { id: 'ollama', name: 'Ollama', protocol: 'openai-chat', url: 'http://127.0.0.1:11434/v1', models: [] },
  ],
};

export const providerCatalog: ProviderCatalog = {
  presets: (['domestic', 'international', 'local'] as const).flatMap(group => presets[group].map(preset => ({ ...preset, group }))),
  protocols: protocols.map(id => ({ id, ...protocolDetails[id] })),
};

export function catalogModels(provider: Pick<Provider, 'presetId' | 'protocol' | 'url'>): readonly Model[] {
  const url = apiUrl(provider.url).href.replace(/\/$/u, '');
  const compatible = providerCatalog.presets.filter(item => item.protocol === provider.protocol);
  const preset = compatible.find(item => item.id === provider.presetId)
    ?? compatible.find(item => item.url && apiUrl(item.url).href.replace(/\/$/u, '') === url);
  return preset?.models ?? [];
}

export function modelRequestPath(protocol: Protocol, modelId: string): string {
  return protocolDetails[protocol].requestPath.replace('{model}', () => encodeURIComponent(modelId.replace(/^models\//u, '')));
}
