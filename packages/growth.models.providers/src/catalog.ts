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
// These limits describe each serving endpoint. models.dev supplies provider-specific
// limits when the public model card doesn't give exact token counts.
const gptLongLimits = { contextWindow: 1_050_000, inputLimit: 922_000, outputLimit: 128_000 };
const gpt400KLimits = { contextWindow: 400_000, inputLimit: 272_000, outputLimit: 128_000 };
const gpt41Limits = { contextWindow: 1_047_576, outputLimit: 32_768, vision: true };
// GenerateContent uses the model's output_token_limit as the default.
const geminiLimits = { media: { audioInput: true, videoInput: true, videoAudio: true }, inputLimit: 1_048_576, outputLimit: 65_536, defaultOutputTokens: 65_536, vision: true };
const deepseekLimits = { contextWindow: 1_048_576, outputLimit: 393_216, defaultOutputTokens: 65_536 };
const deepseekThinking: ThinkingCapability = { reasoning: true, adjustable: true, levels: ['none', ...deepseekEffort],
  outputTokensByLevel: { none: 8_192, max: 131_072 } };
const glm53Limits = { contextWindow: 1_000_000, outputLimit: 131_072, defaultOutputTokens: 65_536 };
const claudeLongLimits = { contextWindow: 1_000_000, outputLimit: 128_000 };
const mimo26Limits = { contextWindow: 1_048_576, outputLimit: 131_072 };
const groqGptOssLimits = { contextWindow: 131_072, outputLimit: 65_536 };
const qwen38Limits = { contextWindow: 1_000_000, inputLimit: 991_808, outputLimit: 131_072, defaultOutputTokens: 131_072,
  chatOutputLimitField: 'max_completion_tokens' } as const;
const qwen38Thinking: ThinkingCapability = { reasoning: true, adjustable: true, levels: ['none', 'low', 'medium', 'xhigh'],
  fields: { mode: 'enable_thinking' }, limitsByLevel: { default: { inputLimit: 983_616 }, none: { outputLimit: 131_072 } } };
const qwenModels = [
  model('qwen4-max', { ...qwen38Thinking, levels: ['none', 'low', 'high', 'xhigh'],
    outputTokensByLevel: { none: 131_072 } }, { ...qwen38Limits, outputLimit: 262_144, defaultOutputTokens: 262_144 }),
  model('qwen3.8-flash', qwen38Thinking, qwen38Limits),
  model('qwen3.8-max', qwen38Thinking, qwen38Limits),
];

// Each preset defines the service's API and the local model list for that API.
// Endpoints with user-defined deployment names use an empty model list.
const presets: Record<ProviderPreset['group'], readonly Omit<ProviderPreset, 'group'>[]> = {
  domestic: [
    { id: 'deepseek', name: 'DeepSeek', protocol: 'openai-chat', url: 'https://api.deepseek.com', models: [
      model('deepseek-flash', deepseekThinking, { ...deepseekLimits, vision: true }),
      model('deepseek-v4-pro', deepseekThinking, { ...deepseekLimits, vision: false }),
    ] },
    { id: 'kimi', name: 'Kimi（月之暗面）', protocol: 'openai-chat', url: 'https://api.moonshot.cn/v1', models: [
      effort('kimi-k3', deepseekEffort, { contextWindow: 1_048_576, outputLimit: 1_048_576, defaultOutputTokens: 131_072 }),
      model('kimi-k2.6', { reasoning: true, modes: ['off', 'on'] }, { contextWindow: 262_144, outputLimit: 262_144 }),
    ] },
    { id: 'glm', name: '智谱 GLM', protocol: 'openai-chat', url: 'https://open.bigmodel.cn/api/paas/v4', models: [
      model('glm-5.3', { reasoning: true, modes: ['off', 'on'] }, glm53Limits),
      model('glm-5.3-flash', { reasoning: true, modes: ['off', 'on'] }, glm53Limits),
    ] },
    { id: 'minimax', name: 'MiniMax', protocol: 'anthropic-messages', url: 'https://api.minimaxi.com/anthropic/v1', models: [
      model('MiniMax-M4', { reasoning: true, adjustable: false }, { contextWindow: 1_000_000, outputLimit: 262_144 }),
      model('MiniMax-M3', { reasoning: true, adjustable: false }, { contextWindow: 1_000_000, outputLimit: 524_288 }),
      model('MiniMax-M3.1-Flash', { reasoning: true, adjustable: false }, { contextWindow: 1_000_000, outputLimit: 524_288 }),
    ] },
    { id: 'qwen', name: '阿里云百炼（通义千问）', protocol: 'openai-chat', url: 'https://dashscope.aliyuncs.com/compatible-mode/v1', models: qwenModels },
    { id: 'qwen-token-plan', name: '阿里云百炼 Token Plan', protocol: 'openai-chat',
      url: 'https://token-plan.cn-beijing.maas.aliyuncs.com/compatible-mode/v1', models: qwenModels },
    { id: 'ark', name: '火山方舟（豆包）', protocol: 'openai-chat', url: 'https://ark.cn-beijing.volces.com/api/v3', models: [] },
    { id: 'baidu', name: '百度智能云千帆', protocol: 'openai-chat', url: 'https://qianfan.baidubce.com/v2', models: [
      model('ernie-4.5-turbo-128k', undefined, { contextWindow: 128_000, inputLimit: 123_000, outputLimit: 12_288 }),
    ] },
    { id: 'tencent', name: '腾讯云 TokenHub', protocol: 'openai-chat', url: 'https://tokenhub.tencentmaas.com/v1', models: [
      model('hy4', undefined, { contextWindow: 1_048_576, inputLimit: 983_040, outputLimit: 65_536 }),
    ] },
    { id: 'huaweicloud', name: '华为云 MaaS', protocol: 'openai-chat', url: 'https://api.modelarts-maas.com/openai/v1', models: [] },
    { id: 'siliconflow', name: '硅基流动', protocol: 'openai-chat', url: 'https://api.siliconflow.cn/v1', models: [
      model('Qwen/Qwen3-8B', { reasoning: true, modes: ['off', 'on'], fields: { mode: 'enable_thinking' },
        budget: { min: 128, max: 32_768 }, budgetOutsideOutput: true }, { contextWindow: 131_000 }),
    ] },
    { id: 'stepfun', name: '阶跃星辰', protocol: 'openai-chat', url: 'https://api.stepfun.com/v1', models: [
      effort('step-5-preview', standardEffort, { vision: true, contextWindow: 1_000_000, outputLimit: 65_536 }),
    ] },
    { id: 'mimo', name: '小米 MiMo', protocol: 'openai-chat', url: 'https://api.xiaomimimo.com/v1', models: [
      model('mimo-v2.6-flash', undefined, mimo26Limits), model('mimo-v2.6-pro', undefined, mimo26Limits),
    ] },
    { id: 'spark', name: '讯飞星火', protocol: 'openai-chat', url: 'https://spark-api-open.xf-yun.com/v1', models: [
      model('generalv3.5', undefined, { inputLimit: 8192, outputLimit: 8192, defaultOutputTokens: 4096 }),
    ] },
  ],
  international: [
    { id: 'openai', name: 'OpenAI', protocol: 'openai-responses', url: 'https://api.openai.com/v1', models: [
      effort('gpt-6.2-sol', maxEffort, { ...gptLongLimits, label: 'GPT-6.2 Sol', vision: true }),
      effort('gpt-6.2-astra', maxEffort, { ...gptLongLimits, label: 'GPT-6.2 Astra', vision: true }),
      effort('gpt-6.1-sol', maxEffort, gptLongLimits), effort('gpt-6.1-terra', optionalMaxEffort, gptLongLimits),
      effort('gpt-6-astra', maxEffort, gptLongLimits), effort('gpt-6-sol', optionalMaxEffort, gptLongLimits),
      effort('gpt-6-luna', optionalMaxEffort, gptLongLimits), effort('gpt-5.6', optionalMaxEffort, gptLongLimits),
      effort('gpt-5.6-sol', optionalMaxEffort, gptLongLimits), effort('gpt-5.6-terra', optionalMaxEffort, gptLongLimits),
      effort('gpt-5.6-luna', optionalMaxEffort, gptLongLimits), effort('gpt-5.5', optionalExtendedEffort, gptLongLimits),
      effort('gpt-5.4', optionalExtendedEffort, gptLongLimits), effort('gpt-5.4-mini', optionalExtendedEffort, gpt400KLimits),
      effort('gpt-5.4-nano', optionalExtendedEffort, gpt400KLimits), effort('gpt-5.2', optionalExtendedEffort, gpt400KLimits),
      effort('gpt-5.1', ['none', ...standardEffort], gpt400KLimits), effort('gpt-5', ['minimal', ...standardEffort], gpt400KLimits),
      model('gpt-4.1-mini', undefined, gpt41Limits), model('gpt-4.1', undefined, gpt41Limits),
    ] },
    { id: 'anthropic', name: 'Anthropic', protocol: 'anthropic-messages', url: 'https://api.anthropic.com/v1', models: [
      effort('claude-sonnet-5-5', maxEffort, { ...claudeLongLimits, vision: true }),
      effort('claude-opus-5-5', maxEffort, { ...claudeLongLimits, vision: true }),
      effort('claude-haiku-5-5', maxEffort, { ...claudeLongLimits, vision: true }),
      effort('claude-sonnet-5', maxEffort, claudeLongLimits), effort('claude-opus-5', maxEffort, claudeLongLimits),
      effort('claude-opus-4-8', maxEffort, claudeLongLimits), effort('claude-opus-4-7', maxEffort, claudeLongLimits),
      effort('claude-opus-4-6', [...standardEffort, 'max'], claudeLongLimits),
      effort('claude-sonnet-4-6', [...standardEffort, 'max'], claudeLongLimits),
      model('claude-haiku-4-5', undefined, { contextWindow: 200_000, outputLimit: 64_000 }),
    ] },
    { id: 'gemini', name: 'Google Gemini', protocol: 'gemini-generate', url: 'https://generativelanguage.googleapis.com/v1beta', models: [
      effort('gemini-3.1-flash-lite', geminiFlashEffort, geminiLimits), effort('gemini-3.5-flash-lite', geminiFlashEffort, geminiLimits),
      effort('gemini-3.1-pro-preview', standardEffort, geminiLimits),
    ] },
    { id: 'vertex-express', name: 'Google Vertex AI Express', protocol: 'gemini-generate',
      url: 'https://aiplatform.googleapis.com/v1/publishers/google', models: [model('gemini-2.5-flash', { reasoning: true, adjustable: false }, geminiLimits)] },
    { id: 'xai', name: 'xAI', protocol: 'openai-responses', url: 'https://api.x.ai/v1', models: [
      effort('grok-4.7', [...standardEffort, 'xhigh'], { vision: true, contextWindow: 500_000 }),
      effort('grok-4.6', [...standardEffort, 'xhigh'], { contextWindow: 500_000 }),
      effort('grok-4.3', optionalExtendedEffort, { contextWindow: 1_000_000, outputLimit: 30_000 }),
    ] },
    { id: 'mistral', name: 'Mistral AI', protocol: 'openai-chat', url: 'https://api.mistral.ai/openai/v1', models: [
      model('mistral-small-latest', undefined, { contextWindow: 262_144, outputLimit: 256_000 }),
    ] },
    { id: 'cohere', name: 'Cohere', protocol: 'openai-chat', url: 'https://api.cohere.ai/compatibility/v1', models: [
      model('command-a-plus-05-2026', { reasoning: true, modes: ['off', 'on'], fields: { mode: 'reasoning_effort' } },
        { contextWindow: 128_000, outputLimit: 64_000 }),
    ] },
    { id: 'azure', name: 'Azure OpenAI', protocol: 'openai-chat', urlExample: 'https://your-resource.openai.azure.com/openai/v1', models: [] },
    { id: 'bedrock', name: 'Amazon Bedrock', protocol: 'openai-chat',
      urlExample: 'https://bedrock-runtime.us-east-1.amazonaws.com/openai/v1', models: [] },
    { id: 'openrouter', name: 'OpenRouter', protocol: 'openai-chat', url: 'https://openrouter.ai/api/v1', models: [
      model('~anthropic/claude-sonnet-latest', undefined, claudeLongLimits),
      model('openai/gpt-5.4', { reasoning: true, levels: optionalExtendedEffort, fields: { level: 'reasoning.effort' } }, gptLongLimits),
    ] },
    { id: 'groq', name: 'Groq', protocol: 'openai-chat', url: 'https://api.groq.com/openai/v1', models: [
      effort('openai/gpt-oss-20b', standardEffort, groqGptOssLimits), effort('openai/gpt-oss-120b', standardEffort, groqGptOssLimits),
    ] },
    { id: 'together', name: 'Together AI', protocol: 'openai-chat', url: 'https://api.together.ai/v1', models: [
      model('openai/gpt-oss-120b', undefined, { contextWindow: 131_072, outputLimit: 131_072 }),
    ] },
    { id: 'fireworks', name: 'Fireworks AI', protocol: 'openai-chat', url: 'https://api.fireworks.ai/inference/v1', models: [
      model('accounts/fireworks/models/glm-5p3-flash', undefined, { contextWindow: 1_048_573, outputLimit: 131_072 }),
    ] },
    { id: 'huggingface', name: 'Hugging Face Inference Providers', protocol: 'openai-chat', url: 'https://router.huggingface.co/v1', models: [
      model('deepseek-ai/DeepSeek-V4-Flash', undefined, { contextWindow: 1_048_576, outputLimit: 384_000 }),
    ] },
    { id: 'vercel', name: 'Vercel AI Gateway', protocol: 'openai-chat', url: 'https://ai-gateway.vercel.sh/v1', models: [
      model('alibaba/qwen3-coder', undefined, { contextWindow: 262_144, outputLimit: 32_768 }),
    ] },
    { id: 'cerebras', name: 'Cerebras', protocol: 'openai-chat', url: 'https://api.cerebras.ai/v1', models: [
      effort('gpt-oss-120b', standardEffort, { contextWindow: 131_072, outputLimit: 40_960 }),
      // Cerebras documents effort controls for this deployment but doesn't publish fixed token limits.
      effort('zai-glm-5.3-flash', deepseekEffort),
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
