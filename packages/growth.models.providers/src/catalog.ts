import type { ProviderCatalog, ProviderPreset } from '@mokrew/contracts/model-providers';
import { protocols } from '@mokrew/contracts/schema';
import type { Protocol } from '@mokrew/contracts/schema';

const protocolNames: Record<Protocol, string> = {
  'openai-responses': 'OpenAI Responses',
  'openai-chat': 'OpenAI Chat Completions',
  'anthropic-messages': 'Anthropic Messages',
  'gemini-generate': 'Gemini GenerateContent',
};

const presets: Record<ProviderPreset['group'], readonly Omit<ProviderPreset, 'group'>[]> = {
  domestic: [
    { id: 'deepseek', name: 'DeepSeek', protocol: 'openai-chat', url: 'https://api.deepseek.com',
      modelIds: ['deepseek-flash', 'deepseek-v4-pro'] },
    { id: 'kimi', name: 'Kimi（月之暗面）', protocol: 'openai-chat', url: 'https://api.moonshot.cn/v1',
      modelIds: ['kimi-k3', 'kimi-k2.6'] },
    { id: 'glm', name: '智谱 GLM', protocol: 'openai-chat', url: 'https://open.bigmodel.cn/api/paas/v4',
      modelIds: ['glm-5.3', 'glm-5.3-flash'] },
    { id: 'minimax', name: 'MiniMax', protocol: 'anthropic-messages', url: 'https://api.minimaxi.com/anthropic/v1',
      modelIds: ['MiniMax-M4', 'MiniMax-M3'] },
    { id: 'qwen', name: '阿里云百炼（通义千问）', protocol: 'openai-chat', url: 'https://dashscope.aliyuncs.com/compatible-mode/v1',
      modelIds: ['qwen3.8-flash', 'qwen3.8-max'] },
    { id: 'qwen-token-plan', name: '阿里云百炼 Token Plan', protocol: 'openai-chat',
      url: 'https://token-plan.cn-beijing.maas.aliyuncs.com/compatible-mode/v1', modelIds: ['qwen3.8-max'] },
    { id: 'ark', name: '火山方舟（豆包）', protocol: 'openai-chat', url: 'https://ark.cn-beijing.volces.com/api/v3', modelIds: [] },
    { id: 'baidu', name: '百度智能云千帆', protocol: 'openai-chat', url: 'https://qianfan.baidubce.com/v2', modelIds: ['ernie-4.5-turbo-128k'] },
    { id: 'tencent', name: '腾讯云 TokenHub', protocol: 'openai-chat', url: 'https://tokenhub.tencentmaas.com/v1', modelIds: ['hy4'] },
    { id: 'huaweicloud', name: '华为云 MaaS', protocol: 'openai-chat', url: 'https://api.modelarts-maas.com/openai/v1', modelIds: [] },
    { id: 'siliconflow', name: '硅基流动', protocol: 'openai-chat', url: 'https://api.siliconflow.cn/v1',
      modelIds: ['Qwen/Qwen3-8B'] },
    { id: 'stepfun', name: '阶跃星辰', protocol: 'openai-chat', url: 'https://api.stepfun.com/v1', modelIds: [] },
    { id: 'mimo', name: '小米 MiMo', protocol: 'openai-chat', url: 'https://api.xiaomimimo.com/v1',
      modelIds: ['mimo-v2.6-flash', 'mimo-v2.6-pro'] },
    { id: 'spark', name: '讯飞星火', protocol: 'openai-chat', url: 'https://spark-api-open.xf-yun.com/v1', modelIds: ['generalv3.5'] },
  ],
  international: [
    { id: 'openai', name: 'OpenAI', protocol: 'openai-responses', url: 'https://api.openai.com/v1', modelIds: ['gpt-4.1-mini', 'gpt-4.1'] },
    { id: 'anthropic', name: 'Anthropic', protocol: 'anthropic-messages', url: 'https://api.anthropic.com/v1',
      modelIds: ['claude-sonnet-4-6', 'claude-haiku-4-5'] },
    { id: 'gemini', name: 'Google Gemini', protocol: 'gemini-generate', url: 'https://generativelanguage.googleapis.com/v1beta',
      modelIds: ['gemini-3.1-flash-lite'] },
    { id: 'vertex-express', name: 'Google Vertex AI Express', protocol: 'gemini-generate',
      url: 'https://aiplatform.googleapis.com/v1/publishers/google', modelIds: ['gemini-2.5-flash'] },
    { id: 'xai', name: 'xAI', protocol: 'openai-responses', url: 'https://api.x.ai/v1', modelIds: ['grok-4.3'] },
    { id: 'mistral', name: 'Mistral AI', protocol: 'openai-chat', url: 'https://api.mistral.ai/openai/v1',
      modelIds: ['mistral-small-latest'] },
    { id: 'cohere', name: 'Cohere', protocol: 'openai-chat', url: 'https://api.cohere.ai/compatibility/v1',
      modelIds: ['command-a-plus-05-2026'] },
    { id: 'azure', name: 'Azure OpenAI', protocol: 'openai-chat', urlExample: 'https://your-resource.openai.azure.com/openai/v1', modelIds: [] },
    { id: 'bedrock', name: 'Amazon Bedrock', protocol: 'openai-chat',
      urlExample: 'https://bedrock-runtime.us-east-1.amazonaws.com/openai/v1', modelIds: [] },
    { id: 'openrouter', name: 'OpenRouter', protocol: 'openai-chat', url: 'https://openrouter.ai/api/v1',
      modelIds: ['~anthropic/claude-sonnet-latest'] },
    { id: 'groq', name: 'Groq', protocol: 'openai-chat', url: 'https://api.groq.com/openai/v1', modelIds: ['openai/gpt-oss-20b'] },
    { id: 'together', name: 'Together AI', protocol: 'openai-chat', url: 'https://api.together.ai/v1', modelIds: ['openai/gpt-oss-120b'] },
    { id: 'fireworks', name: 'Fireworks AI', protocol: 'openai-chat', url: 'https://api.fireworks.ai/inference/v1',
      modelIds: ['accounts/fireworks/models/glm-5p3-flash'] },
    { id: 'huggingface', name: 'Hugging Face Inference Providers', protocol: 'openai-chat', url: 'https://router.huggingface.co/v1',
      modelIds: ['deepseek-ai/DeepSeek-V4-Flash'] },
    { id: 'vercel', name: 'Vercel AI Gateway', protocol: 'openai-chat', url: 'https://ai-gateway.vercel.sh/v1',
      modelIds: ['alibaba/qwen3-coder'] },
    { id: 'cerebras', name: 'Cerebras', protocol: 'openai-chat', url: 'https://api.cerebras.ai/v1', modelIds: ['gpt-oss-120b'] },
  ],
  local: [
    { id: 'ollama', name: 'Ollama', protocol: 'openai-chat', url: 'http://127.0.0.1:11434/v1', modelIds: [] },
  ],
};

export const providerCatalog: ProviderCatalog = {
  presets: (['domestic', 'international', 'local'] as const).flatMap(group => presets[group].map(preset => ({ ...preset, group }))),
  protocols: protocols.map(id => ({ id, name: protocolNames[id] })),
};
