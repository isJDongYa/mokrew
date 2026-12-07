import type { PromptLanguage } from '@mokrew/contracts/schema';

export function promptLanguage(value: unknown): PromptLanguage {
  return typeof value === 'string' && /^(?!zh(?:-|$))/iu.test(value) && value.trim() ? 'en-US' : 'zh-CN';
}
