import { obj } from './json-values.js';

export const contextWindowLimits = {
  '256K': 256_000,
  '512K': 512_000,
  '768K': 768_000,
  '1M': 1_000_000,
  'model-default': undefined,
} as const;

export type ContextWindowLimit = keyof typeof contextWindowLimits;

function isContextWindowLimit(value: unknown): value is ContextWindowLimit {
  return typeof value === 'string' && Object.hasOwn(contextWindowLimits, value);
}

export function contextWindowLimit(value: unknown): ContextWindowLimit {
  return isContextWindowLimit(value) ? value : '512K';
}

export function readContextWindowLimit(settings: unknown): ContextWindowLimit {
  return contextWindowLimit(obj(obj(settings).runtime).contextWindowLimit);
}
