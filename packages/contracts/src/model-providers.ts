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
import { trait } from '@mokrew/trait';
import { DiagnosticError } from './diagnostics.js';
import type { ContextOptions, Model, ModelReply, ModelSelection, Protocol, Provider, Thinking, Usage } from './schema.js';

export type ProviderEndpoint = Pick<Provider, 'url' | 'protocol'>;
export type ProviderModels = ProviderEndpoint & Pick<Provider, 'models' | 'manualModels'>;

export interface CustomModelConfig extends Pick<Model, 'contextWindow' | 'inputLimit' | 'outputLimit' | 'media' | 'vision'> {
  id: string;
  levels: string[];
}

export type ModelBudgetRequest = (
  | { outputTokens?: number; summaryTokens?: never; adaptiveThinkingTokens?: never }
  | { summaryTokens: number; outputTokens?: never; adaptiveThinkingTokens?: number }
) & { inputTokens?: number; windowLimit?: number };

export interface ModelRequestBudget {
  inputBudget: number;
  outputBudget: number;
}

export class ModelLimitError extends DiagnosticError {
  constructor(readonly limit: 'context' | 'output' | 'length', message: string, readonly usage?: Usage) {
    super(limit === 'context' ? 'context-budget' : 'model-output-budget', message);
  }
}

export interface ProviderPreset {
  id: string;
  name: string;
  group: 'domestic' | 'international' | 'local';
  protocol: Protocol;
  url?: string;
  urlExample?: string;
  models: readonly Model[];
}

export interface ProviderCatalog {
  presets: readonly ProviderPreset[];
  protocols: readonly { id: Protocol; name: string; requestPath: string }[];
}

export interface ModelProviders {
  catalog(): ProviderCatalog;
  normalizeUrl(input: string, protocol?: string): string;
  resolveModel(provider: ProviderModels, selection: ModelSelection): Model;
  catalogModels(provider: ProviderEndpoint & Pick<Provider, 'presetId'>): readonly Model[];
  requestBudget(provider: ProviderEndpoint, model: Model, thinking?: Thinking, request?: ModelBudgetRequest): ModelRequestBudget;
  request(provider: ProviderEndpoint, key: string | undefined, model: Model, options: ContextOptions): Promise<ModelReply>;
}

/** Optional keyed implementations serve one additional protocol each. */
export const modelAdapter = trait<ModelProviders>('mokrew.model.adapter', 'mixed',
  'catalog', 'normalizeUrl', 'catalogModels', 'resolveModel', 'requestBudget', 'request');

export const modelProviders = trait<ModelProviders>('mokrew.model.providers', 'mixed',
  'catalog', 'normalizeUrl', 'catalogModels', 'resolveModel', 'requestBudget', 'request');
