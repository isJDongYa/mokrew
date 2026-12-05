import { trait } from '@mokrew/trait';
import type { ContextOptions, Model, ModelReply, ModelSelection, Protocol, Provider } from './schema.js';

export type ProviderEndpoint = Pick<Provider, 'url' | 'protocol'>;
export type ProviderModels = ProviderEndpoint & Pick<Provider, 'models' | 'manualModels'>;

export interface ProviderPreset {
  id: string;
  name: string;
  group: 'domestic' | 'international' | 'local';
  protocol: Protocol;
  url?: string;
  urlExample?: string;
  modelIds: readonly string[];
}

export interface ProviderCatalog {
  presets: readonly ProviderPreset[];
  protocols: readonly { id: Protocol; name: string }[];
}

export interface ModelProviders {
  catalog(): ProviderCatalog;
  normalizeUrl(input: string): string;
  resolveModel(provider: ProviderModels, selection: ModelSelection): Model;
  discover(provider: ProviderEndpoint, key?: string, signal?: AbortSignal): Promise<Model[]>;
  request(provider: ProviderEndpoint, key: string | undefined, model: Model, options: ContextOptions): Promise<ModelReply>;
}

export const modelProviders = trait<ModelProviders>('mokrew.model.providers', 'mixed',
  'catalog', 'normalizeUrl', 'resolveModel', 'discover', 'request');
