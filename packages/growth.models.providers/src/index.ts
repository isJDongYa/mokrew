import { net } from '@mokrew/contracts/environment-traits';
import type { ModelProviders } from '@mokrew/contracts/model-providers';
import type { Wiring } from '@mokrew/growth';
import { catalogModels, providerCatalog } from './catalog.js';
import { complete, requestBudget } from './model-wire.js';
import { apiUrl, validateSelection } from './providers.js';

export function start(wiring: Wiring): ModelProviders {
  const network = wiring.use(net);
  return {
    catalog: () => providerCatalog,
    normalizeUrl: input => apiUrl(input).href,
    catalogModels,
    resolveModel: validateSelection,
    requestBudget,
    request: (provider, key, model, options) => complete(provider, key, model, options, network.request),
  };
}
