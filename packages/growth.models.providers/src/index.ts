import { net } from '@mokrew/contracts/environment-traits';
import type { ModelProviders } from '@mokrew/contracts/model-providers';
import type { Wiring } from '@mokrew/growth';
import { providerCatalog } from './catalog.js';
import { complete } from './model-wire.js';
import { apiUrl, discover, validateSelection } from './providers.js';

export function start(wiring: Wiring): ModelProviders {
  const network = wiring.use(net);
  return {
    catalog: () => providerCatalog,
    normalizeUrl: input => apiUrl(input).href,
    resolveModel: validateSelection,
    discover: (provider, key, signal) => discover(provider, key, network.request, signal),
    request: (provider, key, model, options) => complete(provider, key, model, options, network.request),
  };
}
