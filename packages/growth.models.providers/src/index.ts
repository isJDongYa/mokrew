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
