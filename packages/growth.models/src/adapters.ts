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
import { modelAdapter } from '@mokrew/contracts/model-providers';
import type { ModelProviders } from '@mokrew/contracts/model-providers';
import type { Wiring } from '@mokrew/growth';

/** Look up the current Bond on each use. A removed adapter must never
 * fall through to a different protocol with the user's credentials. */
export function withAdapters(wiring: Wiring, base: ModelProviders): ModelProviders {
  const standard = new Set<string>(base.catalog().protocols.map(item => item.id));
  const lookup = (key: string) => standard.has(key) ? base : wiring.select(modelAdapter, key);
  function select(key: string) {
    const provider = lookup(key);
    if (!provider) throw new Error('未启用模型协议 ' + key);
    return provider;
  }
  return {
    catalog() {
      const builtins = base.catalog();
      const presets = [...builtins.presets];
      const protocols = [...builtins.protocols];
      for (const key of wiring.keys(modelAdapter)) {
        if (standard.has(key)) throw new Error('模型协议已存在 ' + key);
        const addition = select(key).catalog();
        if (addition.protocols.length !== 1 || addition.protocols[0]?.id !== key) throw new Error('模型协议与声明不符 ' + key);
        protocols.push(...addition.protocols);
        for (const preset of addition.presets) {
          if (preset.protocol !== key || presets.some(item => item.id === preset.id)) throw new Error('模型预设冲突 ' + preset.id);
          presets.push(preset);
        }
      }
      return { presets, protocols };
    },
    normalizeUrl: (url, key) => (key ? select(key) : base).normalizeUrl(url),
    catalogModels: provider => lookup(provider.protocol)?.catalogModels(provider) ?? [],
    resolveModel: (provider, selection) => select(provider.protocol).resolveModel(provider, selection),
    requestBudget: (provider, model, thinking, request) => select(provider.protocol).requestBudget(provider, model, thinking, request),
    request: (provider, key, model, options) => select(provider.protocol).request(provider, key, model, options),
  };
}
