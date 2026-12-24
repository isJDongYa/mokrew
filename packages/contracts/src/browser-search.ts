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
import { hasKey } from './field-values.js';
export const browserSearchEngines = {
  google: { name: 'Google', url: 'https://www.google.com/search', query: 'q' },
  bing: { name: 'Bing', url: 'https://www.bing.com/search', query: 'q' },
  baidu: { name: '百度 Baidu', url: 'https://www.baidu.com/s', query: 'wd' },
  duckduckgo: { name: 'DuckDuckGo', url: 'https://duckduckgo.com/', query: 'q' },
} as const;

export type BrowserSearchEngine = keyof typeof browserSearchEngines;

export function browserSearchEngine(value: unknown): BrowserSearchEngine {
  return hasKey(browserSearchEngines, value) ? value : 'google';
}

export function browserSearchUrl(engine: BrowserSearchEngine, text: string): string {
  const provider = browserSearchEngines[engine];
  const url = new URL(provider.url);
  url.searchParams.set(provider.query, text);
  return url.href;
}
