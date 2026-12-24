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
