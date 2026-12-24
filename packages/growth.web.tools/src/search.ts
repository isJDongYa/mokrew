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
import { omitUndefined } from '@mokrew/contracts/field-values';
import { browserSearchUrl, type BrowserSearchEngine } from '@mokrew/contracts/browser-search';
import { decodeJson, obj } from '@mokrew/contracts/json-values';
import { parse, type DefaultTreeAdapterTypes as HTML } from 'parse5';
import { attribute, elements, searchHits, text, webUrl, type SearchHit } from './content.js';

export const searchPeriods = {
  day: { days: 1, code: 'd', bing: 'ez1', baidu: '21' },
  week: { days: 7, code: 'w', bing: 'ez2', baidu: '22' },
  month: { days: 31, code: 'm', bing: 'ez3', baidu: '23' },
  year: { days: 366, code: 'y', bing: 'ez5', baidu: '24' },
} as const;
export type SearchPeriod = keyof typeof searchPeriods;
const day = 86400000;

export function searchAddress(engine: BrowserSearchEngine, query: string, site: string | undefined,
  period: SearchPeriod | undefined, now: number): URL {
  const words = site ? query + ' site:' + site : query;
  const range = period && searchPeriods[period];
  if (engine === 'baidu') {
    const url = new URL('https://m.baidu.com/s');
    url.searchParams.set('word', words);
    if (range) {
      const since = Math.floor((now - range.days * day) / 1000);
      url.searchParams.set('gpc', `stf=${since},${Math.floor(now / 1000)}|stftype=1`);
      url.searchParams.set('timefactor', range.baidu);
    }
    return url;
  }
  const url = new URL(browserSearchUrl(engine, words));
  if (engine === 'duckduckgo') {
    url.hostname = 'html.duckduckgo.com';
    url.pathname = '/html/';
    if (range) url.searchParams.set('df', range.code);
  } else if (engine === 'bing') {
    url.searchParams.set('format', 'rss');
    if (range) url.searchParams.set('filters', `ex1:"${range.bing}"`);
  } else {
    url.searchParams.set('udm', '14');
    if (range) url.searchParams.set('tbs', 'qdr:' + range.code);
  }
  return url;
}

type Element = HTML.Element;
type Candidate = { title: Element; href?: string; snippet?: Element; date?: string };
const hasClass = (node: Element, name: string) => attribute(node, 'class')?.split(/\s+/u).includes(name) === true;
type Match = (node: Element) => boolean;

function find(node: Element, match: Match) {
  for (const child of elements(node)) if (match(child)) return child;
  return undefined;
}

function closest(node: Element, match: Match) {
  let parent = node.parentNode;
  while (parent && 'tagName' in parent) {
    if (match(parent)) return parent;
    parent = parent.parentNode;
  }
  return undefined;
}

function google(title: Element): Candidate | undefined {
  if (title.tagName !== 'h3' && !hasClass(title, 'vvjwJb')) return;
  const link = closest(title, node => node.tagName === 'a');
  if (!link) return;
  const card = closest(link, node => hasClass(node, 'tF2Cxc') || hasClass(node, 'MjjYud') || hasClass(node, 'Gx5Zad'));
  const snippet = card && find(card, node => hasClass(node, 'VwiC3b') || hasClass(node, 's3v9rd'));
  const date = card && find(card, node => node.tagName === 'time' && attribute(node, 'datetime') !== undefined);
  return omitUndefined({ title, href: attribute(link, 'href'), snippet, date: date && attribute(date, 'datetime') });
}

function duckDuckGo(title: Element): Candidate | undefined {
  if (title.tagName !== 'a' || !hasClass(title, 'result__a')) return;
  const card = closest(title, node => hasClass(node, 'result'));
  return omitUndefined({ title, href: attribute(title, 'href'), snippet: card && find(card, node => hasClass(node, 'result__snippet')) });
}

function baiduSource(card: Element): string | undefined {
  const clickInfo = attribute(card, 'data-click-info');
  if (!clickInfo) return;
  try {
    const extra = decodeJson(clickInfo,obj).extra;
    const url = (typeof extra === 'string' ? decodeJson(extra,obj) : obj(extra)).url;
    if (typeof url !== 'string') return;
    // Baidu mobile can escape the publisher URL twice inside the card metadata.
    let source = url;
    for (let pass = 0; pass < 2 && !/^https?:\/\//iu.test(source); pass += 1) source = decodeURIComponent(source);
    return webUrl(source).href;
  } catch { return undefined }
}

function baidu(title: Element): Candidate | undefined {
  if (title.tagName !== 'h3') return;
  const card = closest(title, node => node.tagName === 'article' && attribute(node, 'rl-link-href') !== undefined);
  if (!card) return;
  const snippet = find(card, node => attribute(node, 'data-module') === 'abstract');
  return omitUndefined({ title, href: baiduSource(card) ?? attribute(card, 'rl-link-href'), snippet });
}

function sourceLink(engine: BrowserSearchEngine, href: string, base: URL): URL | undefined {
  try {
    const url = webUrl(href, base);
    if (engine === 'google' && url.hostname === base.hostname && url.pathname === '/url') {
      return webUrl(url.searchParams.get('url') ?? url.searchParams.get('q') ?? '');
    }
    if (engine === 'duckduckgo' && /^(?:[^.]+\.)?duckduckgo\.com$/u.test(url.hostname) && url.pathname === '/l/') {
      return webUrl(url.searchParams.get('uddg') ?? '');
    }
    return url;
  } catch { return undefined }
}

function htmlSearchHits(engine: Exclude<BrowserSearchEngine, 'bing'>, source: string, base: URL): SearchHit[] {
  const parseResult = { google, duckduckgo: duckDuckGo, baidu }[engine];
  const results = new Map<string, SearchHit>();
  let hasResultsPage = false;
  for (const node of elements(parse(source))) {
    const id = attribute(node, 'id') ?? '';
    if (id === 'challenge-form' || id === 'captcha-form') {
      throw new Error('搜索引擎要求完成验证');
    }
    if (['search', 'rso', 'topstuff', 'links', 'results'].includes(id) || hasClass(node, 'se-noresult')) {
      hasResultsPage = true;
    }
    const candidate = parseResult(node);
    if (!candidate?.href) continue;
    const url = sourceLink(engine, candidate.href, base);
    const title = text(candidate.title);
    if (!url || !title || results.has(url.href)) continue;
    const date = Date.parse(candidate.date ?? '');
    results.set(url.href, { title, url: url.href, summary: candidate.snippet ? text(candidate.snippet) : '',
      ...((Number.isFinite(date)) && { date: new Date(date).toISOString() }) });
  }
  if (!results.size && !hasResultsPage) {
    if (engine === 'google' && source.includes('/httpservice/retry/enablejs')) throw new Error('该结果页要求 JavaScript');
    throw new Error('搜索引擎未返回可读取的结果页');
  }
  return [...results.values()];
}

export function searchResults(engine: BrowserSearchEngine, source: string, base: URL, site: string | undefined,
  period: SearchPeriod | undefined, now: number): SearchHit[] {
  if (engine === 'bing') {
    if (!/<rss\b/iu.test(source)) throw new Error('搜索引擎未返回可读取的结果页');
    const since = period === undefined ? undefined : now - searchPeriods[period].days * day;
    return searchHits(source, site).filter(hit => since === undefined || (hit.date !== undefined && Date.parse(hit.date) >= since));
  }
  return htmlSearchHits(engine, source, base).filter(hit => {
    if (!site) return true;
    const { hostname } = new URL(hit.url);
    return hostname === site || hostname.endsWith('.' + site);
  });
}
