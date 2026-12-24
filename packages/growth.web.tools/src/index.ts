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
import { hasKey, isList } from '@mokrew/contracts/field-values';
import { browserSearchEngine, browserSearchEngines } from '@mokrew/contracts/browser-search';
import { settings, toolkit } from '@mokrew/contracts/domain';
import { net } from '@mokrew/contracts/environment-traits';
import type { NetworkEnvironment } from '@mokrew/contracts/environment';
import { obj } from '@mokrew/contracts/json-values';
import { errorText, optionalString, string } from '@mokrew/contracts/schema';
import { tool } from '@mokrew/contracts/tool';
import type { Wiring } from '@mokrew/growth';
import { pageContent, webUrl } from './content.js';
import { searchAddress, searchPeriods, searchResults } from './search.js';

const text = { type: 'string' };
const maximumBytes = 8 * 1024 * 1024;

async function request(network: NetworkEnvironment, url: URL, signal: AbortSignal, accept: string) {
  const deadline = AbortSignal.any([signal, AbortSignal.timeout(20_000)]);
  for (let redirects = 0; ; redirects += 1) {
    const response = await network.request(url, { signal: deadline, redirect: 'manual', headers: { accept } });
    const location = response.headers.get('location');
    if (location && [301, 302, 303, 307, 308].includes(response.status)) {
      await response.body?.cancel();
      if (redirects >= 5) throw new Error('网页重定向超过限制');
      url = webUrl(location, url);
      continue;
    }
    if (!response.ok) {
      await response.body?.cancel();
      throw new Error('网页请求失败 HTTP ' + response.status);
    }
    return { url, response };
  }
}

async function body(response: Response): Promise<string> {
  const reader = response.body?.getReader();
  if (!reader) return '';
  const parts: Uint8Array[] = [];
  let total = 0;
  try {
    for (;;) {
      const { done, value } = await reader.read();
      if (done) break;
      total += value.length;
      if (total > maximumBytes) throw new Error('网页超过 8 MiB 读取上限');
      parts.push(value);
    }
  } finally { await reader.cancel().catch(() => {}); reader.releaseLock(); }
  const bytes = Buffer.concat(parts, total);
  const charset = /charset\s*=\s*["']?([\w-]+)/iu.exec(response.headers.get('content-type') ?? '')?.[1] ??
    /<meta\b[^>]*charset\s*=\s*["']?([\w-]+)/iu.exec(bytes.subarray(0, 1024).toString('ascii'))?.[1];
  try { return new TextDecoder(charset || 'utf-8').decode(bytes); }
  catch { return bytes.toString('utf8'); }
}

export function start(wiring: Wiring) {
  const tools = wiring.use(toolkit);
  const preferences = wiring.use(settings);
  const network = wiring.use(net);
  tools.register(tool('web_search', '使用 Mokrew 设置中的搜索引擎搜索公开网页，返回标题、摘要和来源网址。', {
    query: text, site: text, period: { ...text, enum: Object.keys(searchPeriods) }, limit: { type: 'integer', minimum: 1, maximum: 20 },
  }, ['query'], (args, context) => {
    const query = string(args.query, '搜索关键词');
    const domain = optionalString(args.site, '站点');
    const site = domain ? webUrl('https://' + domain).hostname : undefined;
    if (domain && !/^[\p{L}\d.-]+$/u.test(domain)) throw new Error('站点须为域名');
    const period = args.period;
    const limit = Number(args.limit ?? 10);
    if (!Number.isInteger(limit) || limit < 1 || limit > 20) throw new Error('结果数必须在 1 到 20 之间');
    if (period !== undefined && !hasKey(searchPeriods, period)) throw new Error('搜索时间范围无效');
    return tools.plan(context, true, async () => {
      const current = obj(obj(preferences.snapshot().settings).runtime);
      const engine = browserSearchEngine(current.browserSearchEngine);
      const now = Date.now();
      const address = searchAddress(engine, query, site, period, now);
      try {
        const accept = engine === 'bing' ? 'application/rss+xml,application/xml' : 'text/html,application/xhtml+xml';
        const { response, url } = await request(network, address, context.signal, accept);
        const results = searchResults(engine, await body(response), url, site, period, now).slice(0, limit);
        const value = { engine, results };
        return { ok: true, value, text: JSON.stringify(value) };
      } catch (error) {
        context.signal.throwIfAborted();
        throw new Error(browserSearchEngines[engine].name + ' 搜索失败。' + errorText(error), { cause: error });
      }
    });
  }, true));
  tools.register(tool('web_read', '抓取已知网址并提取正文和链接。长内容使用返回的资源引用继续读取。', {
    url: text, urls: { type: 'array', items: text, minItems: 1, maxItems: 6 },
  }, [], (args, context) => {
    const values = args.urls ?? (args.url === undefined ? [] : [args.url]);
    if (!isList(values) || values.length < 1 || values.length > 6 || (args.url !== undefined && args.urls !== undefined)) {
      throw new Error('请提供 url 或一到六个 urls');
    }
    const urls = [...new Set(values.map(value => webUrl(string(value, '网址')).href))];
    return tools.plan(context, true, async () => {
      const pages = await Promise.all(urls.map(async address => {
        try {
          const { url, response } = await request(network, webUrl(address), context.signal, 'text/html,text/plain,application/json,application/xhtml+xml');
          const mime = response.headers.get('content-type')?.split(';')[0]?.toLowerCase() ?? '';
          if (mime && !/^(?:text\/|application\/(?:json|xml|xhtml\+xml)$)/u.test(mime)) {
            await response.body?.cancel();
            throw new Error('网页读取不解析文件类型 ' + mime);
          }
          const content = await body(response);
          const page = /html/u.test(mime) || (!mime && /<(?:!doctype|html|head|body)\b/iu.test(content))
            ? pageContent(content, url) : { title: url.hostname, text: content, links: [] };
          return { requestedUrl: address, url: url.href, ...page };
        } catch (error) {
          context.signal.throwIfAborted();
          return { requestedUrl: address, error: errorText(error) };
        }
      }));
      const value = { pages };
      return { ok: pages.some(page => 'url' in page), value, text: JSON.stringify(value) };
    });
  }, true));
  return {};
}
