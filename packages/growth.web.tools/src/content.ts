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
import { itemAt } from '@mokrew/contracts/field-values';
import { parse, parseFragment } from 'parse5';
import type { DefaultTreeAdapterTypes as HTML } from 'parse5';
import { SaxesParser } from 'saxes';

type Link = { title: string; url: string };
export interface SearchHit extends Link { summary: string; date?: string }
const skipped = new Set(['script', 'style', 'template', 'noscript', 'svg', 'canvas']);
const block = new Set(['main', 'article', 'section', 'aside', 'p', 'li', 'br', 'hr', 'div', 'pre',
  'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'blockquote', 'tr']);

export function webUrl(value: string, base?: URL): URL {
  const url = new URL(value, base);
  if (!['http:', 'https:'].includes(url.protocol) || url.username || url.password) {
    throw new Error('网页地址须为 HTTP 或 HTTPS，且不含账号密码');
  }
  return url;
}

function element(node: HTML.Node): node is HTML.Element { return 'tagName' in node }
export function attribute(node: HTML.Element, name: string) { return node.attrs.find(value => value.name === name)?.value }
function hidden(node: HTML.Node): boolean {
  return element(node) && (skipped.has(node.tagName) || attribute(node, 'hidden') !== undefined || attribute(node, 'aria-hidden') === 'true');
}
function children(node: HTML.Node): HTML.Node[] { return 'childNodes' in node ? node.childNodes : [] }

export function* elements(node: HTML.Node): Generator<HTML.Element, void, void> {
  const pending = [node];
  while (pending.length) {
    const next = pending.pop();
    if (!next || hidden(next)) continue;
    if (element(next)) yield next;
    const items = children(next);
    for (let index = items.length - 1; index >= 0; index -= 1) pending.push(itemAt(items, index));
  }
}

export function text(node: HTML.Node) {
  const parts: string[] = [];
  const stack: (HTML.Node | string)[] = [node];
  while (stack.length) {
    const next = stack.pop();
    if (typeof next === 'string') { parts.push(next); continue }
    if (!next || hidden(next)) continue;
    if ('value' in next) parts.push(next.value.replace(/[^\S\n]+/gu, ' '));
    if (element(next) && block.has(next.tagName)) { parts.push('\n'); stack.push('\n'); }
    const items = children(next);
    for (let index = items.length - 1; index >= 0; index -= 1) stack.push(itemAt(items, index));
  }
  return parts.join('').replace(/ *\n */gu, '\n').replace(/\n{3,}/gu, '\n\n').trim();
}

export function pageContent(source: string, url: URL) {
  const document = parse(source);
  let main: HTML.Element | undefined;
  let body: HTML.Element | undefined;
  let title: string | undefined;
  let base: URL | undefined;
  const links = new Map<string, Link>();
  const nodes = [...elements(document)];
  for (const node of nodes) {
    if (node.tagName === 'base' && !base) {
      const href = attribute(node, 'href');
      if (href) { try { base = webUrl(href, url); } catch { /* invalid base URL */ } }
    }
  }
  for (const node of nodes) {
    if (node.tagName === 'title') title ??= text(node);
    if (node.tagName === 'body') body = node;
    if (node.tagName === 'main' || node.tagName === 'article' || attribute(node, 'role') === 'main') main ??= node;
    const href = node.tagName === 'a' ? attribute(node, 'href') : undefined;
    if (!href || href.startsWith('#')) continue;
    try {
      const address = webUrl(href, base ?? url).href;
      if (!links.has(address)) links.set(address, { url: address, title: text(node) || address });
    } catch { /* only HTTP(S) links are available for further reading */ }
  }
  return { title: title || url.hostname, text: text(main ?? body ?? document), links: [...links.values()] };
}

export function searchHits(source: string, site?: string): SearchHit[] {
  // The feed can contain entity-escaped HTML in titles and descriptions.
  const hits = new Map<string, SearchHit>();
  const parser = new SaxesParser();
  let item: Record<string, string> | undefined;
  let field: string | undefined;
  parser.on('opentag', tag => {
    if (tag.name === 'item') item = {};
    else if (item) field = tag.name;
  });
  const append = (value: string) => { if (item && field) item[field] = (item[field] ?? '') + value; };
  parser.on('text', append);
  parser.on('cdata', append);
  parser.on('closetag', tag => {
    field = undefined;
    if (tag.name !== 'item' || !item) return;
    const data = item;
    item = undefined;
    if (!data.link || !data.title) return;
    let url: URL;
    try { url = webUrl(data.link.trim()); } catch { return }
    if (site && url.hostname !== site && !url.hostname.endsWith('.' + site)) return;
    if (hits.has(url.href)) return;
    const date = Date.parse(data.pubDate ?? '');
    hits.set(url.href, { title: text(parseFragment(data.title)), url: url.href,
      summary: text(parseFragment(data.description ?? '')), ...((Number.isFinite(date)) && { date: new Date(date).toISOString() }) });
  });
  parser.write(source).close();
  return [...hits.values()];
}
