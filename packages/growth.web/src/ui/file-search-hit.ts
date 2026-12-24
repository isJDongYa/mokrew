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
import type { FileSearchHit } from '@mokrew/contracts/schema';
import { button, element } from '@mokrew/workbench/ui/elements';

export function highlightSearch(query: string, ignoreCase: boolean): RegExp {
  if (!query) return /(?!)/gu;
  return new RegExp(query.replace(/[.*+?^$(){}|[\]\\]/gu, '\\$&'), ignoreCase ? 'giu' : 'gu');
}

export function workspacePathLabel(path: string, root?: string): string {
  const directory = root?.replace(/[\\/]$/u, '');
  if (directory !== undefined && (path.startsWith(directory + '/') || path.startsWith(directory + '\\'))) {
    return path.slice(directory.length + 1).replaceAll('\\', '/');
  }
  return path;
}

export function searchHitRow(hit: FileSearchHit, path: string, position: string, matcher: RegExp, open: () => void,
  { preview, contextBefore = 16 }: { preview?: string; contextBefore?: number } = {}): HTMLButtonElement {
  const row = button(path + ' · ' + position, open, undefined, 'search-hit');
  row.title = hit.path + ':' + hit.line + ':' + hit.column;
  const location = element('span', 'search-location', path);
  const line = element('span', 'search-excerpt');
  const start = Math.max(0, hit.column - 1 - contextBefore);
  const end = Math.min(hit.text.length, hit.column + hit.length + 120);
  const snippet = hit.text.slice(start, end).trim();
  if (start) line.append('…');
  let last = 0;
  for (const part of snippet.matchAll(matcher)) {
    const match = element('mark', preview === undefined ? '' : 'replace-before', part[0]);
    line.append(snippet.slice(last, part.index));
    if (preview === undefined) line.append(match);
    else {
      const pair = element('span', 'search-replacement-preview');
      pair.append(match, element('ins', '', preview));
      line.append(pair);
    }
    last = part.index + part[0].length;
  }
  line.append(snippet.slice(last), end < hit.text.length ? '…' : '');
  row.replaceChildren(location, line);
  return row;
}
