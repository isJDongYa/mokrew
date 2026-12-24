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
export interface PathEntry {
  name: string;
  path: string;
  kind: 'directory' | 'file';
}

export interface PathLocation {
  path: string;
  kind: 'home' | 'desktop' | 'documents' | 'downloads' | 'drive' | 'workspace';
  name?: string;
}

export interface PathListing {
  path: string;
  parent?: string;
  separator: '/' | '\\';
  entries: PathEntry[];
  file?: string;
  host?: string;
  locations?: PathLocation[];
}

export interface PathSuggestion extends PathEntry {
  detail: string;
  workspaceId?: string;
}

export interface PathSuggestions {
  scope: 'workspace' | 'global';
  entries: PathSuggestion[];
  limited?: boolean;
}

export function fuzzyName(value: string, query: string): number | undefined {
  const name = value.normalize('NFKC').toLowerCase();
  const needle = query.normalize('NFKC').toLowerCase();
  if (!needle || name === needle) return 0;
  if (name.startsWith(needle)) return 1;
  const index = name.indexOf(needle);
  if (index >= 0) return 2 + index / (name.length + 1);
  let cursor = 0;
  for (const character of needle) {
    const next = name.indexOf(character, cursor);
    if (next < 0) return undefined;
    cursor = next + character.length;
  }
  return 3 + cursor / (name.length + 1);
}
