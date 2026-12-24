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
import type { FileEnvironment } from '@mokrew/contracts/environment';
import type { PathEntry, PathListing, PathLocation } from '@mokrew/contracts/paths';
import type { Workspace } from '@mokrew/contracts/schema';
import { optionalString } from '@mokrew/contracts/schema';
import { inside } from '@mokrew/contracts/tool';
import { homedir, hostname } from 'node:os';
import { basename, dirname, join, parse, resolve, sep } from 'node:path';
import { userLocations } from './user-locations.js';

const order = new Intl.Collator(undefined, { numeric: true, sensitivity: 'base' });

function resolveChoice(input: string, home: string, base: string): string {
  if (input === '~') return home;
  if (input.startsWith('~/') || (sep === '\\' && input.startsWith('~\\'))) return resolve(home, input.slice(2));
  return resolve(base, input);
}

export function browsePaths(files: FileEnvironment, data: string, workspaces: Workspace[],
  args: Record<string, unknown>): PathListing {
  const home = homedir();
  const check = (path: string) => {
    const canonical = files.realpathSync(path);
    if (inside(data, canonical)) throw new Error('运行端数据目录使用专用的访问动作');
    return canonical;
  };
  const input = optionalString(args.path, '路径');
  const base = optionalString(args.base, '当前目录') ?? home;
  const parentOf = optionalString(args.parentOf, '文件路径');
  const workspace = workspaces.find(item => item.id === args.workspace)?.path;
  const list = (directory: string) => files.readdirSync(directory, { withFileTypes: true });
  let path: string;
  let entries: ReturnType<typeof list>;
  let file: string | undefined;
  if (input !== undefined) {
    const candidate = resolveChoice(input, home, base);
    const canonical = check(candidate);
    const stat = files.statSync(canonical);
    if (!stat.isDirectory() && !stat.isFile()) throw new Error('请选择目录或普通文件');
    path = stat.isDirectory() ? canonical : check(dirname(candidate));
    if (stat.isFile()) file = join(path, basename(candidate));
    entries = list(path);
  } else {
    const available = [parentOf ? dirname(parentOf) : undefined, workspace, home, parse(home).root];
    let listing: ReturnType<typeof list> | undefined;
    path = home;
    for (const folder of new Set(available)) {
      if (!folder) continue;
      try {
        path = check(folder);
        listing = list(path);
        break;
      } catch { /* Another initial location may be available. */ }
    }
    if (!listing) throw new Error('无法打开运行端目录');
    entries = listing;
  }
  const children: PathEntry[] = [];
  for (const entry of entries) {
    const child = join(path, entry.name);
    if (inside(data, child)) continue;
    let type: Pick<typeof entry, 'isDirectory' | 'isFile'> = entry;
    if (entry.isSymbolicLink()) {
      if (args.skipSymbolicLinks === true) continue;
      try { type = files.statSync(check(child)) } catch { continue }
    }
    if (type.isDirectory()) children.push({ path: child, name: entry.name, kind: 'directory' });
    else if (type.isFile()) children.push({ path: child, name: entry.name, kind: 'file' });
  }
  children.sort((a, b) => Number(b.kind === 'directory') - Number(a.kind === 'directory') || order.compare(a.name, b.name));
  const up = dirname(path);
  const result: PathListing = omitUndefined({ path, parent: up === path ? undefined : up, separator: sep, entries: children, file });
  if (args.locations !== true) return result;

  const locations = userLocations(home);
  const places: PathLocation[] = [{ kind: 'home', path: home }];
  for (const kind of ['desktop', 'documents', 'downloads'] as const) {
    if (locations[kind] !== home) places.push({ kind, path: locations[kind] });
  }
  const drives = sep === '\\' ? [...'ABCDEFGHIJKLMNOPQRSTUVWXYZ'].map(letter => letter + ':\\') : [parse(home).root];
  for (const root of drives) places.push({ path: root, kind: 'drive', ...((sep === '\\') && { name: root.slice(0, 2) }) });
  for (const item of workspaces.toReversed()) if (item.path) places.push({ kind: 'workspace', path: item.path, name: item.name });
  result.locations = places.flatMap(place => {
    try {
      const path = check(place.path);
      return files.statSync(path).isDirectory() ? [{ ...place, path }] : [];
    } catch { return [] }
  });
  result.host = hostname();
  return result;
}
