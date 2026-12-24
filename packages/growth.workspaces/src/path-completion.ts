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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import { homedir } from 'node:os';
import { isAbsolute, join, parse, relative, resolve, sep } from 'node:path';
import { setImmediate as yieldHost } from 'node:timers/promises';
import type { FileEnvironment } from '@mokrew/contracts/environment';
import { fuzzyName } from '@mokrew/contracts/paths';
import type { PathSuggestion, PathSuggestions } from '@mokrew/contracts/paths';
import type { State } from '@mokrew/contracts/schema';
import { inside } from '@mokrew/contracts/tool';

const generatedFolders = new Set(['.git', 'node_modules', '.cache']);
const rank = new Intl.Collator(undefined, { numeric: true, sensitivity: 'base' });

function directory(files: FileEnvironment, path: string, data: string, scope?: string): string | undefined {
  try {
    const real = files.realpathSync(path);
    return !inside(data, real) && (!scope || inside(scope, real)) && files.statSync(real).isDirectory() ? real : undefined;
  } catch { return undefined }
}

function position(files: FileEnvironment, base: string, input: string, data: string, scope?: string) {
  const trimmed = input.split(sep === '\\' ? /[\\/]/u : /\//u).filter(Boolean);
  if (input.endsWith('/') || sep === '\\' && input.endsWith('\\')) trimmed.push('');
  let parent = base;
  while (trimmed.length > 1) {
    const next = directory(files, resolve(parent, itemAt(trimmed, 0)), data, scope);
    if (!next) break;
    parent = next;
    trimmed.shift();
  }
  return { parent, folders: trimmed.slice(0, -1).filter(part => part !== '...' && part !== '**'), name: trimmed.at(-1) ?? '' };
}

export async function completePaths(files: FileEnvironment, data: string, state: State, args: Record<string, unknown>,
  signal: AbortSignal): Promise<PathSuggestions> {
  if (args.kind !== 'file' && args.kind !== 'directory') throw new Error('请选择文件或目录');
  const kind = args.kind;
  const original = typeof args.query === 'string' ? args.query : '';
  if (original.length > 4096 || original.includes('\0')) throw new Error('路径输入无效');
  const session = typeof args.session === 'string' ? state.sessions.find(item => item.id === args.session && !item.archive) : undefined;
  if (args.session !== undefined && !session) throw new Error('找不到会话');
  const workspaceId = session ? session.workspaceId : args.workspace ?? state.selectedWorkspaceId ?? state.defaultWorkspace?.id;
  const workspace = state.workspaces.find(item => item.id === workspaceId);
  if (workspaceId && !workspace) throw new Error('找不到工作区');
  const home = homedir();
  const hinted = original === '~' || /^~[\\/]/u.test(original);
  const input = hinted ? home + (original.length === 1 ? sep : original.slice(1)) : original;
  const absolute = isAbsolute(input);
  const global = args.scope === 'global' || absolute;
  const scope = global || !workspace?.path ? undefined : directory(files, workspace.path, data);
  const scopeName = global ? 'global' : 'workspace';
  const query = absolute ? input.slice(parse(input).root.length) : input;
  const volumes = sep === '\\' ? Array.from('ABCDEFGHIJKLMNOPQRSTUVWXYZ', letter => letter + ':\\') : [parse(home).root];
  const roots = absolute ? [parse(input).root]
    : scope ? [scope]
    : global ? [workspace?.path, home, ...state.workspaces.map(item => item.path), ...volumes] : [];
  const fronts = [...new Set(roots.flatMap(root => root ? [directory(files, root, data, scope)] : []))]
    .flatMap(root => root ? [position(files, root, query, data, scope)] : []);
  const results = new Map<string, { item: PathSuggestion; score: number; depth: number }>();
  const seen = new Set<string>();
  const queue = fronts.map(start => ({ ...start, path: start.parent, depth: 0, matched: 0 }));
  const limit = 80;
  const entryBudget = global ? 32_000 : 58_000;
  let visited = 0;
  let limited = false;
  for (let offset = 0; offset < queue.length; offset++) {
    signal.throwIfAborted();
    if (offset % 12 === 0) await yieldHost(undefined, { signal });
    const current = itemAt(queue, offset);
    const canonical = directory(files, current.path, data, scope);
    if (!canonical) continue;
    const search = JSON.stringify([canonical, current.folders.slice(current.matched)]);
    if (seen.has(search)) continue;
    seen.add(search);
    let children: import('node:fs').Dirent[];
    try { children = files.readdirSync(canonical, { withFileTypes: true }) } catch { continue }
    for (const child of children) {
      if (++visited > entryBudget) { limited = true; break }
      const path = join(canonical, child.name);
      if (inside(data, path)) continue;
      const depth = current.depth + 1;
      if (child.isDirectory() && (current.name || current.folders.length) && !generatedFolders.has(child.name)) {
        const segment = current.folders[current.matched];
        const matched = current.matched + Number(segment !== undefined && fuzzyName(child.name, segment) !== undefined);
        queue.push({ ...current, path, depth, matched });
      }
      if (current.matched !== current.folders.length) continue;
      const score = fuzzyName(child.name, current.name);
      if (score === undefined) continue;
      let info: Pick<typeof child, 'isDirectory' | 'isFile'> = child;
      if (child.isSymbolicLink()) {
        try {
          const real = files.realpathSync(path);
          if (inside(data, real) || scope && !inside(scope, real)) continue;
          info = files.statSync(real);
        } catch { continue }
      }
      if (kind === 'file' ? !info.isFile() : !info.isDirectory()) continue;
      const item: PathSuggestion = { path, name: child.name, kind,
        detail: scope ? relative(scope, path) : path, ...optionalField('workspaceId', workspace?.id) };
      const prior = results.get(path);
      if (!prior || prior.depth > depth) results.set(path, { item, depth, score });
    }
    if (limited) break;
  }
  return { scope: scopeName, limited, entries: [...results.values()].sort((left, right) =>
    left.score - right.score || left.depth - right.depth || rank.compare(left.item.detail, right.item.detail))
    .slice(0, limit).map(result => result.item) };
}
