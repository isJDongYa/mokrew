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
import { setOptionalField } from '@mokrew/contracts/field-values';
import { randomUUID } from 'node:crypto';
import { basename, isAbsolute, join, resolve } from 'node:path';
import type { FileEnvironment } from '@mokrew/contracts/environment';
import type { State, Workspace } from '@mokrew/contracts/schema';
import { optionalString, record, string, workspaceByReference } from '@mokrew/contracts/schema';
import { inside } from '@mokrew/contracts/tool';
import type { Store } from '@mokrew/storage';
import type { Operations } from '@mokrew/contracts/operations';
import { provisionDefaultWorkspace } from './default-directory.js';
import { browsePaths } from './paths.js';
import { completePaths } from './path-completion.js';

function disappeared(files: FileEnvironment, path: string): boolean {
  try {
    return !files.statSync(path).isDirectory();
  } catch (error) {
    return Boolean(error && typeof error === 'object' && 'code' in error && ['ENOENT', 'ENOTDIR'].includes(String(error.code)));
  }
}

function directoryName(path: string): string { return basename(path) || path }

function emptyDirectory(files: FileEnvironment, path: string): boolean {
  try { return files.readdirSync(path).length === 0 } catch { return false }
}

function nameAfterDirectory(state: State, workspace: Workspace, path: string): void {
  const name = directoryName(path);
  if (workspace.name === name) return;
  (state.workspaceAliases ??= {})[workspace.id] ??= workspace.name;
  workspace.name = name;
  for (const session of state.sessions) {
    if (session.archive?.workspaceId === workspace.id) session.archive.workspaceName = name;
  }
}

export function selectWorkspace(next: State, reference: string): Workspace {
  const workspace = workspaceByReference(next, reference);
  next.selectedWorkspaceId = workspace.id;
  return workspace;
}

export class Workspaces {
  constructor(private readonly store: Store, private readonly files: FileEnvironment) {}

  private checkWritable(path: string): void {
    const probe = join(path, '.write-check-' + randomUUID() + '.tmp');
    this.files.atomicWrite(probe, '');
    this.files.unlinkSync(probe);
  }

  initialize(): void {
    const state = this.store.read();
    const saved = state.defaultWorkspace;
    const provision = (directory: string) => {
      try {
        this.files.mkdirSync(directory, { recursive: true, mode: 0o700 });
        const path = this.files.realpathSync(directory);
        this.checkWritable(path);
        return path;
      } catch { return undefined }
    };
    let location = saved ? { directory: saved.directory, path: provision(saved.directory) }
      : provisionDefaultWorkspace(provision);
    // Older dev launchers registered an empty workspace under the private runtime root.
    // Reuse its ID without moving user files or rebinding an unrelated workspace.
    const prior = join(this.store.directory, 'workspace');
    const override = process.env.MOKREW_DEFAULT_WORKSPACE_DIR;
    if (saved && location.path === prior && override && isAbsolute(override)
      && !inside(this.store.directory, override) && emptyDirectory(this.files, prior)) {
      const target = provision(override);
      if (target && !inside(this.store.directory, target)
        && !state.workspaces.some(item => item.id !== saved.id && item.path === target)) {
        location = { directory: override, path: target };
      }
    }
    const { directory, path } = location;
    const previous = saved ? state.workspaces.find(workspace => workspace.id === saved.id)
      : state.workspaces.find(workspace => workspace.path && workspace.path === (path ?? directory));
    const defaultId = previous?.id ?? saved?.id ?? randomUUID();
    const defaultPath = path ?? directory;
    const unassigned = state.sessions.some(session => session.archive ? !session.archive.workspaceId : !session.workspaceId);
    const renamed = state.workspaces.some(workspace => workspace.path && workspace.name !== directoryName(workspace.path));
    if (saved && previous?.path === path && previous?.name === directoryName(defaultPath) && !unassigned && !renamed) return;
    this.store.write(next => {
      const existing = next.workspaces.find(workspace => workspace.id === defaultId);
      const workspace: Workspace = existing ?? { id: defaultId, name: directoryName(defaultPath) };
      if (!existing) next.workspaces.unshift(workspace);
      if (path) workspace.path = path;
      else delete workspace.path;
      nameAfterDirectory(next, workspace, defaultPath);
      for (const item of next.workspaces) {
        if (item.path && item.id !== defaultId) nameAfterDirectory(next, item, item.path);
      }
      next.defaultWorkspace = { id: workspace.id, directory };
      for (const session of next.sessions) {
        if (session.archive) {
          if (!session.archive.workspaceId) {
            session.archive.workspaceId = workspace.id;
            session.archive.workspaceName = workspace.name;
          }
        } else session.workspaceId ??= workspace.id;
      }
    });
  }

  refresh(): void {
    const state = this.store.read();
    const saved = state.defaultWorkspace;
    const missing = state.workspaces.filter(workspace => workspace.path && disappeared(this.files, workspace.path)).map(entry => entry.id);
    const current = state.workspaces.find(workspace => workspace.id === saved?.id);
    let recovered: string | undefined;
    if (saved && current && !current.path && !disappeared(this.files, saved.directory)) {
      try { recovered = this.files.realpathSync(saved.directory) } catch { /* The directory is still unavailable. */ }
    }
    if (missing.length || recovered) this.store.write(next => {
      for (const workspace of next.workspaces) {
        if (missing.includes(workspace.id)) delete workspace.path;
        if (recovered && workspace.id === saved?.id) {
          workspace.path = recovered;
          nameAfterDirectory(next, workspace, recovered);
        }
      }
    });
  }
  selected(): string | undefined {
    const state = this.store.read();
    return state.selectedWorkspaceId ?? state.defaultWorkspace?.id;
  }
  matchesRestored(id: string | undefined, prior: string): boolean {
    return this.store.read().workspaces.some(workspace => workspace.id === id && workspace.restoredFrom === prior);
  }
  movePathsIn(state: State, project: (path?: string) => string | undefined): void {
    for (const workspace of state.workspaces) {
      setOptionalField(workspace, 'path', project(workspace.path));
      if (workspace.path) nameAfterDirectory(state, workspace, workspace.path);
    }
  }
  select(id: string): Workspace { return this.store.write(next => selectWorkspace(next, id)) }
  snapshot() {
    return { workspaces: this.workspaces(), selectedWorkspaceId: this.selected(), defaultWorkspaceId: this.store.read().defaultWorkspace?.id };
  }
  restoreIn(next: State, original: string, name?: string): Workspace {
    const saved = next.workspaces.find(item => item.id === original || item.restoredFrom === original);
    if (saved) return saved;
    const workspace = { id: original, name: name ?? '虚拟工作区', restoredFrom: original };
    next.workspaces.push(workspace);
    return workspace;
  }

  workspaces(): Workspace[] {
    this.refresh();
    return this.store.read().workspaces;
  }
  workspace(reference: string): Workspace {
    this.refresh();
    return workspaceByReference(this.store.read(), reference);
  }
  browse(args: Record<string, unknown>) { return browsePaths(this.files, this.store.directory, this.store.read().workspaces, args) }
  complete(args: Record<string, unknown>, signal: AbortSignal) {
    return completePaths(this.files, this.store.directory, this.store.read(), args, signal);
  }
  addWorkspace(args: unknown): Workspace {
    const data = record(args);
    const path = this.files.realpathSync(resolve(string(data.path, '目录路径')));
    if (!this.files.statSync(path).isDirectory()) throw new Error('工作区必须指向目录');
    const state = this.store.read();
    const existing = state.workspaces.find(workspace => workspace.path === path);
    const makeDefault = data.makeDefault === true;
    if (existing && (!makeDefault || existing.id === state.defaultWorkspace?.id)) return existing;
    if (makeDefault) {
      if (inside(this.store.directory, path)) throw new Error('默认工作区不能位于运行端数据目录内');
      this.checkWritable(path);
    }
    const workspace: Workspace = existing ?? { id: randomUUID(), name: directoryName(path), path };
    const alias = optionalString(data.name, '工作区别名');
    return this.store.write(next => {
      if (!existing) {
        next.workspaces.push(workspace);
        if (alias && alias !== workspace.name) (next.workspaceAliases ??= {})[workspace.id] = alias;
      }
      if (makeDefault) next.defaultWorkspace = { id: workspace.id, directory: path };
      return workspace;
    });
  }
  deleteWorkspace(reference: string): Workspace {
    return this.store.write(next => {
      const workspace = workspaceByReference(next, reference);
      if (next.defaultWorkspace?.id === workspace.id) throw new Error('默认工作区是运行端的会话归属，不能删除');
      const linked = next.sessions.filter(session => !session.archive && session.workspaceId === workspace.id);
      if (linked.length) {
        throw new Error('工作区关联未归档会话 ' + linked.map(session => session.name + ' (' + session.id + ')').join(', '));
      }
      next.workspaces = next.workspaces.filter(entry => entry.id !== workspace.id);
      if (next.approvals) next.approvals = next.approvals.filter(rule => rule.scope !== 'workspace' || rule.workspaceId !== workspace.id);
      if (next.workspaceAliases) delete next.workspaceAliases[workspace.id];
      if (next.environment?.workspaces[workspace.id]) {
        delete next.environment.workspaces[workspace.id];
        next.environment.revision += 1;
      }
      if (next.selectedWorkspaceId === workspace.id) delete next.selectedWorkspaceId;
      return workspace;
    });
  }

}

export const workspaceOperations = {
  'workspace.list': owner => owner.workspaces(),
  'workspace.browse': (owner, args) => owner.browse(args),
  'workspace.complete': (owner, args, signal) => owner.complete(args, signal),
  'workspace.show': (owner, args) => owner.workspace(string(args.id, '工作区')),
  'workspace.add': (owner, args) => owner.addWorkspace(args),
  'workspace.select': (owner, args) => owner.select(string(args.id, '工作区')),
  'workspace.delete': (owner, args) => owner.deleteWorkspace(string(args.id, '工作区')),
} satisfies Operations<Workspaces>;

