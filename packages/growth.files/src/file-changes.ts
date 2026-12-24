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
import { setOptionalField, itemAt, isList } from '@mokrew/contracts/field-values';
import type { Stats } from 'node:fs';
import { dirname, isAbsolute, join, normalize, resolve } from 'node:path';
import type { FileEnvironment } from '@mokrew/contracts/environment';
import { fileObservationKey } from '@mokrew/contracts/file-observation';
import type { FileObservation, FileRevisions } from '@mokrew/contracts/file-observation';
import { inside } from '@mokrew/contracts/tool';

type FileSystem = Pick<FileEnvironment, 'watch' | 'statSync' | 'realpathSync'>;
type WatchedPath = FileObservation & { resolved: string; version: number; refs: number; stamp: string; group: WatchGroup };
interface WatchGroup {
  directory: string;
  recursive: boolean;
  identity: string;
  search?: { directories: [string, string][]; cursor: number };
  handle?: ReturnType<FileSystem['watch']>;
  paths: Map<string, WatchedPath>;
}
interface Lease { expires: number; paths: Map<string, WatchedPath> }

const directoryStamp = (info: Stats): string => [info.dev, info.ino, info.mtimeMs, info.ctimeMs].join(':');
const leaseMs = 90_000;
const canonicalCase = (path: string): string => process.platform === 'win32' ? path.toLowerCase() : path;

const watchKey = (directory: string, recursive: boolean): string => Number(recursive) + ':' + canonicalCase(directory);

export class FileChanges {
  private readonly groups = new Map<string, WatchGroup>();
  private readonly clients = new Map<string, Lease>();
  private readonly listeners = new Set<() => void>();
  private readonly dirty = new Set<WatchedPath>();
  private readonly maintenance: NodeJS.Timeout;
  private readonly skills: WatchedPath;
  private readonly templates: WatchedPath;
  private pending: NodeJS.Timeout | undefined;
  private version = 0;

  constructor(private readonly files: FileSystem, private readonly data: string, skills: string, templates: string) {
    this.skills = this.retain({ kind: 'tree', path: skills }, skills);
    this.templates = this.retain({ kind: 'tree', path: templates }, templates);
    this.maintenance = setInterval(() => this.reconcile(), 4_000).unref();
  }

  observe(client: unknown, paths: unknown): FileRevisions {
    if (typeof client !== 'string' || !/^[\da-f-]{36}$/iu.test(client) || !isList(paths) || paths.length > 512) {
      throw new Error('文件观察请求无效');
    }
    const previous = this.clients.get(client);
    if (!paths.length) {
      if (previous) this.drop(client, previous);
      return this.snapshot(client);
    }
    if (!previous && this.clients.size >= 32) throw new Error('活动的文件观察客户端过多');
    const next = new Map<string, WatchedPath>();
    for (const raw of paths) {
      if (!raw || typeof raw !== 'object' || !('kind' in raw) || !('path' in raw)) continue;
      const { kind, path } = raw;
      if ((kind !== 'file' && kind !== 'directory' && kind !== 'tree')
        || typeof path !== 'string' || !isAbsolute(path) || path.includes('\0')) continue;
      const key = fileObservationKey({ kind, path });
      if (next.has(key)) continue;
      // Resolve through the parent when the file or directory is temporarily absent.
      const resolved = this.resolvePath(path);
      if (this.protected(resolved) || this.protected(resolve(path))) {
        // A visible library branch can observe its own directory. Never allow
        // a recursive subscription or an alias crossing the library boundary.
        if (kind === 'tree' || ![this.skills, this.templates].some(library =>
          inside(library.resolved, resolved) && inside(library.path, resolve(path)))) continue;
      }
      const existing = previous?.paths.get(key);
      next.set(key, existing?.resolved === resolved ? existing : this.retain({ kind, path }, resolved));
    }
    if (previous) for (const [key, value] of previous.paths) if (next.get(key) !== value) this.release(value);
    if (next.size) this.clients.set(client, { expires: Date.now() + leaseMs, paths: next });
    else this.clients.delete(client);
    return this.snapshot(client);
  }

  // Reuse the directories already traversed by a successful search. The root
  // stamp alone misses renames inside subfolders when recursive events coalesce.
  trackSearch(root: string) {
    const group = this.groups.get(watchKey(root, true));
    if (!group || this.protected(root)) return;
    const directories: [string, string][] = [];
    return {
      visit: (path: string, info: Stats) => {
        if (path !== root && !this.protected(path)) directories.push([path, directoryStamp(info)]);
      },
      finish: () => { setOptionalField(group, 'search', directories.length ? { directories, cursor: 0 } : undefined) },
    };
  }

  snapshot(client?: unknown): FileRevisions {
    const paths = typeof client === 'string' ? this.clients.get(client)?.paths : undefined;
    return { skills: this.skills.version, templates: this.templates.version,
      paths: paths ? Object.fromEntries([...paths].map(([key, value]) => [key, value.version])) : {} };
  }

  subscribe(listener: () => void): () => void {
    this.listeners.add(listener);
    return () => { this.listeners.delete(listener) };
  }

  close(): void {
    clearInterval(this.maintenance);
    clearTimeout(this.pending);
    for (const group of this.groups.values()) group.handle?.close();
    this.groups.clear();
    this.clients.clear();
    this.listeners.clear();
    this.dirty.clear();
  }

  private protected(path: string): boolean {
    return inside(canonicalCase(this.data), canonicalCase(path));
  }

  private resolvePath(input: string): string {
    let path = resolve(input);
    const suffix: string[] = [];
    for (;;) {
      try { return join(this.files.realpathSync(path), ...suffix) }
      catch {
        const parent = dirname(path);
        if (parent === path) return resolve(input);
        suffix.unshift(path.slice(parent.length).replace(/^[/\\]/u, ''));
        path = parent;
      }
    }
  }

  private info(path: string) {
    try { return this.files.statSync(path, { bigint: true }) }
    catch { return undefined }
  }

  private stamp(path: string): string {
    const info = this.info(path);
    return info ? [info.dev, info.ino, info.mtimeNs, info.ctimeNs, info.size].join(':') : '';
  }

  private retain(observation: FileObservation, resolved: string): WatchedPath {
    const directory = observation.kind === 'file' ? dirname(resolved) : resolved;
    const recursive = observation.kind === 'tree';
    const groupKey = watchKey(directory, recursive);
    let group = this.groups.get(groupKey);
    if (!group) {
      group = { directory, recursive, identity: '', paths: new Map<string, WatchedPath>() };
      this.groups.set(groupKey, group);
      this.arm(group);
    }
    const key = fileObservationKey({ kind: observation.kind, path: canonicalCase(resolved) });
    const existing = group.paths.get(key);
    if (existing) { existing.refs += 1; return existing }
    const entry = { ...observation, resolved, refs: 1, version: ++this.version, stamp: this.stamp(resolved), group };
    group.paths.set(key, entry);
    return entry;
  }

  private release(entry: WatchedPath): void {
    if (--entry.refs > 0) return;
    const { group } = entry;
    this.dirty.delete(entry);
    group.paths.delete(fileObservationKey({ kind: entry.kind, path: canonicalCase(entry.resolved) }));
    if (group.paths.size) return;
    group.handle?.close();
    this.groups.delete(watchKey(group.directory, group.recursive));
  }

  private drop(client: string, lease: Lease): void {
    this.clients.delete(client);
    for (const path of lease.paths.values()) this.release(path);
  }

  private arm(group: WatchGroup): boolean {
    const info = this.info(group.directory);
    const identity = info?.isDirectory() ? info.dev + ':' + info.ino : '';
    const changed = group.identity !== identity;
    if (changed) {
      group.handle?.close();
      delete group.handle;
      group.identity = identity;
    }
    if (!group.handle && identity) {
      try {
        const handle = this.files.watch(group.directory, { persistent: false, recursive: group.recursive }, (event, name) => {
          if (group.handle !== handle) return;
          const path = name ? normalize(join(group.directory, name)) : undefined;
          if (path && this.protected(path) && !this.protected(group.directory)) return;
          for (const target of group.paths.values()) {
            if (!path || target.kind === 'tree' || target.kind === 'file' && canonicalCase(path) === canonicalCase(target.resolved)
              || target.kind === 'directory' && event === 'rename') this.invalidate(target);
          }
        });
        group.handle = handle;
        handle.on('error', () => {
          if (group.handle !== handle) return;
          delete group.handle;
          handle.close();
        });
      } catch { /* Reconcile below when this filesystem cannot be watched. */ }
    }
    return changed;
  }

  private searchChanged(group: WatchGroup): boolean {
    const search = group.search;
    if (!search) return false;
    const { directories } = search;
    // Bound the synchronous probes per tick, including on large workspaces.
    const count = Math.min(32, directories.length);
    for (let i = 0; i < count; i++) {
      const [path, stamp] = itemAt(directories, search.cursor);
      search.cursor = (search.cursor + 1) % directories.length;
      try {
        if (this.files.realpathSync(path) !== path || directoryStamp(this.files.statSync(path)) !== stamp) return true;
      } catch { return true }
    }
    return false;
  }

  private reconcile(): void {
    const now = Date.now();
    for (const [client, lease] of this.clients) if (lease.expires <= now) this.drop(client, lease);
    for (const group of this.groups.values()) {
      const changed = this.arm(group) || this.searchChanged(group);
      for (const path of group.paths.values()) {
        const stamp = this.stamp(path.resolved);
        if (changed || stamp !== path.stamp || !group.handle && group.identity && path.kind === 'tree') this.invalidate(path);
        path.stamp = stamp;
      }
    }
  }

  private invalidate(path: WatchedPath): void {
    if (this.dirty.has(path)) return;
    this.dirty.add(path);
    // A recursive watcher may miss an event seen by a direct watch.
    // Share one change revision, stopping at the private profile boundary.
    const privateChange = this.protected(path.resolved);
    let directory = path.kind === 'file' ? dirname(path.resolved) : path.resolved;
    while (!privateChange || this.protected(directory)) {
      const ancestor = this.groups.get(watchKey(directory, true));
      if (ancestor) for (const tree of ancestor.paths.values()) this.dirty.add(tree);
      const parent = dirname(directory);
      if (parent === directory) break;
      directory = parent;
    }
    this.pending ??= setTimeout(() => {
      this.pending = undefined;
      if (!this.dirty.size) return;
      const version = ++this.version;
      for (const changed of this.dirty) {
        delete changed.group.search;
        changed.version = version;
        changed.stamp = this.stamp(changed.resolved);
      }
      this.dirty.clear();
      for (const listener of this.listeners) listener();
    }, 65).unref();
  }
}
