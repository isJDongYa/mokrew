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
import { isObject } from '@mokrew/contracts/field-values';
import { createCipheriv, createDecipheriv, randomBytes, randomUUID } from 'node:crypto';
import { closeSync, existsSync, fstatSync, fsyncSync, linkSync, lstatSync, mkdirSync, openSync, readFileSync, realpathSync, renameSync, statSync, unlinkSync, writeFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import type { State } from '@mokrew/contracts/schema';
import { Persistence } from './persistence.js';
import { dataDirectory, storagePaths } from './paths.js';
export { dataDirectory, storagePaths } from './paths.js';

function systemError(error: unknown, code: string): boolean {
  return error instanceof Error && 'code' in error && error.code === code;
}
function remove(path: string): void {
  try { unlinkSync(path) } catch (error) { if (!systemError(error, 'ENOENT')) throw error }
}

type PublishGuard = (staging: string, identity: Readonly<{ dev: number; ino: number }>) => void;

function stageWrite(path: string, data: string | Uint8Array, mode: number,
  publish: (staging: string, target: string) => void, guard?: PublishGuard): void {
  const temporary = join(dirname(path), '.' + randomUUID() + '.tmp');
  // O_EXCL failure must never unlink a file created by someone else.
  const handle = openSync(temporary, 'wx', mode);
  let identity: {dev: number; ino: number} | undefined;
  const ownsTemporary = () => {
    const state = lstatSync(temporary, {throwIfNoEntry:false});
    return state?.isFile() && identity?.dev === state.dev && identity.ino === state.ino;
  };
  try {
    try {
      const {dev, ino} = fstatSync(handle);
      identity = {dev, ino};
      writeFileSync(handle, data);
      fsyncSync(handle);
    } finally {
      closeSync(handle);
    }
    guard?.(temporary, Object.freeze(identity));
    if (!ownsTemporary()) throw new Error('Staged file changed before publication');
    publish(temporary, path);
  } finally {
    if (ownsTemporary()) remove(temporary);
  }
}

export function atomicWrite(path: string, data: string | Uint8Array, mode = 0o600, guard?: PublishGuard): void {
  stageWrite(path, data, mode, renameSync, guard);
}

export function atomicWriteNew(path: string, data: Uint8Array, mode = 0o600, guard?: PublishGuard): void {
  stageWrite(path, data, mode, linkSync, guard);
}

function acquire(directory: string): () => void {
  const lock = join(directory, 'runtime.lock');
  const claim = join(directory, `.${randomUUID()}.owner`);
  const owner = { pid: process.pid, id: randomUUID() };
  const json = JSON.stringify(owner);
  writeFileSync(claim, json, { mode: 0o600, flag: 'wx' });

  function install(path: string, depth = 0): void {
    if (depth > 12) throw new Error('运行端锁的恢复记录无效');
    try {
      linkSync(claim, path);
    } catch (error) {
      if (!systemError(error, 'EEXIST')) throw error;
      let previous: string;
      try { previous = readFileSync(path, 'utf8') }
      catch (readError) {
        if (!systemError(readError, 'ENOENT')) throw readError;
        linkSync(claim, path);
        return;
      }
      const claimData: unknown = JSON.parse(previous);
      if (!isObject(claimData) || typeof claimData.pid !== 'number' || typeof claimData.id !== 'string') throw new Error('运行端锁无效');
      const { pid, id } = claimData;
      if (!Number.isSafeInteger(pid) || pid < 1 || !/^[0-9a-f-]{36}$/.test(id)) {
        throw new Error('运行端锁无效');
      }
      try {
        process.kill(pid, 0);
        throw new Error(depth ? '已有进程正在恢复运行端锁' : `数据目录已由运行端 ${pid} 使用`);
      } catch (signalError) {
        if (!systemError(signalError, 'ESRCH')) throw signalError;
      }
      const recovery = join(directory, `.${id}.recover`);
      install(recovery, depth + 1);
      try {
        if (readFileSync(path, 'utf8') !== previous) throw new Error('运行端所有者已变化');
        unlinkSync(path);
        linkSync(claim, path);
      } finally {
        remove(recovery);
      }
    }
  }
  try { install(lock) } finally { remove(claim) }

  return () => {
    if (existsSync(lock) && readFileSync(lock, 'utf8') === json) remove(lock);
  };
}

export class Store {
  readonly directory: string;
  readonly resources: string;
  readonly vault: Vault;
  readonly paths: ReturnType<typeof storagePaths>;
  private readonly persistence: Persistence;
  private readonly release: () => void;
  private state: State;
  private closed = false;
  readonly listeners = new Set<() => void>();

  constructor(directory = dataDirectory()) {
    mkdirSync(directory, { recursive: true, mode: 0o700 });
    this.directory = realpathSync.native(directory);
    this.paths = storagePaths(this.directory);
    this.resources = this.paths.resources;
    mkdirSync(this.paths.run, { recursive: true, mode: 0o700 });
    this.release = acquire(this.paths.run);
    let persistence: Persistence | undefined;
    try {
      const data = lstatSync(this.paths.data, { throwIfNoEntry: false });
      if (data && !data.isDirectory()) throw new Error('数据目录无效');
      mkdirSync(this.resources, { recursive: true, mode: 0o700 });
      this.vault = new Vault(this.paths.credentials);
      this.persistence = persistence = new Persistence(this.paths);
      this.state = persistence.load();
    } catch (error) {
      try { this.finish(persistence) }
      catch (failure) { throw new AggregateError([error, failure], '无法关闭数据存储', { cause: error }) }
      throw error;
    }
  }

  private finish(persistence: Persistence | undefined) {
    try {
      persistence?.close();
    } finally { this.release() }
  }

  read(): Readonly<State> { return this.state }

  write<T>(update: (next: State) => T): T {
    if (this.closed) throw new Error('运行端已关闭');
    const next = structuredClone(this.state);
    const result = update(next);
    next.revision += 1;
    this.persistence.save(next);
    this.state = next;
    for (const listener of this.listeners) {
      try { listener() } catch { this.listeners.delete(listener) }
    }
    return result;
  }

  close(): void {
    if (this.closed) return;
    this.closed = true;
    this.finish(this.persistence);
  }

  resourceFile(id: string): string {
    if (!/^(?:[a-f0-9-]{36}|[a-f0-9]{64})$/u.test(id)) throw new Error('资源 ID 无效');
    return join(this.resources, id.slice(0, 2), id);
  }

  resourcePath(id: string): string {
    const asset = this.state.resources.find(resource => resource.id === id);
    if (!asset) throw new Error(`找不到资源 ${id}`);
    return this.resourceFile(asset.file);
  }
}

export class Vault {
  private readonly folder: string;
  private readonly key: Buffer;

  constructor(directory: string) {
    this.folder = join(directory, 'entries');
    mkdirSync(this.folder, { recursive: true, mode: 0o700 });
    const keyPath = join(directory, 'master.key');
    if (!existsSync(keyPath)) atomicWrite(keyPath, randomBytes(32));
    this.key = readFileSync(keyPath);
    if (this.key.length !== 32 || (process.platform !== 'win32' && (statSync(keyPath).mode & 0o077) !== 0)) {
      throw new Error('凭据主密钥的内容或文件权限无效');
    }
  }

  put(secret: string, replace?: string): string {
    const id = replace ?? randomUUID();
    const iv = randomBytes(12);
    const cipher = createCipheriv('aes-256-gcm', this.key, iv);
    const encrypted = Buffer.concat([cipher.update(secret, 'utf8'), cipher.final()]);
    atomicWrite(this.credentialPath(id), Buffer.concat([iv, cipher.getAuthTag(), encrypted]));
    return id;
  }

  private credentialPath(id: string): string {
    if (!/^[0-9a-f-]{36}$/.test(id)) throw new Error('凭据引用无效');
    return join(this.folder, id);
  }

  remove(id: string): void { remove(this.credentialPath(id)) }

  get(id: string): string {
    const data = readFileSync(this.credentialPath(id));
    const decipher = createDecipheriv('aes-256-gcm', this.key, data.subarray(0, 12));
    decipher.setAuthTag(data.subarray(12, 28));
    return Buffer.concat([decipher.update(data.subarray(28)), decipher.final()]).toString('utf8');
  }
}
