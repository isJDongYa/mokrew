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
import { evictOldest, isObject } from '@mokrew/contracts/field-values';
import { createHash, randomUUID } from 'node:crypto';
import type { DocumentEngine, DocumentFields, Format } from '@mokrew/contracts/document-engine';

export type Binding = { format: Format; provider: DocumentEngine; path?: string; ready: Promise<void> };
type Version = { id: string; format: Format; revision: number; version: string; path?: string };
type History = { id: string; cursor: number; cleanCursor: number; lineage?: string[] };

// Index 0 is the imported root. A typing group can replace its last node at
// the same cursor. Undo and redo move between existing nodes without editing them.
export function historyNode(entry: History, cursor = entry.cursor): string | undefined {
  return cursor < 0 ? undefined : historyKey(entry, cursor);
}

function historyKey(entry: History, cursor: number): string {
  return entry.lineage?.[cursor] ?? entry.id + '/' + cursor;
}

export function branchHistory(entry: History, cursor: number): string[] {
  return [...Array.from({length: cursor}, (_, i) => historyKey(entry, i)), randomUUID()];
}

type Replay = { fingerprint: string; response: Promise<unknown> };
// Object key order can change during transport. Keep list order, including
// the sequence of commands in a batch, as part of the request identity.
export function editFingerprint(value: unknown): string {
  const json = JSON.stringify(value, (_, item:unknown) => isObject(item)
    ? Object.fromEntries(Object.keys(item).sort().map(key => [key, item[key]])) : item);
  return createHash('sha256').update(json).digest('hex');
}

/** A lane belongs to one opened document, never to a format or a file path. */
export class DocumentSessions<TBinding extends Binding = Binding> {
  readonly bindings = new Map<string, TBinding>();
  private readonly generations = new WeakMap<Binding, string>();
  private readonly tails = new Map<string, Promise<void>>();
  private readonly requests = new Map<string, Map<string, Replay>>();
  private readonly snapshots = new Map<string, Set<Promise<void>>>();
  private closing = false;

  constructor(private readonly resolve: (format: Format) => DocumentEngine | undefined) {}

  generation(id: string) {
    const active = this.bindings.get(id);
    if (!active) return;
    let generation = this.generations.get(active);
    if (!generation) this.generations.set(active, generation = randomUUID());
    return generation;
  }

  /** A provider can be rebound without a content revision change. */
  requireGeneration(id: string) {
    const value = this.generation(id);
    if (!value) throw new Error('文档绑定已变更，请重新读取');
    return value;
  }

  guard(entry: Version, provider: DocumentEngine) {
    const { id, format, revision, version, path } = entry;
    const binding = this.bindings.get(id);
    const verify = (current: Version) => {
      if (!binding || this.bindings.get(id) !== binding || binding.provider !== provider
        || this.resolve(format) !== provider || current.id !== id || current.revision !== revision
        || current.path !== path || current.version !== version) {
        throw Object.assign(new Error('文档版本或引擎绑定已更改，请重新读取'), { code: 'DOCUMENT_STALE_RESULT' });
      }
    };
    verify(entry);
    return verify;
  }

  run<T>(id: string, execute: () => Promise<T>): Promise<T> {
    if (this.closing) return Promise.reject(new Error('文档服务正在关闭'));
    const previous = this.tails.get(id);
    const result = previous ? previous.then(execute) : Promise.resolve().then(execute);
    const finish = () => { if (this.tails.get(id) === tail) this.tails.delete(id) };
    const tail = result.then(finish, finish);
    this.tails.set(id, tail);
    return result;
  }

  /** A snapshot-capable adapter can keep editing while an older, frozen
   * publication is outstanding. The adapter must check the publication epoch. */
  snapshot<T>(id: string, execute: () => Promise<T>): Promise<T> {
    if (this.closing) return Promise.reject(new Error('文档服务正在关闭'));
    const set = this.snapshots.get(id) ?? new Set<Promise<void>>();
    this.snapshots.set(id, set);
    const finish = () => {
      set.delete(task);
      if (!set.size) this.snapshots.delete(id);
    };
    const result = (this.tails.get(id) ?? Promise.resolve()).then(execute);
    const task = result.then(finish, finish);
    set.add(task);
    return result;
  }

  closeDocument<T>(id: string, execute: () => Promise<T>) {
    const accepted = [...(this.snapshots.get(id) ?? [])];
    return this.run(id, async () => { await Promise.all(accepted); return execute() });
  }

  // v1 providers may already have stronger durable receipts. Keep those in
  // their adapters. Requests without an ID only participate in serialization.
  edit(id: string, args: DocumentFields, agent: boolean, execute: () => Promise<unknown>): Promise<unknown> {
    const { requestId } = args;
    if (requestId === undefined) return this.run(id, execute);
    if (typeof requestId !== 'string' || !requestId.trim() || requestId.length > 256 || !Number.isSafeInteger(args.revision))
      throw new Error('请提供有效的请求标识与预期修订');
    const key = JSON.stringify([agent, requestId]);
    const hash = editFingerprint([args.revision, args.direction, args.command, args.edit]);
    const ledger = this.requests.get(id) ?? new Map<string, Replay>();
    const prior = ledger.get(key);
    if (prior) {
      if (prior.fingerprint !== hash) throw new Error('同一请求标识不能用于不同命令或修订');
      return prior.response.then(value => structuredClone(value));
    }
    const response = this.run(id, execute).then(value => structuredClone(value));
    ledger.set(key, { fingerprint: hash, response });
    this.requests.set(id, ledger);
    void response.then(() => {
      // An evicted request still carries its original revision; replay after
      // any change must fail the optimistic write check.
      if (ledger.size > 256) evictOldest(ledger);
    }, () => ledger.delete(key));
    return response.then(value => structuredClone(value));
  }

  forget(id: string) { this.requests.delete(id) }
  async drain() {
    this.closing = true;
    await Promise.all([...this.tails.values(), ...[...this.snapshots.values()].flatMap(set => [...set])]);
    this.requests.clear();
  }
}

export function astRequest(format: Format, args: DocumentFields) {
  const key = format === 'docx' ? 'word' : format;
  if (['word', 'pdf', 'pptx', 'xlsx'].some(name => name !== key && args[name] !== undefined))
    throw new Error('请选择与文档格式一致的 AST 范围');
  const fallback = format === 'docx' ? { scope: 'body' } : format === 'xlsx' ? { scope: 'overview' }
    : format === 'pdf' ? args.page === undefined ? {scope: 'overview'} : {scope: 'page', page: args.page} : undefined;
  return { view: key + '-agent-ast', selector: args[key] ?? fallback, ...(format === 'pptx' ? {page: args.page} : {}) };
}
