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
import { setOptionalField, isList, isObject } from '@mokrew/contracts/field-values';
import type { State } from '@mokrew/contracts/schema';

export function presentationClient(value: unknown): string {
  if (typeof value !== 'string' || !/^[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12}$/iu.test(value))
    throw new Error('演示文稿视图缺少有效的持有者标识');
  return value;
}

function pendingOperation<T>(result: T | Promise<T>): result is Promise<T> {
  return result instanceof Promise;
}

interface Users { clients: Set<string>; busy: number; idle?: () => void }
export class PptxEditorUse {
  private readonly users = new Map<string, Users>();
  private readonly opening = new Map<string, { path: string; controller: AbortController }>();

  // Only a new local editor request owns its parse. Once it resolves, an
  // already shared session must never be torn down by a late cancellation.
  async open(path: string, client: string, signal: AbortSignal, run: (signal: AbortSignal) => Promise<void>) {
    if (this.opening.has(client)) throw new Error('此视图正在打开演示文稿');
    const controller = new AbortController();
    this.opening.set(client, { path, controller });
    try { await run(AbortSignal.any([signal, controller.signal])) }
    finally { this.opening.delete(client) }
  }

  cancel(path: string, client: unknown) {
    const request = typeof client === 'string' ? this.opening.get(client) : undefined;
    if (!request || request.path !== path || request.controller.signal.aborted) return { cancelled: false };
    request.controller.abort();
    return { cancelled: true };
  }

  // A pending open holds the engine, but cannot take permanent ownership
  // until its refresh and preview have both succeeded.
  async acquire<T>(id: string, client: string, prepare: () => Promise<T>): Promise<T> {
    const users: Users = this.users.get(id) ?? { clients: new Set<string>(), busy: 0 };
    this.users.set(id, users);
    try {
      return await this.hold({id}, async () => {
        const result = await prepare();
        if (this.users.get(id) !== users) throw new Error('演示文稿已经关闭');
        users.clients.add(client);
        delete users.idle;
        return result;
      });
    } finally {
      if (!users.busy && !users.clients.size && this.users.get(id) === users) this.users.delete(id);
    }
  }

  hold<T>(args: Record<string, unknown>, run: () => Promise<T>): Promise<T>;
  hold<T>(args: Record<string, unknown>, run: () => T): T;
  hold<T>(args: Record<string, unknown>, run: () => T | Promise<T>): T | Promise<T> {
    const primary = typeof args.id === 'string' ? this.users.get(args.id) : undefined;
    const assembly = args.copy === 'pptx-assembly' && isList(args.sources) ? args.sources : undefined;
    if (!primary && !assembly) return run();
    const held = new Set<Users>();
    if (primary) held.add(primary);
    for (const source of assembly ?? []) {
      const user = isObject(source) && typeof source.id === 'string' && this.users.get(source.id);
      if (user) held.add(user);
    }
    for (const user of held) user.busy++;
    const release = () => {
      for (const user of held) {
        if (--user.busy || !user.idle) continue;
        const idle = user.idle;
        delete user.idle;
        idle();
      }
    };
    try {
      const value = run();
      if (pendingOperation(value)) return value.finally(release);
      release();
      return value;
    } catch (error) {
      release();
      throw error;
    }
  }

  detach(id: string, client: unknown, whenIdle?: () => void) {
    const users = this.users.get(id);
    if (!users || typeof client !== 'string' || !users.clients.delete(client)) return false;
    if (users.clients.size) return false;
    if (!users.busy) return true;
    setOptionalField(users, 'idle', whenIdle);
    return false;
  }

  forget(id: string) {
    const users = this.users.get(id);
    if (users) delete users.idle;
    this.users.delete(id);
  }
  clear() {
    for (const { controller } of this.opening.values()) controller.abort();
    this.opening.clear();
    for (const users of this.users.values()) delete users.idle;
    this.users.clear();
  }
}

export function hasPresentationReferences(state: State, id: string) {
  for (const entry of state.workbench ?? []) {
    if (entry.kind !== 'editors' && entry.kind !== 'composer') continue;
    const view = isObject(entry.value)?entry.value:undefined;
    const rows = entry.kind === 'editors' ? view?.files : view?.references;
    if (rows == null) continue;
    if (!isList(rows) || rows.some(row => isObject(row) && (row.resource === id || row.documentId === id))) return true;
  }
  return state.sessions.some(session => session.turns.some(turn =>
    [turn.input, ...turn.steps.flatMap(step => step.kind === 'supplement' ? [step.input] : [])]
      .some(input => input.references.some(item => item.kind === 'document' && item.documentId === id))));
}
