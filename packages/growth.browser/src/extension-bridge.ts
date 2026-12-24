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
import { rejectIfAborted } from '@mokrew/contracts/diagnostics';
import { randomUUID } from 'node:crypto';
import { obj } from '@mokrew/contracts/json-values';
import { readResult } from './chrome-extension/protocol.js';
import type { Command, ExtensionInventory, Request, Selection } from './chrome-extension/protocol.js';
import { abortable } from './devtools.js';

type Result = ReturnType<typeof readResult>;
type Pending = { request: Request; sent: boolean; finish(error?: Error, value?: unknown): void };
type Peer = { id: string; seen: number; waiting?: () => void; pending: Map<string, Pending> };

export class ExtensionBridge {
  private readonly peers = new Map<string, Peer>();
  private readonly deadline = 45_000;
  private readonly check = setInterval(() => {
    for (const peer of this.peers.values()) if (Date.now() - peer.seen > this.deadline) this.leave(peer.id);
  }, 10_000);

  constructor(private readonly changed: () => void) { this.check.unref(); }

  join(): string {
    if (this.peers.size >= 12) throw new Error('本机浏览器扩展连接过多');
    const id = randomUUID();
    this.peers.set(id, { id, seen: Date.now(), pending: new Map<string, Pending>() });
    this.changed();
    return id;
  }
  get ready(): boolean { return this.peers.size > 0 }
  leave(id: string): void {
    const peer = this.peers.get(id);
    if (!peer) return;
    this.peers.delete(id);
    peer.waiting?.();
    for (const work of peer.pending.values()) work.finish(new Error('Chrome 扩展已断开'));
    this.changed();
  }
  close(): void {
    clearInterval(this.check);
    for (const id of this.peers.keys()) this.leave(id);
  }
  private peer(id: string): Peer {
    const peer = this.peers.get(id);
    if (!peer) throw new Error('Chrome 扩展连接已过期，请重新连接');
    peer.seen = Date.now();
    return peer;
  }

  async next(id: string, signal: AbortSignal): Promise<Request | null> {
    const peer = this.peer(id);
    const queued = () => {
      const work = [...peer.pending.values()].find(value => !value.sent);
      if (!work) return null;
      work.sent = true;
      return work.request;
    };
    const available = queued();
    if (available) return available;
    if (peer.waiting) throw new Error('Chrome 扩展已有一个接收请求');
    let timer: NodeJS.Timeout | undefined;
    try {
      await abortable(new Promise<void>(resolve => {
        peer.waiting = resolve;
        timer = setTimeout(resolve, 12_000);
      }), signal);
      return queued();
    } finally { peer.waiting = undefined; clearTimeout(timer); }
  }
  reply(id: string, message: unknown): void {
    const reply = obj(message);
    const peer = this.peer(id);
    const work = typeof reply.id === 'string' ? peer.pending.get(reply.id) : undefined;
    if (!work?.sent) return;
    work.finish(typeof reply.error === 'string' ? new Error(reply.error) : undefined, reply.result);
  }
  call(id: string, command: Extract<Command, { method: 'inventory' }>, signal: AbortSignal, timeout?: number): Promise<ExtensionInventory>;
  call(id: string, command: Extract<Command, { method: 'share' }>, signal: AbortSignal, timeout?: number): Promise<Selection>;
  call(id: string, command: Extract<Command, { method: 'tab.create' }>, signal: AbortSignal, timeout?: number): Promise<{ id: number }>;
  call(id: string, command: Command, signal: AbortSignal, timeout?: number): Promise<Result>;
  call(id: string, command: Command, signal: AbortSignal, timeout = 10_000): Promise<Result> {
    signal.throwIfAborted();
    const peer = this.peers.get(id);
    if (!peer) return Promise.reject(new Error('Chrome 扩展已断开'));
    if (peer.pending.size >= 24) return Promise.reject(new Error('Chrome 扩展还有未完成的操作'));
    const request = { id: randomUUID(), ...command };
    return new Promise<Result>((resolve, reject) => {
      const deadline = AbortSignal.any([signal, AbortSignal.timeout(timeout)]);
      const finish = (error?: unknown, value?: unknown) => {
        if (!peer.pending.delete(request.id)) return;
        deadline.removeEventListener('abort', expired);
        if (error) { reject(error); return; }
        try { resolve(readResult(command, value)); } catch (cause) { reject(cause); }
      };
      const expired = () => rejectIfAborted(deadline,finish);
      peer.pending.set(request.id, { request, sent: false, finish });
      deadline.addEventListener('abort', expired, { once: true });
      peer.waiting?.();
    });
  }

  async locate(targets: Set<string>, signal: AbortSignal): Promise<string | undefined> {
    if (!targets.size) return undefined;
    const matches = await Promise.all([...this.peers.keys()].map(async id => {
      try {
        const state = await this.call(id, { method: 'inventory', params: {} }, signal, 2500);
        return state.tabs.some(tab => targets.has(tab.target)) ? id : undefined;
      } catch { return undefined }
    }));
    const candidates = matches.filter(Boolean);
    return candidates.length === 1 ? candidates[0] : undefined;
  }
  has(id: string | undefined): id is string { return id !== undefined && this.peers.has(id); }
}
