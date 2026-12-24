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
import type { WindowEnvironment } from '@mokrew/contracts/environment';
import { decodeJson, obj, str } from '@mokrew/contracts/json-values';
import type { Obj } from '@mokrew/contracts/json-values';

export const loopback = new Set(['127.0.0.1', 'localhost', '[::1]']);
export type PageCommands = { send(method: string, params?: Obj): Promise<Obj> };

export function abortable<T>(task: Promise<T>, signal: AbortSignal): Promise<T> {
  return new Promise((resolve, reject) => {
    const abort = () => rejectIfAborted(signal,reject);
    if (signal.aborted) abort();
    else signal.addEventListener('abort', abort, { once: true });
    void task.then(resolve, reject).finally(() => signal.removeEventListener('abort', abort));
  });
}

export class Wire {
  private readonly sends = new Map<number, { resolve(reply: Obj): void; reject(error: unknown): void }>();
  private readonly socket: WebSocket;
  private sequence = 0;
  onClose?: () => void;
  onEvent?: (method: string, params: Obj) => void;

  private constructor(window: WindowEnvironment, address: string) {
    const url = new URL(address);
    if (!['ws:', 'wss:'].includes(url.protocol) || !loopback.has(url.hostname) || url.username || url.password) {
      throw new Error('Chrome 调试端点无效');
    }
    this.socket = window.debugPage(url);
    this.socket.addEventListener('message', (event: MessageEvent<unknown>) => {
      let frame: Obj;
      try { frame = decodeJson(String(event.data),obj) } catch { return }
      if (typeof frame.id === 'number') {
        const request = this.sends.get(frame.id);
        if (frame.error) request?.reject(new Error(str(obj(frame.error).message) ?? '页面操作失败'));
        else request?.resolve(obj(frame.result));
      } else if (!frame.sessionId && typeof frame.method === 'string') {
        this.onEvent?.(frame.method, obj(frame.params));
      }
    });
    this.socket.addEventListener('close', () => {
      for (const request of this.sends.values()) request.reject(new Error('Chrome 已断开连接'));
      this.onClose?.();
    });
  }
  static async connect(window: WindowEnvironment, address: string, signal: AbortSignal): Promise<Wire> {
    signal.throwIfAborted();
    const endpoint = new Wire(window, address);
    try {
      await new Promise<void>((resolve, reject) => {
        const finish = () => {
          signal.removeEventListener('abort', abort);
          endpoint.socket.removeEventListener('open', opened);
          endpoint.socket.removeEventListener('error', failed);
          endpoint.socket.removeEventListener('close', failed);
        };
        const abort = () => { finish(); rejectIfAborted(signal,reject) };
        const opened = () => { finish(); resolve() };
        const failed = () => { finish(); reject(new Error('无法连接 Chrome')) };
        signal.addEventListener('abort', abort, { once: true });
        endpoint.socket.addEventListener('open', opened);
        endpoint.socket.addEventListener('error', failed);
        endpoint.socket.addEventListener('close', failed);
      });
      return endpoint;
    } catch (error) { endpoint.close(); throw error }
  }
  get connected(): boolean { return this.socket.readyState === WebSocket.OPEN }
  send(method: string, params: Obj = {}, sessionId?: string, signal = AbortSignal.timeout(12_000)): Promise<Obj> {
    if (!this.connected) return Promise.reject(new Error('Chrome 已断开连接'));
    const id = ++this.sequence;
    return new Promise((resolve, reject) => {
      signal.throwIfAborted();
      const finish = () => { signal.removeEventListener('abort', abort); this.sends.delete(id) };
      const abort = () => { finish(); rejectIfAborted(signal,reject) };
      this.sends.set(id, {
        resolve: reply => { finish(); resolve(reply) },
        reject: error => { finish(); reject(error) },
      });
      signal.addEventListener('abort', abort, { once: true });
      try { this.socket.send(JSON.stringify({ id, method, params, sessionId })) }
      catch (error) { finish(); reject(error) }
    });
  }
  close(): void { this.socket.close() }
}
