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
import { decodeJson, isJsonValue, type JsonValue } from '@mokrew/contracts/json-values';
import { Socket, createConnection } from 'node:net';
import { errorText, record } from '@mokrew/contracts/schema';

type Fields = Record<string, unknown>;
type Handler = (method: string, args: Fields) => unknown;
type Pending = { resolve(value: JsonValue | undefined): void; reject(error: Error): void; timeout: NodeJS.Timeout };
const maximumFrame = 96 * 1024 * 1024;

export class RuntimeChannel {
  private sequence = 0;
  private pending = new Map<number, Pending>();
  private buffer = '';
  readonly closed: Promise<void>;

  constructor(private readonly socket: Socket, private readonly handler: Handler) {
    socket.setEncoding('utf8');
    socket.on('data', this.receive);
    socket.on('error', () => socket.destroy());
    this.closed = new Promise(resolve => socket.once('close', () => {
      for (const { reject, timeout } of this.pending.values()) {
        clearTimeout(timeout);
        reject(new Error('本机运行端连接已关闭'));
      }
      this.pending.clear();
      resolve();
    }));
  }

  get active(): boolean { return !this.socket.destroyed }

  call(method: string, args: Fields = {}, timeoutMs = 30_000): Promise<JsonValue | undefined> {
    if (!this.active) return Promise.reject(new Error('本机运行端连接已关闭'));
    const id = ++this.sequence;
    return new Promise((resolve, reject) => {
      const timeout = setTimeout(() => {
        this.pending.delete(id);
        reject(new Error('本机运行端响应超时'));
      }, timeoutMs);
      timeout.unref();
      this.pending.set(id, { resolve, reject, timeout });
      try { this.send({ id, method, args }) } catch (error) {
        clearTimeout(timeout);
        this.pending.delete(id);
        reject(error);
      }
    });
  }

  close(): void { this.socket.destroy() }
  end(): void { this.socket.end() }

  private send(value: Fields): void {
    if (this.active) this.socket.write(JSON.stringify(value) + '\n');
  }

  private receive = (chunk: string): void => {
    this.buffer += chunk;
    if (this.buffer.length > maximumFrame) { this.close(); return }
    let end: number;
    try {
      while ((end = this.buffer.indexOf('\n')) >= 0) {
        const line = this.buffer.slice(0, end);
        this.buffer = this.buffer.slice(end + 1);
        const message = decodeJson(line, record);
        if (typeof message.id !== 'number') throw new Error('运行端消息身份无效');
        if (typeof message.method === 'string') {
          const { id, method } = message;
          Promise.resolve().then(() => this.handler(method, record(message.args)))
            .then(result => this.send({ id, result }))
            .catch((error: unknown) => this.send({ id, error: errorText(error) }));
          continue;
        }
        const pending = this.pending.get(message.id);
        if (!pending) continue;
        this.pending.delete(message.id);
        clearTimeout(pending.timeout);
        if (typeof message.error === 'string') pending.reject(new Error(message.error));
        else if (message.result === undefined || isJsonValue(message.result)) pending.resolve(message.result);
        else pending.reject(new Error('运行端响应无效'));
      }
    } catch { this.close() }
  };
}

export function openRuntimeChannel(path: string, handle: Handler = () => { throw new Error('此入口不接收运行端操作') }): Promise<RuntimeChannel> {
  return new Promise((resolve, reject) => {
    const socket = createConnection(path);
    const failed = (error: Error) => { socket.destroy(); reject(error) };
    socket.once('error', failed);
    socket.once('connect', () => {
      socket.off('error', failed);
      resolve(new RuntimeChannel(socket, handle));
    });
  });
}
