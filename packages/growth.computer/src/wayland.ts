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
import { isObject } from '@mokrew/contracts/field-values';
import { once } from 'node:events';
import type { ProcessEnvironment } from '@mokrew/contracts/environment';

type Data = Record<string, unknown>;

export function waylandSession(env: NodeJS.ProcessEnv): boolean {
  return env.XDG_SESSION_TYPE?.toLowerCase() === 'wayland' || Boolean(env.WAYLAND_DISPLAY || env.WAYLAND_SOCKET);
}

export class WaylandComputer {
  private child: ReturnType<WaylandComputer['start']> | undefined;
  private queue: Promise<unknown> = Promise.resolve();
  private closing = false;

  constructor(private readonly spawn: ProcessEnvironment['spawn'], private readonly python: string,
    private readonly script: string) {}

  call(request: Data, signal: AbortSignal): Promise<Data> {
    const response = this.queue.then(() => this.exchange(request, signal));
    this.queue = response.catch(() => undefined);
    return response;
  }

  private start() {
    const child = this.spawn(this.python, ['-I', this.script], { stdio: ['pipe', 'pipe', 'ignore'] });
    this.child = child;
    child.stdin.on('error', () => {});
    child.on('error', () => {});
    child.once('close', () => { if (this.child === child) this.child = undefined });
    return child;
  }

  private exchange(request: Data, signal: AbortSignal): Promise<Data> {
    signal.throwIfAborted();
    if (this.closing) throw new Error('Wayland 桌面驱动已关闭。');
    const child = this.child ?? this.start();
    const timeLimit = AbortSignal.timeout(request.action === 'request' ? 100_000 : 25_000);
    const deadline = AbortSignal.any([signal, timeLimit]);
    return new Promise<Data>((resolve, reject) => {
      let buffer = '';
      const terminate = () => {
        if (this.child === child) this.child = undefined;
        child.kill();
      };
      const end = (error?: unknown, value?: Data) => {
        child.stdout.removeListener('data', receive);
        child.removeListener('close', stopped);
        child.removeListener('error', stopped);
        deadline.removeEventListener('abort', abort);
        if (error!==undefined) reject(error);
        else if (value)resolve(value);
        else reject(new Error('Wayland 桌面驱动响应无效。'));
      };
      const stopped = () => end(new Error('Wayland 桌面驱动已退出。'));
      const abort = () => {
        terminate();
        if(!rejectIfAborted(signal,end))end(new DOMException('Wayland 桌面驱动未及时返回结果。', 'TimeoutError'));
      };
      const receive = (chunk: string) => {
        buffer += chunk;
        if (buffer.length > 1_048_576) {
          terminate();
          end(new Error('Wayland 桌面驱动返回的结果超出大小限制。'));
          return;
        }
        const newline = buffer.indexOf('\n');
        if (newline === -1) return;
        try {
          const reply: unknown = JSON.parse(buffer.slice(0, newline));
          if (!isObject(reply)) throw new Error('Wayland 桌面驱动响应无效。');
          end(typeof reply.error === 'string' ? new Error(reply.error.slice(0, 1000)) : undefined, reply);
        } catch (error) {
          terminate();
          end(error instanceof Error ? error : new Error(String(error)));
        }
      };
      child.stdout.setEncoding('utf8').on('data', receive);
      child.once('close', stopped);
      child.once('error', stopped);
      deadline.addEventListener('abort', abort, { once: true });
      child.stdin.write(JSON.stringify(request) + '\n', error => { if (error) stopped() });
    });
  }

  async close(): Promise<void> {
    this.closing = true;
    const child = this.child;
    if (!child) return;
    const done = once(child, 'close').then(() => undefined, () => undefined);
    const escalation = setTimeout(() => child.kill('SIGKILL'), 5000);
    child.stdin.end();
    child.kill();
    try { await done } finally { clearTimeout(escalation) }
  }
}
