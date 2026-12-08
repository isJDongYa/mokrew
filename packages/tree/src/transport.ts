import { randomUUID } from 'node:crypto';
import { existsSync, readFileSync } from 'node:fs';
import { createServer, request as httpRequest } from 'node:http';
import { createServer as createSecureServer } from 'node:https';
import type { Server } from 'node:http';
import { join } from 'node:path';
import { eventReader } from '@mokrew/contracts/entries';
import type { EntryName, EventCursor } from '@mokrew/contracts/entries';
import { errorText, record } from '@mokrew/contracts/schema';
import type { ServerAddress, ServerOptions, ServerPlatform } from '@mokrew/contracts/server';
import { dataDirectory, storagePaths } from '@mokrew/storage';
import { RunningTree } from './startup.js';
import { installDirectory } from './installation.js';
export { dataDirectory, storagePaths } from '@mokrew/storage';

export type Client = {
  call<T = unknown>(action: string, args?: Record<string, unknown>, signal?: AbortSignal): Promise<T>;
  subscribe(changed: (cursor: EventCursor) => void, signal: AbortSignal): Promise<void>;
  close(): Promise<void>;
};

const listen: ServerPlatform['listen'] = (handler, options, tls) => {
  const listener = tls ? createSecureServer(tls, handler) : createServer(handler);
  return new Promise((resolve, reject) => {
    listener.once('error', reject);
    listener.listen(options, () => {
      listener.removeListener('error', reject);
      resolve(listener as Server);
    });
  });
};

export interface ServeOptions extends ServerOptions { browserHost?: import('@mokrew/contracts/environment').BrowserHost }

export class Host {
  private constructor(
    readonly runtime: RunningTree,
    readonly address: ServerAddress,
    readonly token: string,
  ) {}

  static async open(directory: string, options?: ServeOptions): Promise<Host> {
    const runtime = new RunningTree(directory, options?.browserHost);
    try {
      const listener = options && { host: options.host, port: options.port, cert: options.cert, key: options.key,
        desktopHostToken: options.browserHost ? options.desktopHostToken ?? randomUUID() : undefined };
      const { address, token } = await runtime.listen(listener, {
        listen,
        material: name => runtime.includesMaterial(name) ? join(installDirectory, name) : undefined,
      });
      return new Host(runtime, address, token);
    } catch (error) {
      await runtime.close().catch(() => undefined);
      throw error;
    }
  }

  close(): Promise<void> { return this.runtime.close() }
}

function localCall<T>(socketPath: string, token: string, entry: EntryName, action: string, args: Record<string, unknown>, signal?: AbortSignal): Promise<T> {
  return new Promise((resolve, reject) => {
    const payload = JSON.stringify({ action, args });
    const request = httpRequest({ socketPath, method: 'POST', path: '/api/action', signal,
      headers: { authorization: 'Bearer ' + token, 'x-mokrew-entry': entry,
        'content-type': 'application/json', 'content-length': Buffer.byteLength(payload) } },
    response => {
      const chunks: Buffer[] = [];
      response.on('data', value => chunks.push(Buffer.from(value)));
      response.on('error', reject);
      response.on('end', () => {
        try {
          const data = record(JSON.parse(Buffer.concat(chunks).toString('utf8')));
          if (response.statusCode !== 200) throw new Error(String(data.error ?? response.statusCode));
          resolve(data.result as T);
        } catch (error) { reject(error) }
      });
    });
    request.on('error', reject);
    request.end(payload);
  });
}
function localEvents(socketPath: string, token: string, entry: EntryName, changed: (cursor: EventCursor) => void, signal: AbortSignal): Promise<void> {
  return new Promise((resolve, reject) => {
    const request = httpRequest({ socketPath, method: 'GET', path: '/api/events', signal,
      headers: { authorization: 'Bearer ' + token, 'x-mokrew-entry': entry } }, response => {
      if (response.statusCode !== 200) {
        response.resume();
        reject(new Error('状态订阅失败 HTTP ' + String(response.statusCode)));
        return;
      }
      const consume = eventReader(changed);
      response.on('data', chunk => {
        try { consume(Buffer.from(chunk)) } catch (error) { response.destroy(); reject(error) }
      });
      response.once('error', reject);
      response.once('end', resolve);
    });
    request.once('error', reject);
    request.end();
  });
}

export async function connect(directory = dataDirectory(), entry: EntryName = 'cli'): Promise<Client | undefined> {
  const remote = process.env.MOKREW_RUNTIME_URL;
  if (remote) {
    const url = new URL('/api/action', remote);
    if (!['http:', 'https:'].includes(url.protocol)) throw new Error('运行端地址必须使用 HTTP 或 HTTPS');
    if (url.protocol === 'http:' && !['127.0.0.1', '[::1]', 'localhost'].includes(url.hostname)) {
      throw new Error('请使用 HTTPS 或通过 SSH 将本机端口转发到运行端');
    }
    const token = process.env.MOKREW_RUNTIME_TOKEN;
    if (!token) throw new Error('远程运行端需要 MOKREW_RUNTIME_TOKEN');
    const client: Client = {
      async call<T>(action: string, args = {}, signal?: AbortSignal) {
        const response = await fetch(url, { method: 'POST', redirect: 'error', signal,
          headers: { authorization: 'Bearer ' + token, 'x-mokrew-entry': entry, 'content-type': 'application/json' },
          body: JSON.stringify({ action, args }) });
        const data = record(await response.json());
        if (!response.ok) throw new Error(String(data.error ?? response.status));
        return data.result as T;
      },
      async subscribe(changed, signal) {
        const response = await fetch(new URL('/api/events', url), { method: 'GET', signal, redirect: 'error',
          headers: { authorization: 'Bearer ' + token, 'x-mokrew-entry': entry } });
        if (!response.ok || !response.body) throw new Error('状态订阅失败 HTTP ' + response.status);
        const reader = response.body.getReader();
        const consume = eventReader(changed);
        try {
          for (;;) {
            const next = await reader.read();
            if (next.done) return;
            consume(next.value);
          }
        } finally { await reader.cancel().catch(() => undefined); reader.releaseLock() }
      },
      async close() {},
    };
    await client.call('runtime.status', {}, AbortSignal.timeout(4000));
    return client;
  }
  const paths = storagePaths(directory);
  const address = paths.address;
  if (!existsSync(address)) return undefined;
  const { socket } = JSON.parse(readFileSync(address, 'utf8')) as ServerAddress;
  const token = readFileSync(paths.connection, 'utf8').trim();
  try {
    await localCall(socket, token, entry, 'runtime.status', {}, AbortSignal.timeout(4000));
  } catch (error) {
    if (error && typeof error === 'object' && 'code' in error && ['ENOENT', 'ECONNREFUSED'].includes(String(error.code))) return undefined;
    throw error;
  }
  return {
    call: (action, args = {}, signal) => localCall(socket, token, entry, action, args, signal),
    subscribe: (changed, signal) => localEvents(socket, token, entry, changed, signal),
    async close() {},
  };
}

export async function clientFor(entry: EntryName = 'cli', start?: ServeOptions): Promise<Client> {
  const directory = dataDirectory();
  const connected = await connect(directory, entry);
  if (connected) return connected;
  let host: Host;
  try {
    host = await Host.open(directory, start);
  } catch (error) {
    if (!/已由运行端|所有者已变化|正在恢复/.test(errorText(error))) throw error;
    for (let attempt = 0; attempt < 20; attempt += 1) {
      await new Promise(resolve => setTimeout(resolve, 50));
      const active = await connect(directory, entry);
      if (active) return active;
    }
    throw error;
  }
  return {
    call: async <T>(action: string, args?: Record<string, unknown>, signal?: AbortSignal) =>
      await host.runtime.dispatch(action, args, signal, entry) as T,
    subscribe(changed, signal) {
      return new Promise(resolve => {
        if (signal.aborted) { resolve(); return }
        const unsubscribe = host.runtime.subscribe(entry, changed);
        signal.addEventListener('abort', () => { unsubscribe(); resolve() }, { once: true });
        changed(host.runtime.cursor(entry));
      });
    },
    close: async () => { await host.close() },
  };
}
