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
import { omitUndefined } from '@mokrew/contracts/field-values';
import { decodeJson, type JsonValue } from '@mokrew/contracts/json-values';
import { randomUUID } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { createServer, request as httpRequest } from 'node:http';
import { createServer as createSecureServer } from 'node:https';
import { eventReader } from '@mokrew/contracts/entries';
import type { EntryName, EventCursor } from '@mokrew/contracts/entries';
import { readActionReply, readServerAddress } from '@mokrew/contracts/action-results';
import type { ServerAddress, ServerOptions, ServerPlatform } from '@mokrew/contracts/server';
import { dataDirectory, storagePaths } from '@mokrew/storage';
import { RunningTree } from './startup.js';
export { dataDirectory, storagePaths } from '@mokrew/storage';

// Only read-only callers may retry after a disconnect. A write can have succeeded
// even if we never received its response.
export function connectionInterrupted(error: unknown): boolean {
  if (!(error instanceof Error)) return false;
  const cause = error.cause;
  const code = 'code' in error ? error.code : cause && typeof cause === 'object' && 'code' in cause ? cause.code : undefined;
  return error.name === 'TimeoutError' || (error.name === 'AbortError' && cause instanceof Error && cause.name === 'TimeoutError')
    || error instanceof TypeError && /fetch failed|terminated/iu.test(error.message)
    || ['ENOENT', 'ECONNRESET', 'ECONNREFUSED', 'ETIMEDOUT', 'EPIPE', 'ENETUNREACH', 'EHOSTUNREACH',
      'UND_ERR_SOCKET', 'UND_ERR_CONNECT_TIMEOUT'].includes(String(code));
}

export type Client = {
  call(action: string, args?: Record<string, unknown>, signal?: AbortSignal): Promise<JsonValue | undefined>;
  subscribe(changed: (cursor: EventCursor) => void, signal: AbortSignal): Promise<void>;
  close(): Promise<void>;
};

export interface ClientRoute {
  scope: string;
  route?: string;
}

const listen: ServerPlatform['listen'] = (handler, options, tls) => {
  const listener = tls ? createSecureServer(tls, handler) : createServer(handler);
  return new Promise((resolve, reject) => {
    listener.once('error', reject);
    listener.listen(options, () => {
      listener.removeListener('error', reject);
      resolve(listener);
    });
  });
};

export interface ServeOptions extends ServerOptions {
  browserHost?: import('@mokrew/contracts/environment').BrowserHost;
  runtimeInfo?: ServerPlatform['runtimeInfo'];
  activeDesktopHostToken?: ServerPlatform['desktopHostToken'];
  trackConnection?: ServerPlatform['trackConnection'];
  connections?: ServerPlatform['connections'];
}

export class Host {
  private constructor(
    readonly runtime: RunningTree,
    readonly address: ServerAddress,
    readonly token: string,
  ) {}

  static async open(directory: string, options?: ServeOptions): Promise<Host> {
    const runtime = await RunningTree.open(directory, options?.browserHost);
    try {
      const listener = options && omitUndefined({ host: options.host, port: options.port, cert: options.cert, key: options.key,
        desktopHostToken: options.browserHost && !options.activeDesktopHostToken ? options.desktopHostToken ?? randomUUID() : undefined });
      const { address, token } = await runtime.listen(listener, omitUndefined({
        listen,
        material: runtime.browserMaterial,
        runtimeInfo: options?.runtimeInfo,
        desktopHostToken: options?.activeDesktopHostToken,
        trackConnection: options?.trackConnection,
        connections: options?.connections,
      }));
      return new Host(runtime, address, token);
    } catch (error) {
      await runtime.close().catch(() => undefined);
      throw error;
    }
  }

  close(): Promise<void> { return this.runtime.close() }
}

function localCall(socketPath: string, headers: Record<string, string>, action: string, args: Record<string, unknown>, signal?: AbortSignal): Promise<JsonValue | undefined> {
  return new Promise((resolve, reject) => {
    const payload = JSON.stringify({ action, args });
    // An idle pipe can close while the client is doing synchronous work. Open a
    // fresh local connection instead of risking a stale write or replaying it.
    const request = httpRequest({ socketPath, agent: false, method: 'POST', path: '/api/action', signal,
      headers: { ...headers, 'content-type': 'application/json', 'content-length': Buffer.byteLength(payload) } },
    response => {
      const chunks: Buffer[] = [];
      response.on('data', (value: Buffer) => chunks.push(Buffer.from(value)));
      response.on('error', reject);
      response.on('end', () => {
        try {
          const data = decodeJson(Buffer.concat(chunks).toString('utf8'), readActionReply);
          if (response.statusCode !== 200) throw new Error(String(data.error ?? response.statusCode));
          resolve(data.result);
        } catch (error) { reject(error) }
      });
    });
    request.on('error', reject);
    request.end(payload);
  });
}
function localEvents(socketPath: string, headers: Record<string, string>, changed: (cursor: EventCursor) => void, signal: AbortSignal): Promise<void> {
  return new Promise((resolve, reject) => {
    const request = httpRequest({ socketPath, agent: false, method: 'GET', path: '/api/events', signal, headers }, response => {
      if (response.statusCode !== 200) {
        response.resume();
        reject(new Error('状态订阅失败 HTTP ' + String(response.statusCode)));
        return;
      }
      const consume = eventReader(changed);
      response.on('data', (chunk: Buffer) => {
        try { consume(Buffer.from(chunk)) } catch (error) { response.destroy(); reject(error) }
      });
      response.once('error', reject);
      response.once('end', resolve);
    });
    request.once('error', reject);
    request.end();
  });
}

export async function connect(directory = dataDirectory(), entry: EntryName = 'cli', route?: ClientRoute): Promise<Client | undefined> {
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
      async call(action: string, args = {}, signal?: AbortSignal) {
        const response = await fetch(url, { method: 'POST', redirect: 'error', ...(signal !== undefined && { signal }),
          headers: { authorization: 'Bearer ' + token, 'x-mokrew-entry': entry, 'content-type': 'application/json' },
          body: JSON.stringify({ action, args }) });
        const data = decodeJson(await response.text(), readActionReply);
        if (!response.ok) throw new Error(String(data.error ?? response.status));
        return data.result;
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
  return connectLocal(directory, entry, route);
}

export function readLocalEndpoint(directory: string): { address: ServerAddress; token: string } | undefined {
  const paths = storagePaths(directory);
  try {
    return { address: decodeJson(readFileSync(paths.address, 'utf8'), readServerAddress),
      token: readFileSync(paths.connection, 'utf8').trim() };
  } catch (error) {
    if (error && typeof error === 'object' && 'code' in error && error.code === 'ENOENT') return undefined;
    throw error;
  }
}

export async function connectLocal(directory: string, entry: EntryName = 'cli', route?: ClientRoute): Promise<Client | undefined> {
  const endpoint = readLocalEndpoint(directory);
  if (!endpoint) return undefined;
  const { address: { socket }, token } = endpoint;
  const headers: Record<string, string> = { authorization: 'Bearer ' + token, 'x-mokrew-entry': entry };
  if (route) headers['x-mokrew-client-scope'] = route.scope;
  try {
    await localCall(socket, headers, 'runtime.status', {}, AbortSignal.timeout(4000));
  } catch (error) {
    if (error && typeof error === 'object' && 'code' in error && ['ENOENT', 'ECONNREFUSED'].includes(String(error.code))) return undefined;
    throw error;
  }
  const routed = route?.route ? { ...headers, 'x-mokrew-target': route.route } : headers;
  // A restarted service publishes a new socket. Invalidate the cached address,
  // retaining the original identity and routing scope. Never replay the failed call.
  let address: string | undefined = socket;
  const resolve = () => {
    if (address) return address;
    const next = readLocalEndpoint(directory);
    if (!next) throw Object.assign(new Error('本机运行端未启动'), { code: 'ECONNREFUSED' });
    if (next.token !== token) throw new Error('运行端身份已变化，请重新连接');
    return address = next.address.socket;
  };
  return {
    async call(action: string, args = {}, signal?: AbortSignal) {
      const target = resolve();
      try { return await localCall(target, routed, action, args, signal) }
      catch (error) {
        if (address === target && connectionInterrupted(error)) address = undefined;
        throw error;
      }
    },
    async subscribe(changed, signal) {
      const target = resolve();
      try { await localEvents(target, routed, changed, signal) }
      finally { if (address === target) address = undefined }
    },
    async close() {},
  };
}
