import { createHash, randomBytes, timingSafeEqual } from 'node:crypto';
import { chmodSync, existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, statSync, unlinkSync } from 'node:fs';
import { createServer, request as httpRequest } from 'node:http';
import { createServer as createSecureServer } from 'node:https';
import type { IncomingMessage, Server, ServerResponse } from 'node:http';
import { tmpdir } from 'node:os';
import { createRequire } from 'node:module';
import { extname, join } from 'node:path';
import { pipeline } from 'node:stream/promises';
import { unzipSync } from 'fflate';
import { entryName, eventReader } from '@mokrew/contracts/entries';
import type { EntryName, EventCursor } from '@mokrew/contracts/entries';
import { themeCss } from '@mokrew/workbench/theme/theme';
import { errorText, record, string } from '@mokrew/contracts/schema';
import { officePasswordRequiredCode, pdfCertificateRequiredCode, pdfPasswordRequiredCode, pptxModifyPasswordRequiredCode } from '@mokrew/contracts/document-engine';
import { pdfExternalXrefName, pdfExternalXrefRequiredCode } from '@mokrew/contracts/pdf-protection';
import { isOfficeSaveConflictCode } from '@mokrew/contracts/document-version';
import { RunningTree } from './startup.js';
import { installDirectory } from './installation.js';
import { atomicWrite, dataDirectory, storagePaths } from '@mokrew/storage';
export { dataDirectory, storagePaths } from '@mokrew/storage';

const webAssets = 'node_modules/@mokrew/growth.web/assets/';
const vendor = createRequire(import.meta.url);
const artBorderArchive = 'node_modules/@mokrew/growth.document.docx/assets/ooxml-art-borders/OfficeOpenXML-WordprocessingMLArtBorders.zip';
let wordArtBorders: Record<string, Uint8Array> | undefined;
type Address = { pid: number; socket: string; url?: string };

export type Client = {
  call<T = unknown>(action: string, args?: Record<string, unknown>, signal?: AbortSignal): Promise<T>;
  subscribe(changed: (cursor: EventCursor) => void, signal: AbortSignal): Promise<void>;
  close(): Promise<void>;
};

function authorized(req: IncomingMessage, token: string): boolean {
  const value = req.headers.authorization;
  if (!value?.startsWith('Bearer ')) return false;
  const sent = Buffer.from(value.slice(7));
  const expected = Buffer.from(token);
  return sent.length === expected.length && timingSafeEqual(sent, expected);
}

function trustedOrigin(req: IncomingMessage): boolean {
  if (!req.headers.origin) return true;
  try {
    return new URL(req.headers.origin).host === req.headers.host
      && (req.headers['sec-fetch-site'] === undefined || req.headers['sec-fetch-site'] === 'same-origin');
  } catch { return false }
}

function json(response: ServerResponse, status: number, body: unknown): void {
  if (response.destroyed || response.writableEnded) return;
  response.writeHead(status, { 'content-type': 'application/json; charset=utf-8', 'cache-control': 'no-store' });
  response.end(JSON.stringify(body));
}
async function bodyOf(request: IncomingMessage, limit = 150 * 1024 * 1024): Promise<unknown> {
  const chunks: Buffer[] = [];
  let size = 0;
  for await (const chunk of request) {
    const bytes = Buffer.from(chunk);
    size += bytes.length;
    if (size > limit) throw new Error('请求内容超过限制');
    chunks.push(bytes);
  }
  return JSON.parse(Buffer.concat(chunks).toString('utf8'));
}
function staticFile(path: string, response: ServerResponse, includes: (name: string) => boolean): boolean {
  if (path === '/theme.css') {
    response.writeHead(200, { 'content-type': 'text/css; charset=utf-8', 'cache-control': 'no-cache' });
    response.end(themeCss());
    return true;
  }
  const art = /^\/office-art-borders\/([A-Za-z0-9]+_(?:top|bottom|left|right|topLeft|topRight|bottomLeft|bottomRight)\.png)$/u.exec(path);
  if (art && includes(artBorderArchive)) {
    wordArtBorders ??= unzipSync(readFileSync(join(installDirectory, artBorderArchive)));
    const body = wordArtBorders[art[1]!];
    if (!body) return false;
    response.writeHead(200, { 'content-type': 'image/png', 'cache-control': 'no-cache' });
    response.end(body);
    return true;
  }
  const mime: Record<string, string> = {
    '.html': 'text/html; charset=utf-8', '.css': 'text/css; charset=utf-8',
    '.js': 'text/javascript; charset=utf-8', '.mjs': 'text/javascript; charset=utf-8',
    '.svg': 'image/svg+xml', '.json': 'application/json', '.woff': 'font/woff', '.woff2': 'font/woff2',
    '.ttf': 'font/ttf', '.wasm': 'application/wasm',
  };
  let file: string | undefined;
  const lockedFile = (name: string) => includes(name) ? join(installDirectory, name) : undefined;
  if (path === '/') file = lockedFile(webAssets + 'index.html');
  else if (/^\/[a-z0-9.-]+\.(?:css|svg)$/u.test(path)) file = lockedFile(webAssets + path.slice(1));
  else if (/^\/file-icons\/(?:theme\.json|[\w.-]+\.svg)$/u.test(path)) file = lockedFile(webAssets + path.slice(1));
  else if (/^\/editor-fonts\/(?:FiraCode-(?:Retina|Bold)|Sarasa(?:Ui|Fixed)SC-(?:Regular|Bold))\.woff2$/u.test(path)) {
    file = lockedFile(webAssets + path.slice(1));
  }
  else if (/^\/preview-mermaid\/(?:mermaid\.esm\.min|chunks\/mermaid\.esm\.min\/[\w-]+)\.mjs$/u.test(path)) file = lockedFile(webAssets + path.slice(1));
  else if (path.startsWith('/_pkg/')) {
    const match = path.match(/^\/_pkg\/(growth\.web|workbench|contracts|document)\/dist\/([\w./-]+)$/u);
    if (!match || match[2]!.split('/').some(part => !part || part === '.' || part === '..')) return false;
    const source = match[2]!;
    file = lockedFile('node_modules/@mokrew/' + match[1] + '/dist/' + (source.endsWith('.js') ? source : source + '.js'));
  } else if (path.startsWith('/vendor/')) {
    const resources: Record<string, string> = {
      'purify.js': 'dompurify/dist/purify.min.js',
      'xterm.js': '@xterm/xterm/lib/xterm.js', 'xterm.css': '@xterm/xterm/css/xterm.css',
      'fit.js': '@xterm/addon-fit/lib/addon-fit.js',
    };
    const directories: Record<string, string> = {
      monaco: 'monaco-editor/min', katex: 'katex/dist', icons: 'lucide-static/icons', pdf: 'pdfjs-dist',
    };
    const name = path.slice('/vendor/'.length);
    const [area, ...parts] = name.split('/');
    let target = resources[name];
    if (!target && area && Object.hasOwn(directories, area) && parts.length && parts.every(part => /^[\w.-]+$/.test(part) && !['.', '..'].includes(part))) {
      target = [directories[area], ...parts].join('/');
    }
    if (target) {
      const dependency = target.split('/').slice(0, target.startsWith('@') ? 2 : 1).join('/');
      file = vendor.resolve.paths(dependency)?.map(directory => join(directory, target!)).find(path => existsSync(path));
    }
  }
  if (!file || !existsSync(file) || !statSync(file).isFile()) return false;
  const body = readFileSync(file);
  const map = path === '/' ? body.toString('utf8').match(/<script type="importmap">([\s\S]*?)<\/script>/u)?.[1] : undefined;
  const script = map ? " script-src 'self' 'sha256-" + createHash('sha256').update(map).digest('base64') + "';" : '';
  response.writeHead(200, {
    'content-type': mime[extname(file)] ?? 'application/octet-stream',
    'cache-control': 'no-cache',
    'content-security-policy': "default-src 'self';" + script
      + " img-src 'self' blob: data:; media-src 'self' blob:; style-src 'self' 'unsafe-inline'; worker-src 'self' blob:; frame-ancestors 'none'; base-uri 'none'; object-src 'none'",
  });
  response.end(body);
  return true;
}

function handle(runtime: RunningTree, token: string, httpEnabled: boolean) {
  return async (req: IncomingMessage, res: ServerResponse): Promise<void> => {
    res.setHeader('x-content-type-options', 'nosniff');
    res.setHeader('referrer-policy', 'no-referrer');
    const path = new URL(req.url ?? '/', 'http://localhost').pathname;
    if (httpEnabled && req.method === 'GET' && !path.startsWith('/api/') && staticFile(path, res, runtime.includesMaterial)) return;
    const cancellation = new AbortController();
    res.once('close', () => {
      if (!res.writableFinished) cancellation.abort(new Error('连接已断开'));
    });
    if (httpEnabled && req.method === 'POST' && path === '/api/peer') {
      const key = req.headers.authorization?.match(/^Bearer ([\w-]{43})$/u)?.[1];
      const identity = req.headers['x-mokrew-tree'];
      if (!key || typeof identity !== 'string' || !trustedOrigin(req)) { json(res, 401, { error: 'Peer 连接身份无效' }); return }
      try {
        const input = record(await bodyOf(req, 8192));
        json(res, 200, { result: await runtime.acceptPeer(identity, key, input, cancellation.signal) });
      } catch (error) {
        const retry = error instanceof Error && 'status' in error && error.status === 409;
        json(res, retry ? 409 : 403, { error: errorText(error) });
      }
      return;
    }
    if (!authorized(req, token) || !trustedOrigin(req)) { json(res, 401, { error: '连接身份或来源无效' }); return }
    try {
      const entry = entryName(req.headers['x-mokrew-entry'] ?? (httpEnabled ? 'web' : 'cli'));
      if (!entry) { json(res, 400, { error: '入口声明无效' }); return }
      if (req.method === 'POST' && path === '/api/action') {
        const document = record(await bodyOf(req));
        const result = await runtime.dispatch(string(document.action, '操作 ID'), document.args ?? {}, cancellation.signal, entry);
        json(res, 200, { result });
        return;
      }
      if (req.method === 'GET' && path === '/api/events') {
        const current = runtime.cursor(entry);
        res.writeHead(200, { 'content-type': 'text/event-stream', 'cache-control': 'no-store', 'x-accel-buffering': 'no' });
        let latest = current;
        let sent = -1;
        const flush = () => {
          if (res.destroyed || res.writableEnded || res.writableNeedDrain || sent === latest.sequence) return;
          sent = latest.sequence;
          res.write('id: ' + latest.boot + ':' + sent + '\nevent: update\ndata: ' + JSON.stringify(latest) + '\n\n');
        };
        const unsubscribe = runtime.subscribe(entry, cursor => { latest = cursor; flush() });
        res.on('drain', flush);
        const timer = setInterval(() => { if (!res.writableNeedDrain) res.write(': keepalive\n\n') }, 15000);
        res.once('close', () => { clearInterval(timer); unsubscribe() });
        flush();
        return;
      }
      const asset = path.match(/^\/api\/resource\/([a-f0-9-]{36})$/);
      if (req.method === 'GET' && asset?.[1]) {
        const { asset: resource, size, body } = runtime.asset(asset[1], cancellation.signal, entry);
        const safeImage = ['image/png', 'image/jpeg', 'image/webp', 'image/gif'].includes(resource.mime);
        res.writeHead(200, {
          'content-type': safeImage ? resource.mime : 'application/octet-stream',
          'content-disposition': (safeImage ? 'inline' : 'attachment') + "; filename*=UTF-8''" + encodeURIComponent(resource.name),
          'content-length': size, 'cache-control': 'no-store',
        });
        await pipeline(body, res, { signal: cancellation.signal });
        return;
      }
      json(res, 404, { error: '找不到相应入口' });
    } catch (error) {
      if (res.headersSent) res.destroy();
      else if (error instanceof Error && 'code' in error && isOfficeSaveConflictCode(error.code))
        json(res, 409, { error: errorText(error), code: error.code });
      else if (error instanceof Error && 'code' in error && error.code === pdfExternalXrefRequiredCode
        && 'fileName' in error && typeof error.fileName === 'string' && pdfExternalXrefName.test(error.fileName))
        json(res, 400, { error: errorText(error), code: error.code, fileName: error.fileName });
      else if (error instanceof Error && 'code' in error && (error.code === pdfPasswordRequiredCode || error.code === pdfCertificateRequiredCode
        || error.code === officePasswordRequiredCode || error.code === pptxModifyPasswordRequiredCode))
        json(res, 400, { error: errorText(error), code: error.code });
      else json(res, 400, { error: errorText(error) });
    }
  };
}

function listen(server: Server, options: { path: string } | { host: string; port: number }): Promise<void> {
  return new Promise((resolve, reject) => {
    const onError = (error: Error) => reject(error);
    server.once('error', onError);
    server.listen(options, () => { server.removeListener('error', onError); resolve() });
  });
}
function closeServer(server: Server): Promise<void> {
  return new Promise(resolve => { server.close(() => resolve()); server.closeAllConnections() });
}

export interface ServeOptions { host?: string; port?: number; cert?: string; key?: string; browserHost?: import('@mokrew/contracts/environment').BrowserHost }

export class Host {
  private constructor(
    readonly runtime: RunningTree,
    readonly address: Address,
    readonly token: string,
    private readonly servers: Server[],
    private readonly temp?: string,
  ) {}
  private closeTask?: Promise<void>;

  static async open(directory: string, options?: ServeOptions): Promise<Host> {
    const runtime = new RunningTree(directory, options?.browserHost);
    const canonical = runtime.directory;
    let temp: string | undefined;
    const servers: Server[] = [];
    try {
      await runtime.prepare();
      const paths = runtime.store.paths;
      const connection = paths.connection;
      if (!existsSync(connection)) atomicWrite(connection, randomBytes(32).toString('base64url'));
      const token = readFileSync(connection, 'utf8').trim();
      if (!token || (process.platform !== 'win32' && (statSync(connection).mode & 0o077) !== 0)) {
        throw new Error('连接凭据无效');
      }
      let socket: string;
      if (process.platform === 'win32') {
        socket = '\\\\.\\pipe\\mokrew-' + createHash('sha256').update(canonical).digest('hex').slice(0, 20);
      } else {
        const ipc = join(paths.run, 'ipc');
        const fits = Buffer.byteLength(join(ipc, 'xxxxxx', 'runtime.sock')) < 100;
        const base = fits ? ipc : join(process.platform === 'darwin' ? '/tmp' : tmpdir(), 'mokrew-' + process.getuid!());
        mkdirSync(base, { recursive: true, mode: 0o700 });
        const info = statSync(base);
        if (info.uid !== process.getuid!() || (info.mode & 0o077) !== 0) throw new Error('本机通信目录权限无效');
        temp = mkdtempSync(join(base, 'ipc-'));
        socket = join(temp, 'runtime.sock');
      }
      const local = createServer((req, res) => { void handle(runtime, token, false)(req, res) });
      await listen(local, { path: socket });
      servers.push(local);
      if (process.platform !== 'win32') chmodSync(socket, 0o600);
      const address: Address = { pid: process.pid, socket };
      {
        const listener = options ?? { port: 0 };
        const handler = handle(runtime, token, true);
        const secure = Boolean(listener.cert || listener.key);
        const host = listener.host ?? '127.0.0.1';
        if (secure && !(listener.cert && listener.key)) throw new Error('TLS 需要证书和私钥');
        if (!secure && !['127.0.0.1', '::1', 'localhost'].includes(host)) {
          throw new Error('非本机监听需要 TLS 证书和私钥');
        }
        const server = secure
          ? createSecureServer({ cert: readFileSync(listener.cert!), key: readFileSync(listener.key!) }, (req, res) => { void handler(req, res) })
          : createServer((req, res) => { void handler(req, res) });
        await listen(server as Server, { host, port: listener.port ?? 4321 });
        servers.push(server as Server);
        const sock = server.address();
        if (sock && typeof sock === 'object') {
          const computer = host === '0.0.0.0' ? '127.0.0.1' : host === '::' ? '::1' : host;
          address.url = (secure ? 'https://' : 'http://') + (computer.includes(':') ? '[' + computer + ']' : computer) + ':' + sock.port;
        }
      }
      atomicWrite(paths.address, JSON.stringify(address));
      return new Host(runtime, address, token, servers, temp);
    } catch (error) {
      await Promise.all(servers.map(closeServer));
      await runtime.close();
      if (temp) rmSync(temp, { recursive: true, force: true });
      throw error;
    }
  }

  close(): Promise<void> {
    return this.closeTask ??= this.shutdown();
  }
  private async shutdown(): Promise<void> {
    const endpoint = this.runtime.store.paths.address;
    try {
      if (existsSync(endpoint) && (JSON.parse(readFileSync(endpoint, 'utf8')) as Address).socket === this.address.socket) unlinkSync(endpoint);
    } finally {
      await Promise.all(this.servers.map(closeServer));
      try { await this.runtime.close() } finally {
        if (this.temp) rmSync(this.temp, { recursive: true, force: true });
      }
    }
  }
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
  const { socket } = JSON.parse(readFileSync(address, 'utf8')) as Address;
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
