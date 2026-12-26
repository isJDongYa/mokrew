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
import { itemAt } from '@mokrew/contracts/field-values';
import { byteChunks } from '@mokrew/contracts/streams';
import { decodeJson } from '@mokrew/contracts/json-values';
import { createHash, randomBytes, timingSafeEqual } from 'node:crypto';
import { chmodSync, existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, statSync, unlinkSync } from 'node:fs';
import type { IncomingMessage, Server, ServerResponse } from 'node:http';
import { tmpdir } from 'node:os';
import { createRequire } from 'node:module';
import { extname, join } from 'node:path';
import { pipeline } from 'node:stream/promises';
import type { Readable } from 'node:stream';
import { browserModule, imageCollection } from '@mokrew/contracts/server';
import { entryName } from '@mokrew/contracts/entries';
import type { EntryName } from '@mokrew/contracts/entries';
import { peerEntry, surfaceEntry } from '@mokrew/contracts/domain';
import { pptxDirectoryErrorCode, officePasswordRequiredCode, pdfCertificateRequiredCode, pdfPasswordRequiredCode, pptxModifyPasswordRequiredCode } from '@mokrew/contracts/document-engine';
import { pdfExternalXrefName, pdfExternalXrefRequiredCode } from '@mokrew/contracts/pdf-protection';
import { isOfficeSaveConflictCode } from '@mokrew/contracts/document-version';
import { errorText, record, string } from '@mokrew/contracts/schema';
import type { RuntimeRelay, ServerAddress, ServerConnection, ServerEntry, ServerOptions, ServerPlatform } from '@mokrew/contracts/server';
import { atomicWrite } from '@mokrew/storage';
import type { Store } from '@mokrew/storage';
import { themeCss } from '@mokrew/workbench/theme/theme';
import type { Wiring } from '@mokrew/growth';
import type { StorageContext } from '@mokrew/growth/module';
import type { ClientEntry, Entry } from '@mokrew/growth.entry';

interface ServerEntries {
  script(key: string, file: string): Uint8Array | undefined;
  image(collection: string, name: string): Uint8Array | undefined;
  acceptPeer: Entry['acceptPeer'];
  client(name: EntryName): ClientEntry;
}

const webAssets = 'node_modules/@mokrew/growth.web/assets/';
const vendor = createRequire(import.meta.url);
const loopbackHosts = new Set(['127.0.0.1', '::1', 'localhost']);
type WebScheme = 'http' | 'https';
type OAuthRelays = Map<string, { relay: RuntimeRelay; expires: number }>;
function matchesToken(value: string, token: string): boolean {
  const sent = Buffer.from(value);
  const expected = Buffer.from(token);
  return sent.length === expected.length && timingSafeEqual(sent, expected);
}

function authorized(req: IncomingMessage, token: string): boolean {
  const value = req.headers.authorization;
  return Boolean(value?.startsWith('Bearer ') && matchesToken(value.slice(7), token));
}

function trustedOrigin(req: IncomingMessage): boolean {
  if (!req.headers.origin) return true;
  try {
    return new URL(req.headers.origin).host === req.headers.host
      && (req.headers['sec-fetch-site'] === undefined || req.headers['sec-fetch-site'] === 'same-origin');
  } catch { return false }
}

function directLocalWeb(req: IncomingMessage, scheme?: WebScheme): boolean {
  const host = req.headers.host;
  const site = req.headers['sec-fetch-site'];
  // Match the page's origin to a loopback authority to prevent access through a different hostname.
  return scheme !== undefined && req.headers['x-mokrew-entry'] === 'web'
    && loopbackHosts.has(req.socket.remoteAddress ?? '')
    && Boolean(host && /^(?:127\.0\.0\.1|\[::1\]|localhost)(?::\d+)?$/iu.test(host)
      && req.headers['x-mokrew-web-origin'] === scheme + '://' + host)
    && (site === undefined || site === 'same-origin');
}

function json(response: ServerResponse, status: number, body: unknown): void {
  if (response.destroyed || response.writableEnded) return;
  response.writeHead(status, { 'content-type': 'application/json; charset=utf-8', 'cache-control': 'no-store' });
  response.end(JSON.stringify(body));
}
async function bodyOf(request: Readable, limit = 150 * 1024 * 1024) {
  const chunks: Buffer[] = [];
  let size = 0;
  for await (const bytes of byteChunks(request)) {
    size += bytes.length;
    if (size > limit) throw new Error('请求内容超过限制');
    chunks.push(bytes);
  }
  return decodeJson(Buffer.concat(chunks).toString('utf8'),record);
}
function staticFile(path: string, response: ServerResponse, platform: ServerPlatform, entries: ServerEntries): boolean {
  const { material } = platform;
  if (path === '/license' || path.startsWith('/license/')) {
    const key = path === '/license' ? 'en' : path.slice('/license/'.length);
    const body = platform.licenseText?.(key);
    if (body === undefined) { json(response, 404, {error:'Unknown license document'}); return true }
    response.writeHead(200, { 'content-type':(['source','components','sbom'].includes(key) ? 'application/json' : 'text/plain') + '; charset=utf-8',
      'cache-control':'no-cache', 'x-content-type-options':'nosniff' });
    response.end(body);
    return true;
  }
  const scriptPath = /^\/_ui\/([a-z][a-z0-9-]{0,63})\/((?:[\w-]+\/)*[\w.-]+\.js)$/u.exec(path);
  if (scriptPath) {
    const body = entries.script(itemAt(scriptPath, 1), itemAt(scriptPath, 2));
    if (!body) return false;
    response.writeHead(200, { 'content-type': 'text/javascript; charset=utf-8',
      'x-content-type-options': 'nosniff', 'cache-control': 'no-cache' });
    response.end(body);
    return true;
  }
  if (path === '/theme.css') {
    response.writeHead(200, { 'content-type': 'text/css; charset=utf-8', 'cache-control': 'no-cache' });
    response.end(themeCss());
    return true;
  }
  const png = /^\/([a-z][a-z0-9-]{0,63})\/([A-Za-z0-9_-]{1,160}\.png)$/u.exec(path);
  if (png) {
    const body = entries.image(itemAt(png, 1), itemAt(png, 2));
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
  if (path === '/') file = material(webAssets + 'index.html');
  else if (/^\/[a-z0-9.-]+\.(?:css|svg)$/u.test(path)) file = material(webAssets + path.slice(1));
  else if (/^\/file-icons\/(?:theme\.json|[\w.-]+\.svg)$/u.test(path)) file = material(webAssets + path.slice(1));
  else if (/^\/editor-fonts\/(?:FiraCode-(?:Retina|Bold)|Sarasa(?:Ui|Fixed)SC-(?:Regular|Bold))\.woff2$/u.test(path)) {
    file = material(webAssets + path.slice(1));
  }
  else if (/^\/preview-mermaid\/(?:mermaid\.esm\.min|chunks\/mermaid\.esm\.min\/[\w-]+)\.mjs$/u.test(path)) file = material(webAssets + path.slice(1));
  else if (path.startsWith('/_pkg/')) {
    const match = path.match(/^\/_pkg\/([a-z][a-z\d.-]*)\/dist\/([\w./-]+)$/u);
    if (!match || itemAt(match, 2).split('/').some(part => !part || part === '.' || part === '..')) return false;
    const source = itemAt(match, 2);
    file = material('node_modules/@mokrew/' + match[1] + '/dist/' + (source.endsWith('.js') ? source : source + '.js'));
  } else if (path.startsWith('/vendor/')) {
    const resources: Record<string, string> = {
      'purify.js': 'dompurify/dist/purify.min.js',
      'xterm.js': '@xterm/xterm/lib/xterm.js', 'xterm.css': '@xterm/xterm/css/xterm.css',
      'fit.js': '@xterm/addon-fit/lib/addon-fit.js',
    };
    const directories: Record<string, string> = {
      monaco: 'monaco-editor/min', katex: 'katex/dist', icons: 'lucide-static/icons',
    };
    const name = path.slice('/vendor/'.length);
    const [area, ...parts] = name.split('/');
    let target = resources[name];
    if (!target && area && Object.hasOwn(directories, area) && parts.length && parts.every(part => /^[\w.-]+$/.test(part) && !['.', '..'].includes(part))) {
      target = [directories[area], ...parts].join('/');
    }
    if (target) {
      const dependency = target.split('/').slice(0, target.startsWith('@') ? 2 : 1).join('/');
      file = vendor.resolve.paths(dependency)?.map(directory => join(directory, target)).find(path => existsSync(path));
    }
  }
  if (!file || !existsSync(file) || !statSync(file).isFile()) return false;
  const bytes = readFileSync(file);
  const body = (path === '/' || path === '/panels.css') && platform.presentation ? platform.presentation(path, bytes) : bytes;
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

function handle(entries: ServerEntries, token: string, httpEnabled: boolean, platform: ServerPlatform, ready: () => boolean, oauth: OAuthRelays,
  desktopHostToken?: string, localWebScheme?: WebScheme) {
  return async (req: IncomingMessage, res: ServerResponse): Promise<void> => {
    res.setHeader('x-content-type-options', 'nosniff');
    res.setHeader('referrer-policy', 'no-referrer');
    if (!ready()) { json(res, 503, { error: '服务端未就绪或正在退出' }); return }
    const url = new URL(req.url ?? '/', 'http://localhost');
    const path = url.pathname;
    if (httpEnabled && req.method === 'GET' && !path.startsWith('/api/') && staticFile(path, res, platform, entries)) return;
    const cancellation = new AbortController();
    res.once('close', () => {
      if (!res.writableFinished) cancellation.abort(new Error('连接已断开'));
    });
    if (httpEnabled && req.method === 'GET' && path === '/api/mcp/oauth/callback') {
      let completed = false;
      try {
        const { searchParams } = url;
        const args = {
          state: searchParams.get('state'), code: searchParams.get('code'), iss: searchParams.get('iss'),
        };
        const pending = args.state ? oauth.get(args.state) : undefined;
        if (pending && args.state) {
          oauth.delete(args.state);
          if (pending.expires > Date.now()) {
            const reply = await pending.relay.request('web', 'POST', '/api/action',
              JSON.stringify({ action: 'mcp.oauth.callback', args }), cancellation.signal);
            reply.body.resume();
            completed = reply.status === 200;
          }
        } else {
          await entries.client('web').dispatch('mcp.oauth.callback', args, cancellation.signal);
          completed = true;
        }
      } catch { /* Never reflect callback parameters or provider data. */ }
      if (!res.destroyed) {
        res.writeHead(completed ? 200 : 400, { 'content-type': 'text/plain; charset=utf-8', 'cache-control': 'no-store' });
        res.end(completed ? 'MCP 授权完成。可以关闭此窗口。' : 'MCP 授权未完成。请返回 Mokrew 查看状态或重新登录。');
      }
      return;
    }
    if (httpEnabled && req.method === 'POST' && path === '/api/peer') {
      const key = req.headers.authorization?.match(/^Bearer ([\w-]{43})$/u)?.[1];
      const identity = req.headers['x-mokrew-tree'];
      if (!key || typeof identity !== 'string' || !trustedOrigin(req)) { json(res, 401, { error: 'Peer 连接身份无效' }); return }
      try {
        const input = record(await bodyOf(req, 8192));
        json(res, 200, { result: await entries.acceptPeer(identity, key, input, cancellation.signal) });
      } catch (error) {
        const retry = error instanceof Error && 'status' in error && error.status === 409;
        json(res, retry ? 409 : 403, { error: errorText(error) });
      }
      return;
    }
    const authenticated = req.headers.authorization === undefined
      ? directLocalWeb(req, localWebScheme) : authorized(req, token);
    if (!authenticated || !trustedOrigin(req)) { json(res, 401, { error: '连接身份或来源无效' }); return }
    try {
      const fallback = httpEnabled ? 'web' : 'cli';
      const entry = entryName(req.headers['x-mokrew-entry'] ?? fallback);
      if (!entry) { json(res, 400, { error: '入口声明无效' }); return }
      const desktop = req.headers['x-mokrew-desktop-host'];
      const expectedHost = platform.desktopHostToken?.() ?? desktopHostToken;
      const requiresHost = platform.desktopHostToken !== undefined || desktopHostToken !== undefined;
      const source = entry === 'desktop' && requiresHost && (!expectedHost || typeof desktop !== 'string' || !matchesToken(desktop, expectedHost))
        ? fallback : entry;
      const scope = req.headers['x-mokrew-client-scope'];
      const target = req.headers['x-mokrew-target'];
      const connections = !httpEnabled || localWebScheme && loopbackHosts.has(req.socket.remoteAddress ?? '')
        ? platform.connections : undefined;
      if (req.method === 'POST' && path === '/api/license') {
        // The public document endpoints never expose order or personnel records.
        if (!platform.licenseAction || target !== undefined || !httpEnabled ||
          !loopbackHosts.has(req.socket.remoteAddress ?? '') ||
          !(source === 'desktop' && requiresHost || directLocalWeb(req, localWebScheme))) {
          json(res, 403, {error:'请在本地通过 mk license 管理授权'}); return;
        }
        const request = record(await bodyOf(req, 64 * 1024));
        if (!['status','accept','import','add','remove','replace','growth-notices'].includes(String(request.action))) {
          json(res, 400, {error:'未知许可操作'}); return;
        }
        json(res, 200, platform.licenseAction(request));
        return;
      }
      const clientScope = typeof scope === 'string' && /^[\w-]{24,128}$/u.test(scope) ? scope : undefined;
      const relay = () => {
        if (!connections || !clientScope || typeof target !== 'string') throw new Error('远程连接身份无效');
        return connections.route(clientScope, target);
      };
      const forward = async (method: 'POST' | 'GET', body?: string, login = false) => {
        const connection = relay();
        const response = await connection.request(source, method, path, body, cancellation.signal, req.headers.range);
        if (login && response.status === 200) {
          const result = record(await bodyOf(response.body, 256 * 1024));
          const state = new URL(string(record(result.result).url, '授权地址')).searchParams.get('state');
          if (!state) throw new Error('远端未返回 MCP 授权状态');
          for (const [key, pending] of oauth) if (pending.expires <= Date.now()) oauth.delete(key);
          oauth.set(state, { relay: connection, expires: Date.now() + 10 * 60_000 });
          json(res, 200, result);
          return;
        }
        res.writeHead(response.status, response.headers);
        await pipeline(response.body, res, { signal: cancellation.signal });
      };
      if (req.method === 'POST' && path === '/api/action') {
        const document = record(await bodyOf(req));
        const action = string(document.action, '操作 ID');
        if (action.startsWith('runtime.ssh.')) {
          if (!connections || !clientScope) { json(res, 404, { error: '运行端不支持 SSH 连接管理' }); return }
          json(res, 200, { result: connections.control(clientScope, action, record(document.args ?? {})) });
          return;
        }
        if (httpEnabled && /^browser\.extension\.(join|next|reply|leave)$/u.test(action)) {
          json(res, 403, { error: 'Chrome 扩展使用运行端本机连接' });
          return;
        }
        if (httpEnabled && /^terminal\.external\.(attach|read|write|resize|detach)$/u.test(action)) {
          json(res, 403, { error: '外部终端显示使用运行端本机连接' });
          return;
        }
        const account = action.startsWith('account.');
        const fromSsh = req.headers['x-mokrew-ssh-relay'] === '1';
        if (action === 'account.devices' && (target !== undefined || fromSsh || httpEnabled &&
          (!loopbackHosts.has(req.socket.remoteAddress ?? '') || !(source === 'desktop' && requiresHost || directLocalWeb(req,localWebScheme))))) {
          json(res,403,{error:'请在本机管理设备访问'}); return;
        }
        if (account && fromSsh) {
          json(res, 403, { error: '墨伴账号由本机运行端管理' });
          return;
        }
        if (target !== undefined && !account) {
          const login = action === 'mcp.oauth.start';
          const args = login ? { ...record(document.args), callbackAddress: platform.runtimeInfo?.()?.url } : document.args;
          await forward('POST', JSON.stringify({ action, args }), login);
          return;
        }
        const args = action === 'mcp.oauth.start' && (httpEnabled || req.headers['x-mokrew-ssh-relay'] !== '1')
          ? { ...record(document.args ?? {}), callbackAddress: undefined } : document.args ?? {};
        const result = await entries.client(source).dispatch(action, args, cancellation.signal);
        const runtime = action === 'runtime.status' ? platform.runtimeInfo?.() : undefined;
        if (fromSsh && action === 'runtime.snapshot') {
          const { account: _localAccount, ...snapshot } = record(result);
          json(res, 200, { result: snapshot });
          return;
        }
        json(res, 200, { result: runtime ? { ...record(result), ...runtime } : result });
        return;
      }
      if (req.method === 'GET' && path === '/api/events') {
        const disconnect = platform.trackConnection?.();
        res.once('close', () => disconnect?.());
        if (target !== undefined) { await forward('GET'); return }
        const client = entries.client(source);
        const current = client.cursor();
        res.writeHead(200, { 'content-type': 'text/event-stream', 'cache-control': 'no-store', 'x-accel-buffering': 'no' });
        let latest = current;
        let sent = -1;
        const flush = () => {
          if (res.destroyed || res.writableEnded || res.writableNeedDrain || sent === latest.sequence) return;
          sent = latest.sequence;
          res.write('id: ' + latest.boot + ':' + sent + '\nevent: update\ndata: ' + JSON.stringify(latest) + '\n\n');
        };
        const unsubscribe = client.subscribe(cursor => { latest = cursor; flush() });
        res.on('drain', flush);
        const timer = setInterval(() => { if (!res.writableNeedDrain) res.write(': keepalive\n\n') }, 15000);
        res.once('close', () => { clearInterval(timer); unsubscribe() });
        flush();
        return;
      }
      const asset = path.match(/^\/api\/resource\/([a-f0-9-]{36})$/);
      if (req.method === 'GET' && asset?.[1]) {
        if (target !== undefined) { await forward('GET'); return }
        const { asset: resource, size, start, end, body } = entries.client(source).asset(asset[1], cancellation.signal, req.headers.range);
        res.setHeader('accept-ranges', 'bytes');
        if (!body) {
          res.writeHead(416, { 'content-range': 'bytes */' + size });
          res.end();
          return;
        }
        const inline = /^(?:image\/(?:png|jpeg|webp|gif|avif)|audio\/(?:mpeg|wav|ogg|mp4|aac|flac|opus|aiff)|video\/(?:mp4|webm|ogg|quicktime))$/u.test(resource.mime);
        const partial = start !== undefined && end !== undefined;
        if (partial) res.setHeader('content-range', `bytes ${start}-${end}/${size}`);
        res.writeHead(partial ? 206 : 200, {
          'content-type': inline ? resource.mime : 'application/octet-stream',
          'content-disposition': (inline ? 'inline' : 'attachment') + "; filename*=UTF-8''" + encodeURIComponent(resource.name),
          'content-length': partial ? end - start + 1 : size, 'cache-control': 'no-store',
        });
        await pipeline(body, res, { signal: cancellation.signal });
        return;
      }
      json(res, 404, { error: '找不到相应入口' });
    } catch (error) {
      if (res.headersSent) res.destroy();
      else if (error instanceof Error && 'code' in error && error.code === 'SSH_UNAVAILABLE')
        json(res, 503, { error: errorText(error) });
      else if (error instanceof Error && 'code' in error && isOfficeSaveConflictCode(error.code))
        json(res, 409, { error: errorText(error), code: error.code });
      else if (error instanceof Error && 'code' in error && (error.code === 'ENOENT' || error.code === 'ENOTDIR'))
        json(res, 404, { error: errorText(error), code: error.code });
      else if (error instanceof Error && 'code' in error && error.code === pdfExternalXrefRequiredCode
        && 'fileName' in error && typeof error.fileName === 'string' && pdfExternalXrefName.test(error.fileName))
        json(res, 400, { error: errorText(error), code: error.code, fileName: error.fileName });
      else if (error instanceof Error && 'code' in error && (error.code === pdfPasswordRequiredCode || error.code === pdfCertificateRequiredCode
        || error.code === officePasswordRequiredCode || error.code === pptxDirectoryErrorCode || error.code === pptxModifyPasswordRequiredCode))
        json(res, 400, { error: errorText(error), code: error.code });
      else json(res, 400, { error: errorText(error) });
    }
  };
}

function closeServer(server: Server): Promise<void> {
  return new Promise(resolve => { server.close(() => resolve()); server.closeAllConnections() });
}

class RuntimeServer implements ServerEntry {
  private opening?: Promise<ServerConnection>;
  private listening: { address: ServerAddress; servers: Server[]; temp?: string } | undefined;
  private closing = false;
  private closeTask?: Promise<void>;

  constructor(private readonly entries: ServerEntries, private readonly store: Store) {}

  listen(options: ServerOptions | undefined, platform: ServerPlatform): Promise<ServerConnection> {
    if (this.closing) throw new Error('服务端正在退出');
    if (this.opening) throw new Error('服务端已启动监听');
    return this.opening = this.open(options, platform);
  }

  private async open(options: ServerOptions | undefined, platform: ServerPlatform): Promise<ServerConnection> {
    const paths = this.store.paths;
    let temp: string | undefined;
    const servers: Server[] = [];
    try {
      const connection = paths.connection;
      if (!existsSync(connection)) atomicWrite(connection, randomBytes(32).toString('base64url'));
      const token = readFileSync(connection, 'utf8').trim();
      if (!token || (process.platform !== 'win32' && (statSync(connection).mode & 0o077) !== 0)) {
        throw new Error('连接凭据无效');
      }
      let socket: string;
      if (process.platform === 'win32') {
        socket = '\\\\.\\pipe\\mokrew-' + createHash('sha256').update(this.store.directory).digest('hex').slice(0, 20);
      } else {
        const ipc = join(paths.run, 'ipc');
        const fits = (dir: string) => Buffer.byteLength(join(dir, 'mokrew-XXXXXX', 'runtime.sock')) < 100;
        let parent = tmpdir();
        if (fits(ipc)) {
          mkdirSync(ipc, { recursive: true, mode: 0o700 });
          const info = statSync(ipc);
          if (info.uid !== process.getuid?.() || (info.mode & 0o077) !== 0) throw new Error('本机通信目录权限无效');
          parent = ipc;
        } else if (!fits(parent)) parent = '/tmp';
        temp = mkdtempSync(join(parent, 'mokrew-'));
        socket = join(temp, 'runtime.sock');
      }
      const ready = () => this.listening !== undefined && !this.closing;
      const oauth: OAuthRelays = new Map<string, { relay: RuntimeRelay; expires: number }>();
      const local = await platform.listen(handle(this.entries, token, false, platform, ready, oauth, options?.desktopHostToken), { path: socket });
      servers.push(local);
      if (process.platform !== 'win32') chmodSync(socket, 0o600);

      const listener = options ?? { port: 0 };
      const secure = Boolean(listener.cert || listener.key);
      const host = listener.host ?? '127.0.0.1';
      if (secure && !(listener.cert && listener.key)) throw new Error('TLS 需要证书和私钥');
      const localWeb = loopbackHosts.has(host);
      if (!secure && !localWeb) {
        throw new Error('非本机监听需要 TLS 证书和私钥');
      }
      const tls = secure && listener.cert && listener.key ? { cert: readFileSync(listener.cert), key: readFileSync(listener.key) } : undefined;
      const scheme = secure ? 'https' : 'http';
      const server = await platform.listen(handle(this.entries, token, true, platform, ready, oauth, listener.desktopHostToken, localWeb ? scheme : undefined),
        { host, port: listener.port ?? 4321 }, tls);
      servers.push(server);

      const address: ServerAddress = { pid: process.pid, socket };
      const bound = server.address();
      if (bound && typeof bound === 'object') {
        const computer = host === '0.0.0.0' ? '127.0.0.1' : host === '::' ? '::1' : host;
        address.url = scheme + '://' + (computer.includes(':') ? '[' + computer + ']' : computer) + ':' + bound.port;
      }
      if (this.closing) throw new Error('服务端正在退出');
      atomicWrite(paths.address, JSON.stringify(address));
      this.listening = { address, servers, ...(temp !== undefined && { temp }) };
      return { address, token };
    } catch (error) {
      await Promise.all(servers.map(closeServer));
      if (temp) rmSync(temp, { recursive: true, force: true });
      throw error;
    }
  }

  quiesce(): void { this.closing = true }

  close(): Promise<void> {
    this.quiesce();
    return this.closeTask ??= this.shutdown();
  }

  private async shutdown(): Promise<void> {
    await this.opening?.catch(() => undefined);
    if (!this.listening) return;
    const { address, servers, temp } = this.listening;
    this.listening = undefined;
    const endpoint = this.store.paths.address;
    try {
      if (existsSync(endpoint) && decodeJson(readFileSync(endpoint, 'utf8'),record).socket === address.socket) unlinkSync(endpoint);
    } finally {
      await Promise.all(servers.map(closeServer));
      if (temp) rmSync(temp, { recursive: true, force: true });
    }
  }
}

export function start(wiring: Wiring, { store }: StorageContext) {
  return new RuntimeServer({
    acceptPeer: wiring.use(peerEntry).acceptPeer,
    script: (key, file) => wiring.select(browserModule, key)?.script(file),
    image: (collection, name) => wiring.select(imageCollection, collection)?.image(name),
    client: name => wiring.use(surfaceEntry, 'mokrew.' + name),
  }, store);
}
export function quiesce(owner: RuntimeServer) { owner.quiesce() }
export function release(owner: RuntimeServer) { return owner.close() }
