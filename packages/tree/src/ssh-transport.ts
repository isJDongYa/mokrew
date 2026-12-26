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
import { byteChunks } from '@mokrew/contracts/streams';
import { nullable, reader, text } from '@mokrew/contracts/response-checks';
import { decodeJson } from '@mokrew/contracts/json-values';
import { rejectIfAborted } from '@mokrew/contracts/diagnostics';
import { spawn } from 'node:child_process';
import type { ChildProcessWithoutNullStreams } from 'node:child_process';
import { randomUUID, timingSafeEqual } from 'node:crypto';
import { accessSync, constants, mkdtempSync, rmSync, statSync, writeFileSync } from 'node:fs';
import { request as httpRequest } from 'node:http';
import { connect, createServer as createHttp2Server } from 'node:http2';
import type { ClientHttp2Session } from 'node:http2';
import { createServer } from 'node:net';
import { tmpdir } from 'node:os';
import { delimiter, isAbsolute, join } from 'node:path';
import { Duplex, PassThrough } from 'node:stream';
import { pipeline } from 'node:stream/promises';
import { fileURLToPath } from 'node:url';
import { entryName } from '@mokrew/contracts/entries';
import { errorText, record } from '@mokrew/contracts/schema';
import type { RuntimeRelay, ServerConnection, SshPrompt } from '@mokrew/contracts/server';
import { installDirectory } from './installation.js';
import { openRuntimeChannel, RuntimeChannel } from './runtime-channel.js';

const greeting = Buffer.from('MOKREW-SSH/1\n');
const relayHeaders = ['accept-ranges', 'content-range', 'content-type', 'content-disposition', 'content-length', 'cache-control', 'x-accel-buffering'];
const quote = (value: string) => "'" + value.replaceAll("'", "'\\''") + "'";

function sshExecutable(): string | undefined {
  const path = process.env.PATH ?? (process.platform === 'win32' ? '' : '/usr/bin:/bin');
  const directories = path.split(delimiter).map(directory => directory.replace(/^"|"$/gu, ''));
  if (process.platform === 'win32') directories.push(join(process.env.SystemRoot || 'C:\\Windows', 'System32', 'OpenSSH'));
  for (const directory of directories) {
    if (!isAbsolute(directory)) continue;
    const program = join(directory, process.platform === 'win32' ? 'ssh.exe' : 'ssh');
    try {
      if (!statSync(program).isFile()) continue;
      accessSync(program, constants.X_OK);
      return program;
    } catch { /* Continue looking for the system SSH client. */ }
  }
  return undefined;
}

export function sshAvailable(): boolean { return sshExecutable() !== undefined }

export function sshHost(value: unknown): string {
  const host = typeof value === 'string' ? value.trim() : '';
  if (host.length <= 384 && /^(?:ssh:\/\/)?(?:[a-zA-Z0-9_][\w.-]*@)?(?:[a-zA-Z0-9_][\w.-]*|\[[\da-fA-F:.%]+\])(?::\d{1,5})?$/u.test(host)) {
    if (host.startsWith('ssh://')) {
      try {
        const url = new URL(host);
        if (url.hostname && !url.password && (url.port === '' || Number(url.port) > 0)) return host;
      } catch { /* Invalid SSH authority. */ }
    } else if (!/:\d+$/u.test(host)) return host;
  }
  throw new Error('请输入 SSH 主机别名、user@host 或 ssh://user@host:端口');
}

export function sshUnavailable(message: string): Error {
  return Object.assign(new Error(message), { code: 'SSH_UNAVAILABLE' });
}

export async function sshAskpass(prompt: string): Promise<number> {
  const path = process.env.MOKREW_SSH_PROMPT_SOCKET;
  const token = process.env.MOKREW_SSH_PROMPT_TOKEN;
  if (!path || !token) return 1;
  const channel = await openRuntimeChannel(path);
  try {
    const answer = await channel.call('prompt', {
      text: prompt, kind: process.env.SSH_ASKPASS_PROMPT, token,
    }, 120_000).then(reader(nullable(text)));
    if (answer === null) return 1;
    process.stdout.write(answer + '\n');
    return 0;
  } finally { channel.close() }
}

function posixAskpassRoot(): string {
  const temporary = tmpdir();
  const parent = Buffer.byteLength(join(temporary, 'mokrew-ssh-XXXXXX', 'prompt.sock')) < 104 ? temporary : '/tmp';
  return mkdtempSync(join(parent, 'mokrew-ssh-'));
}

export async function startAskpass(handle: (prompt: string, kind: SshPrompt['kind']) => Promise<string | null>) {
  const root = process.platform === 'win32' ? undefined : posixAskpassRoot();
  const socket = root === undefined ? '\\\\.\\pipe\\mokrew-ssh-' + randomUUID() : join(root, 'prompt.sock');
  const executable = root === undefined ? fileURLToPath(new URL('./ssh-askpass-windows.exe', import.meta.url)) : join(root, 'askpass');
  if (process.platform === 'win32') accessSync(executable);
  const cli = join(installDirectory, 'cli.js');
  const token = Buffer.from(randomUUID(), 'utf8');
  const peers = new Set<RuntimeChannel>();
  const server = createServer(peer => {
    const channel = new RuntimeChannel(peer, (method, args) => {
      if (method !== 'prompt' || typeof args.text !== 'string') throw new Error('SSH 验证请求无效');
      const provided = typeof args.token === 'string' ? Buffer.from(args.token, 'utf8') : Buffer.alloc(0);
      if (provided.length !== token.length || !timingSafeEqual(provided, token)) throw new Error('SSH 验证请求无效');
      const kind = args.kind === 'confirm' ? 'confirm' : args.kind === 'none' ? 'notice' : 'secret';
      return handle(args.text.trim().slice(0, 4096), kind);
    });
    peers.add(channel);
    void channel.closed.then(() => peers.delete(channel));
    peer.setTimeout(125_000, () => channel.close());
  });
  const cleanup = () => { if (root) rmSync(root, { force: true, recursive: true }) };
  try {
    if (process.platform !== 'win32') {
      writeFileSync(executable, '#!/bin/sh\nELECTRON_RUN_AS_NODE=1 exec ' + quote(process.execPath) + ' '
        + quote(cli) + ' --ssh-askpass "$@"\n', { mode: 0o700 });
    }
    await new Promise<void>((resolve, reject) => {
      server.once('error', reject);
      server.listen(socket, resolve);
    });
  } catch (error) {
    cleanup();
    throw error;
  }
  return {
    env: {
      SSH_ASKPASS: executable, SSH_ASKPASS_REQUIRE: 'force',
      MOKREW_SSH_PROMPT_SOCKET: socket, MOKREW_SSH_PROMPT_TOKEN: token.toString('utf8'),
      ...(process.platform === 'win32' ? { MOKREW_SSH_ASKPASS_PROGRAM: process.execPath, MOKREW_SSH_ASKPASS_CLI: cli } : {}),
    },
    close() {
      for (const peer of peers) peer.close();
      server.close(cleanup);
    },
  };
}

function greet(child: ChildProcessWithoutNullStreams, signal: AbortSignal): Promise<void> {
  return new Promise((resolve, reject) => {
    let bytes = Buffer.alloc(0);
    const finish = (error?: unknown) => {
      signal.removeEventListener('abort', abort);
      child.stdout.off('data', read);
      if (error) reject(error); else resolve();
    };
    const abort = () => rejectIfAborted(signal, finish);
    const read = (chunk: Buffer) => {
      bytes = Buffer.concat([bytes, chunk]);
      const index = bytes.indexOf(greeting);
      if (index < 0) {
        if (bytes.length > 64 * 1024) finish(new Error('远端未返回 Mokrew 连接协议'));
        return;
      }
      child.stdout.pause();
      const rest = bytes.subarray(index + greeting.length);
      if (rest.length) child.stdout.unshift(rest);
      finish();
    };
    if (signal.aborted) { abort(); return }
    signal.addEventListener('abort', abort, { once: true });
    child.stdout.on('data', read);
  });
}

export class SshRuntime implements RuntimeRelay {
  private readonly lifetime = new AbortController();
  private child?: ChildProcessWithoutNullStreams;
  private session: ClientHttp2Session | undefined;
  private transport: Duplex | undefined;
  private promptAnswer: ((answer: string | null) => void) | undefined;
  prompt: SshPrompt | undefined;
  error?: string;
  online = false;
  readonly ready: Promise<void>;

  constructor(readonly host: string) {
    this.ready = this.open().catch((error: unknown) => {
      this.close(errorText(error));
      throw error;
    });
  }

  answer(id: string, response: unknown): void {
    if (this.prompt?.id !== id || !this.promptAnswer) throw new Error('SSH 验证提示已结束');
    if (response !== null && (typeof response !== 'string' || response.length > 8192 || /[\r\n\0]/u.test(response))) {
      throw new Error('SSH 验证输入无效');
    }
    this.promptAnswer(response);
  }

  close(message = 'SSH 连接已关闭'): void {
    if (this.lifetime.signal.aborted) return;
    this.online = false;
    this.error = message;
    this.promptAnswer?.(null);
    this.lifetime.abort(sshUnavailable(message));
    // The SSH pipes can already be half closed here. Terminate the transport
    // and let HTTP/2 observe its close instead of writing GOAWAY during EOF.
    this.transport?.destroy();
    this.transport = undefined;
    this.session = undefined;
    const child = this.child;
    if (child && child.exitCode === null && child.signalCode === null) {
      child.kill();
      const force = setTimeout(() => child.kill('SIGKILL'), 600);
      force.unref();
      child.once('exit', () => clearTimeout(force));
    }
  }

  private ask(text: string, kind: SshPrompt['kind']): Promise<string | null> {
    if (this.lifetime.signal.aborted || this.prompt) return Promise.resolve(null);
    return new Promise(resolve => {
      this.prompt = { id: randomUUID(), text, kind };
      this.promptAnswer = answer => {
        this.prompt = undefined;
        this.promptAnswer = undefined;
        resolve(answer);
      };
    });
  }

  private async open(): Promise<void> {
    const lifetime = this.lifetime.signal;
    const signal = AbortSignal.any([lifetime, AbortSignal.timeout(120_000)]);
    const ssh = sshExecutable();
    if (!ssh) throw sshUnavailable('当前环境缺少 SSH 客户端，远程连接不可用');
    const askpass = await startAskpass((text, kind) => this.ask(text, kind));
    let details = '';
    try {
      signal.throwIfAborted();
      const child = this.child = spawn(ssh, [
        '-T', '-a', '-x', '-o', 'ClearAllForwardings=yes', '-o', 'ControlMaster=no', '-o', 'ControlPath=none',
        '-o', 'ConnectTimeout=10', '-o', 'ServerAliveInterval=10', '-o', 'ServerAliveCountMax=2',
        '--', this.host, 'mokrew --ssh-runtime',
      ], { windowsHide: true, env: { ...process.env, ...askpass.env }, stdio: ['pipe', 'pipe', 'pipe'] });
      child.stderr.setEncoding('utf8').on('data', (chunk: string) => { details = (details + chunk).slice(-4096) });
      child.stdin.on('error', error => this.close(errorText(error)));
      child.once('error', error => this.close(
        'code' in error && error.code === 'ENOENT' ? '当前环境缺少 SSH 客户端，远程连接不可用' : errorText(error),
      ));
      child.once('close', () => {
        const reason = details.trim();
        this.close(/mokrew.*(?:not found|not recognized)/iu.test(reason)
          ? '远端找不到 Mokrew，请确认远端已安装且 SSH 可以运行 mokrew'
          : reason || 'SSH 连接已断开');
      });
      await greet(child, signal);
      signal.throwIfAborted();
      const transport = this.transport = Duplex.from({ readable: child.stdout, writable: child.stdin });
      const session = this.session = connect('http://mokrew', {
        createConnection: () => transport,
      });
      session.on('error', (error: Error) => this.close('SSH 连接中断 · ' + errorText(error)));
      session.once('close', () => this.close('SSH 连接已断开'));
      const response = await this.request('cli', 'POST', '/api/action', JSON.stringify({ action: 'runtime.status' }), signal);
      const chunks: Buffer[] = [];
      for await (const piece of byteChunks(response.body)) chunks.push(piece);
      const body = decodeJson(Buffer.concat(chunks).toString('utf8'), record);
      if (response.status !== 200 || typeof record(body.result).tree !== 'string') {
        throw new Error('远端 Mokrew 未就绪');
      }
      signal.throwIfAborted();
      this.online = true;
    } finally { askpass.close() }
  }

  request(...[entry, method, path, body, signal, range]: Parameters<RuntimeRelay['request']>): ReturnType<RuntimeRelay['request']> {
    const session = this.session;
    if (!session || this.lifetime.signal.aborted) return Promise.reject(sshUnavailable(this.error ?? 'SSH 连接已断开'));
    return new Promise((resolve, reject) => {
      const stream = session.request({ ':method': method, ':path': path, 'x-mokrew-entry': entry, ...(range ? { range } : {}) }, { signal });
      const response = new PassThrough();
      response.on('error', reject);
      response.once('close', () => { if (!stream.closed) stream.close() });
      stream.on('error', (error: Error) => response.destroy(error));
      stream.once('close', () => {
        if (!stream.readableEnded) response.destroy(sshUnavailable(this.error ?? '远端运行端连接已关闭'));
      });
      stream.once('response', headers => {
        const result: Record<string, string> = {};
        for (const name of relayHeaders) {
          if (typeof headers[name] === 'string') result[name] = headers[name];
        }
        resolve({ status: Number(headers[':status']), headers: result, body: response });
      });
      stream.pipe(response);
      if (body !== undefined) stream.end(body);
    });
  }
}

export async function serveSshRuntime(endpoint: ServerConnection, follow: (signal: AbortSignal) => Promise<void>): Promise<void> {
  const server = createHttp2Server();
  const lifetime = new AbortController();
  server.once('session', link => link.once('close', () => lifetime.abort()));
  server.on('sessionError', () => lifetime.abort());
  server.on('stream', (stream, headers) => {
    stream.on('error', () => stream.close());
    const method = headers[':method'];
    const path = headers[':path'];
    const entry = entryName(headers['x-mokrew-entry']);
    if (!entry || !((method === 'POST' && path === '/api/action')
      || (method === 'GET' && typeof path === 'string' && /^\/api\/(?:events|resource\/[a-f0-9-]{36})$/u.test(path)))) {
      stream.respond({ ':status': 404 });
      stream.end();
      return;
    }
    const proxy = httpRequest({ socketPath: endpoint.address.socket, agent: false, path, method, headers: {
      authorization: 'Bearer ' + endpoint.token,
      'x-mokrew-entry': entry === 'desktop' ? 'web' : entry,
      'x-mokrew-ssh-relay': '1',
      ...(method === 'GET' && typeof headers.range === 'string' ? { range: headers.range } : {}),
      ...(method === 'POST' ? { 'content-type': 'application/json' } : {}),
    } }, response => {
      if (stream.destroyed) { response.destroy(); return }
      const outgoing: Record<string, string | number> = { ':status': response.statusCode ?? 502 };
      for (const name of relayHeaders) {
        if (typeof response.headers[name] === 'string') outgoing[name] = response.headers[name];
      }
      stream.respond(outgoing);
      void pipeline(response, stream).catch(() => stream.destroy());
    });
    stream.once('close', () => proxy.destroy());
    proxy.once('error', () => stream.destroy());
    stream.pipe(proxy);
  });
  const socket = Duplex.from({ readable: process.stdin, writable: process.stdout });
  socket.on('error', () => lifetime.abort());
  socket.once('close', () => lifetime.abort());
  process.stdout.write(greeting);
  server.emit('connection', socket);
  try { await follow(lifetime.signal) }
  catch { /* A stopped runtime or a disconnected SSH client ends this relay. */ }
  finally { socket.destroy(); server.close() }
}
