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
import { optionalField, isObject } from '@mokrew/contracts/field-values';
import { choice, finite, flag, reader, shape, strings, text } from '@mokrew/contracts/response-checks';
import { spawn } from 'node:child_process';
import { createHash, randomUUID, timingSafeEqual } from 'node:crypto';
import { chmodSync, closeSync, mkdirSync, openSync, readFileSync, realpathSync } from 'node:fs';
import { createConnection, createServer } from 'node:net';
import type { Server, Socket } from 'node:net';
import { dirname, join } from 'node:path';
import { setTimeout as delay } from 'node:timers/promises';
import { errorText } from '@mokrew/contracts/schema';
import type { BrowserHost } from '@mokrew/contracts/environment';
import type { ManagedRuntimeInfo, RuntimeMode, ServerOptions } from '@mokrew/contracts/server';
import { installDirectory } from './installation.js';
import { desktopBrowserCommands, LinkedBrowserHost } from './desktop-browser-link.js';
import { openRuntimeChannel, RuntimeChannel } from './runtime-channel.js';
import { RuntimeConnectionRegistry } from './runtime-connections.js';
import { serveSshRuntime } from './ssh-transport.js';
export { sshAskpass } from './ssh-transport.js';
import { connect, connectLocal, dataDirectory, Host, readLocalEndpoint, storagePaths } from './transport.js';
import type { Client } from './transport.js';

type Owner = Exclude<RuntimeMode, 'persistent'>;
type Phase = 'starting' | 'ready' | 'stopping';
type Slot = { protocol: 'mokrew-runtime'; instance: string; directory: string; phase: Phase };
type Service = ManagedRuntimeInfo & { instance: string; evidence: string; state: 'ready' };
type Launch = { directory: string; mode: RuntimeMode; options: ServerOptions; owner?: string };
const managedFields = {
  mode: choice('desktop', 'tui', 'persistent'), url: text, directory: text, pid: finite, connections: finite, activeTurns: finite,
};
const readRuntimeInfo = reader(shape<ManagedRuntimeInfo>(managedFields), 'runtime status');
const readService = reader(shape<Service>({
  ...managedFields, instance: text, evidence: text, state: choice('ready'),
}), 'runtime service');
const startupMs = 30_000;
const stopMs = 12_000;
const runtimeProtocol = 'mokrew-runtime';
const notReady = '运行端正在退出';
const isSlot = shape<Slot>({
  protocol: choice(runtimeProtocol), instance: text, directory: text, phase: choice('starting', 'ready', 'stopping'),
});

function coordinationPort(): number {
  const isolated = process.env.MOKREW_TEST_RUNTIME_LOCK_PORT;
  if (isolated === undefined) return 4320;
  const port = Number(isolated);
  if (!Number.isInteger(port) || port < 1024 || port > 65535) throw new Error('运行端测试协调端口无效');
  return port;
}

function evidence(): string {
  return readFileSync(join(installDirectory, 'tree-lock.sha256'), 'utf8').trim();
}

function controlPath(socket: string): string {
  return process.platform === 'win32' ? socket + '-control' : join(dirname(socket), 'control.sock');
}

function directoryKey(directory: string): string {
  return createHash('sha256').update(process.platform === 'win32' ? directory.toLowerCase() : directory).digest('hex');
}

function sameSecret(value: unknown, secret: string | undefined): boolean {
  if (typeof value !== 'string' || !secret) return false;
  const supplied = Buffer.from(value);
  const expected = Buffer.from(secret);
  return supplied.length === expected.length && timingSafeEqual(supplied, expected);
}

function systemCode(error: unknown, code: string): boolean {
  return error instanceof Error && 'code' in error && error.code === code;
}

function changedDuringConnection(error: unknown): boolean {
  return ['ECONNREFUSED', 'ECONNRESET', 'ENOENT'].some(code => systemCode(error, code))
    || error instanceof Error && [notReady, '本机运行端地址不可用', '本机运行端连接已关闭'].includes(error.message);
}

function listen(server: Server, target: string | number): Promise<void> {
  return new Promise((resolve, reject) => {
    server.once('error', reject);
    server.listen(typeof target === 'string' ? { path: target } : { port: target, host: '127.0.0.1', exclusive: true }, () => {
      server.off('error', reject);
      resolve();
    });
  });
}

function closeServer(server: Server): Promise<void> {
  return new Promise(resolve => server.close(() => resolve()));
}

function readSlot(): Promise<Slot | undefined> {
  return new Promise((resolve, reject) => {
    const socket = createConnection({ host: '127.0.0.1', port: coordinationPort() });
    let value = '';
    function invalid(): void {
      socket.destroy();
      reject(Object.assign(new Error('本机运行端协调端口已被占用'), { code: 'INVALID_RUNTIME_SLOT' }));
    }
    function pending(): void {
      socket.destroy();
      reject(Object.assign(new Error('本机运行端协调端口尚未响应'), { code: 'RUNTIME_SLOT_PENDING' }));
    }
    socket.setEncoding('utf8');
    socket.setTimeout(1000, pending);
    socket.on('data', chunk => {
      value += chunk;
      if (value.length > 1024) invalid();
    });
    socket.once('error', error => {
      if (systemCode(error, 'ECONNREFUSED')) resolve(undefined);
      else reject(error);
    });
    socket.once('end', () => {
      if (!value) { pending(); return }
      try {
        const info: unknown = JSON.parse(value);
        if (!isSlot(info)) { invalid(); return }
        resolve(info);
      } catch { invalid() }
    });
  });
}

async function slot(deadline = Date.now() + startupMs): Promise<Slot | undefined> {
  for (;;) {
    try { return await readSlot() } catch (error) {
      if (Date.now() >= deadline || !systemCode(error, 'ECONNRESET') && !systemCode(error, 'RUNTIME_SLOT_PENDING')) throw error;
      await delay(35);
    }
  }
}

async function waitForStop(instance: string): Promise<void> {
  const deadline = Date.now() + stopMs;
  for (;;) {
    try { if ((await slot(deadline))?.instance !== instance) return }
    catch (error) {
      if (!systemCode(error, 'RUNTIME_SLOT_PENDING') && !systemCode(error, 'ECONNRESET')) throw error;
    }
    if (Date.now() >= deadline) throw new Error('运行端停止超时，请查看运行日志');
    await delay(50);
  }
}

function currentDirectory(make: true): string;
function currentDirectory(): string | undefined;
function currentDirectory(make = false): string | undefined {
  const directory = dataDirectory();
  if (make) {
    mkdirSync(directory, { recursive: true, mode: 0o700 });
    return realpathSync(directory);
  }
  try { return realpathSync(directory) }
  catch (error) { if (systemCode(error, 'ENOENT')) return undefined; throw error }
}

async function managedConnection(directory: string, owner?: string, browser?: BrowserHost, requireMatchingBuild = true, scope?: string) {
  const endpoint = readLocalEndpoint(directory);
  if (!endpoint) throw new Error('本机运行端地址不可用');
  let channel: RuntimeChannel | undefined;
  const desktop = browser && desktopBrowserCommands(browser, () => {
    if (!channel) throw new Error('运行端通道尚未就绪');
    return channel;
  });
  const link = await openRuntimeChannel(controlPath(endpoint.address.socket), desktop ? desktop.handle : undefined);
  channel = link;
  try {
    const info = await link.call('identify', { token: endpoint.token, owner, scope }, 4000).then(readService);
    if (requireMatchingBuild && info.evidence !== evidence()) {
      throw new Error('本机运行端与当前构建不同，请先运行 mokrew stop');
    }
    const desktopHostToken = desktop ? await link.call('desktop.attach').then(reader(text)) : undefined;
    if (desktop) void link.closed.then(() => desktop.dispose());
    return { channel: link, info, endpoint, desktopHostToken };
  } catch (error) {
    link.close();
    throw error;
  }
}

type StartupReply = { ready?: true; busy?: boolean; error?: string };
function launchRuntime(settings: Launch, signal?: AbortSignal): Promise<void> {
  signal?.throwIfAborted();
  const run = storagePaths(settings.directory).run;
  mkdirSync(run, { recursive: true, mode: 0o700 });
  const log = openSync(join(run, 'runtime.log'), 'a', 0o600);
  try {
    const child = spawn(process.execPath, [join(installDirectory, 'cli.js'), '--runtime-service'], {
      detached: true, windowsHide: true, stdio: ['ignore', log, log, 'ipc'],
      env: { ...process.env, ELECTRON_RUN_AS_NODE: '1' },
    });
    return new Promise((resolve, reject) => {
      let settled = false;
      const finish = (error?: Error) => {
        if (settled) return;
        settled = true;
        clearTimeout(timeout);
        signal?.removeEventListener('abort', abort);
        if (child.connected) child.disconnect();
        child.unref();
        if (error) reject(error); else resolve();
      };
      const abort = () => finish(new Error('运行端启动已取消'));
      const timeout = setTimeout(() => finish(new Error('运行端启动超时，请查看运行日志')), startupMs);
      signal?.addEventListener('abort', abort, { once: true });
      child.on('message', (message: StartupReply) => {
        if (message.ready) finish();
        else if (message.busy) finish(Object.assign(new Error('本机运行端已被占用'), { code: 'EADDRINUSE' }));
        else finish(new Error(message.error ?? '运行端启动失败'));
      });
      child.once('error', finish);
      child.once('exit', code => finish(new Error('运行端提前退出 ' + String(code ?? '') + '，请查看运行日志')));
      child.send(settings, error => { if (error) finish(error) });
    });
  } finally { closeSync(log) }
}

async function existing(directory: string, mode: RuntimeMode, options: ServerOptions, signal?: AbortSignal) {
  const key = directoryKey(directory);
  const deadline = Date.now() + startupMs;
  for (;;) {
    signal?.throwIfAborted();
    const active = await slot(deadline);
    if (active) {
      if (active.directory !== key) throw new Error('本机已在另一个数据目录运行 Mokrew，请先在该环境停止服务');
      if (active.phase === 'ready') return { owner: undefined, managed: true };
    } else if (await connectLocal(directory)) {
      if (mode === 'persistent') throw new Error('本机已有独立宿主运行，请先退出该运行端');
      return { owner: undefined, managed: false };
    } else {
      const owner = mode === 'persistent' ? undefined : randomUUID();
      try {
        await launchRuntime({ directory, mode, options, ...(owner !== undefined && { owner }) }, signal);
        return { owner, managed: true };
      } catch (error) { if (!systemCode(error, 'EADDRINUSE')) throw error }
    }
    if (Date.now() >= deadline) throw new Error('运行端仍在启动或停止，请查看运行日志');
    await delay(80, undefined, { signal });
  }
}

export async function startService(options: ServerOptions, signal?: AbortSignal): Promise<Service> {
  const directory = currentDirectory(true);
  const deadline = Date.now() + startupMs;
  for (;;) {
    await existing(directory, 'persistent', options, signal);
    try {
      const { channel } = await managedConnection(directory);
      try { return await channel.call('retain', { ...options }).then(readService) }
      finally { channel.close() }
    } catch (error) {
      if (Date.now() >= deadline || !changedDuringConnection(error)) throw error;
      await delay(50, undefined, { signal });
    }
  }
}

export async function stopService(): Promise<boolean> {
  const directory = currentDirectory();
  const deadline = Date.now() + startupMs;
  let active = await slot(deadline);
  if (!directory || !active) return false;
  if (active.directory !== directoryKey(directory)) throw new Error('运行端属于另一个数据环境，请使用对应的命令停止');
  const instance = active.instance;
  while (active?.instance === instance) {
    if (active.phase === 'ready') {
      try {
        const { channel, info } = await managedConnection(directory, undefined, undefined, false);
        try { if (info.instance === instance) await channel.call('stop') }
        finally { channel.close() }
        break;
      } catch (error) { if (!changedDuringConnection(error)) throw error }
    } else if (active.phase === 'stopping') break;
    if (Date.now() >= deadline) throw new Error('运行端仍在启动，请查看运行日志');
    await delay(50);
    active = await slot(deadline);
  }
  await waitForStop(instance);
  return true;
}

export interface InteractiveRuntime {
  client: Client;
  local: boolean;
  url?: string;
  token?: string;
  desktopHostToken?: string;
  prepareGrowthRestart?(revision: number): Promise<{ ids: string[]; stop(): Promise<void> }>;
  exitAffectsOthers(): Promise<boolean>;
  close(): Promise<void>;
}

export async function openInteractiveRuntime(mode: Owner, browser?: BrowserHost, scope?: string): Promise<InteractiveRuntime> {
  const remote = process.env.MOKREW_RUNTIME_URL;
  if (remote) {
    const client = await connect(undefined, mode);
    if (!client) throw new Error('无法连接到远程运行端');
    return { client, local: false, url: remote, ...optionalField('token', process.env.MOKREW_RUNTIME_TOKEN),
      exitAffectsOthers: async () => false, close: () => client.close() };
  }
  const directory = currentDirectory(true);
  const { owner, managed } = await existing(directory, mode, process.env.MOKREW_TEST_RUNTIME_LOCK_PORT ? { port: 0 } : {});
  const hosted = managed ? await managedConnection(directory, owner, browser, true, scope) : undefined;
  try {
    const client = await connectLocal(directory, mode, scope ? { scope } : undefined);
    const endpoint = hosted?.endpoint ?? readLocalEndpoint(directory);
    if (!client || !endpoint?.address.url) throw new Error('运行端尚未就绪');
    if (!hosted) {
      const identity = await client.call('runtime.status').then(reader(shape({ evidence: text })));
      if (identity.evidence !== evidence()) throw new Error('本机运行端与当前构建不同，请先退出旧运行端');
    }
    let closing: Promise<void> | undefined;
    const release = async () => {
      if (scope && hosted) await client.call('runtime.ssh.disconnect', {}, AbortSignal.timeout(1000)).catch(() => {});
      await client.close();
      if (!hosted) return;
      try {
        if (owner && hosted.channel.active && await hosted.channel.call('release').then(reader(flag))) {
          await waitForStop(hosted.info.instance);
        }
      } finally { hosted.channel.close() }
    };
    return { client, local: true, url: endpoint.address.url, token: endpoint.token,
      ...optionalField('prepareGrowthRestart', mode === 'desktop' && owner && hosted ? async (revision: number) => {
        const ids = await hosted.channel.call('growth.restartCheck', { revision }).then(reader(strings));
        return { ids, stop: async () => {
          // A service retained by another client or a newer selection invalidates this consent.
          await hosted.channel.call('growth.restart', { revision });
          closing = (async () => {
            try { await client.close(); await waitForStop(hosted.info.instance) }
            finally { hosted.channel.close() }
          })();
          await closing;
        } };
      } : undefined),
      exitAffectsOthers: async () => {
        if (!owner) return false;
        try {
          const state = await client.call('runtime.status', {}, AbortSignal.timeout(750)).then(readRuntimeInfo);
          return state.mode !== 'persistent' && (state.connections > 1 || state.activeTurns > 0);
        } catch { return false }
      },
      ...optionalField('desktopHostToken', hosted?.desktopHostToken), close: () => closing ??= release() };
  } catch (error) {
    hosted?.channel.close();
    throw error;
  }
}

export async function runSshRuntime(): Promise<void> {
  const directory = dataDirectory();
  let client = await connectLocal(directory);
  if (!client) {
    await startService(process.env.MOKREW_TEST_RUNTIME_LOCK_PORT ? { port: 0 } : {});
    client = await connectLocal(directory);
  }
  const endpoint = readLocalEndpoint(directory);
  if (!client || !endpoint) throw new Error('远端 Mokrew 尚未就绪');
  try { await serveSshRuntime(endpoint, signal => client.subscribe(() => {}, signal)) }
  finally { await client.close() }
}

function isLaunch(value: unknown): value is Launch {
  if (!isObject(value) || typeof value.directory !== 'string' || !value.directory ||
      (value.mode !== 'desktop' && value.mode !== 'tui' && value.mode !== 'persistent') ||
      (value.owner !== undefined && typeof value.owner !== 'string') || (value.mode !== 'persistent' && !value.owner)) return false;
  const options = value.options;
  return isObject(options) && (options.port === undefined || typeof options.port === 'number' && Number.isInteger(options.port)) &&
    (options.host === undefined || typeof options.host === 'string') &&
    (options.cert === undefined || typeof options.cert === 'string') &&
    (options.key === undefined || typeof options.key === 'string') &&
    (options.desktopHostToken === undefined || typeof options.desktopHostToken === 'string');
}

export async function runRuntimeService(signal: AbortSignal): Promise<number> {
  const settings = await new Promise<Launch>((resolve, reject) => {
    if (!process.send) { reject(new Error('运行端需要由 Mokrew 启动')); return }
    process.once('message', message => {
      if (isLaunch(message)) resolve(message);
      else reject(new Error('运行端启动方式无效'));
    });
    process.once('disconnect', () => reject(new Error('运行端启动者已断开')));
  });
  const { directory, owner, options } = settings;
  let mode = settings.mode;
  const instance = randomUUID();
  const key = directoryKey(directory);
  let phase: Phase = 'starting';
  const coordination = createServer(socket => {
    socket.on('error', () => socket.destroy());
    socket.end(JSON.stringify({ protocol: runtimeProtocol, instance, directory: key, phase }));
  });
  try { await listen(coordination, coordinationPort()) }
  catch (error) {
    if (process.connected) process.send?.({ busy: systemCode(error, 'EADDRINUSE'), error: errorText(error) } satisfies StartupReply);
    return 1;
  }
  const browser = new LinkedBrowserHost();
  const remote = new RuntimeConnectionRegistry(join(storagePaths(directory).profiles, 'ssh-hosts.json'));
  const stop = new AbortController();
  const shutdown = AbortSignal.any([signal, stop.signal]);
  let host: Host | undefined;
  let ownerLink: RuntimeChannel | undefined;
  let ownerTimeout: NodeJS.Timeout | undefined;
  let connections = 0;
  const clients = new Set<RuntimeChannel>();
  const runtimeInfo = (): ManagedRuntimeInfo | undefined => host?.address.url ? {
    mode, url: host.address.url, pid: process.pid, directory, connections,
    activeTurns: host.runtime.store.read().sessions.filter(session => session.activeTurnId).length,
  } : undefined;
  const info = (): Service => {
    const status = runtimeInfo();
    if (phase !== 'ready' || shutdown.aborted || !status) throw new Error(notReady);
    return { ...status, instance, evidence: evidence(), state: 'ready' };
  };
  const finish = () => { phase = 'stopping'; setImmediate(() => stop.abort()) };
  const control = createServer((socket: Socket) => {
    let authenticated = false;
    let clientScope: string | undefined;
    const timeout = setTimeout(() => link.close(), 4000);
    timeout.unref();
    const link: RuntimeChannel = new RuntimeChannel(socket, (method, args): unknown => {
      if (!authenticated) {
        if (method !== 'identify' || !sameSecret(args.token, host?.token)) { link.close(); return }
        const status = info();
        if (sameSecret(args.owner, owner) && mode !== 'persistent') {
          if (ownerLink) throw new Error('启动入口已连接');
          ownerLink = link;
          clearTimeout(ownerTimeout);
        }
        authenticated = true;
        if (typeof args.scope === 'string' && /^[\w-]{24,128}$/u.test(args.scope)) clientScope = args.scope;
        clearTimeout(timeout);
        return status;
      }
      switch (method) {
        case 'retain':
          if ((args.host !== undefined && args.host !== (options.host ?? '127.0.0.1'))
            || (args.cert !== undefined && args.cert !== options.cert) || (args.key !== undefined && args.key !== options.key)
            || (args.port !== undefined && args.port !== 0 && args.port !== options.port
              && args.port !== Number(new URL(info().url).port))) {
            throw new Error('运行端已使用其他监听参数启动，请先停止后再配置地址');
          }
          info();
          mode = 'persistent';
          clearTimeout(ownerTimeout);
          return info();
        case 'growth.restartCheck':
        case 'growth.restart': {
          info();
          if (ownerLink !== link || mode !== 'desktop') throw new Error('该运行端由其他入口管理，请从启动它的入口重启。');
          const extensions = host?.runtime.snapshot().extensions;
          if (!extensions?.restart || args.revision !== extensions.revision) throw new Error('待生效的扩展已变化，请重新核对。');
          if (method === 'growth.restart') finish();
          return extensions.restart.ids;
        }
        case 'release':
          if (ownerLink !== link || mode === 'persistent') return false;
          finish();
          return true;
        case 'stop':
          finish();
          return true;
        case 'desktop.attach':
          info();
          return browser.attach(link);
        default:
          return browser.event(link, method, args);
      }
    });
    clients.add(link);
    void link.closed.then(() => {
      clearTimeout(timeout);
      clients.delete(link);
      if (clientScope) remote.disconnect(clientScope);
      if (ownerLink === link && mode !== 'persistent') finish();
    });
  });
  try {
    host = await Host.open(directory, { ...options, browserHost: browser,
      activeDesktopHostToken: () => browser.token(), runtimeInfo,
      connections: remote,
      trackConnection: () => { connections += 1; return () => { connections -= 1 } } });
    const path = controlPath(host.address.socket);
    await listen(control, path);
    if (process.platform !== 'win32') chmodSync(path, 0o600);
    shutdown.throwIfAborted();
    if (mode !== 'persistent') {
      ownerTimeout = setTimeout(finish, 20_000);
      ownerTimeout.unref();
    }
    phase = 'ready';
    if (process.connected) process.send?.({ ready: true } satisfies StartupReply);
    if (!shutdown.aborted) await new Promise<void>(resolve => shutdown.addEventListener('abort', () => resolve(), { once: true }));
    return 0;
  } catch (error) {
    if (process.connected) process.send?.({ error: errorText(error) } satisfies StartupReply);
    throw error;
  } finally {
    phase = 'stopping';
    remote.close();
    clearTimeout(ownerTimeout);
    const deadline = setTimeout(() => {
      process.stderr.write('运行端停止超时，正在退出\n');
      process.exit(1);
    }, stopMs - 1000);
    deadline.unref();
    try {
      try { await host?.close() } finally {
        for (const client of clients) client.end();
        const closeClients = setTimeout(() => { for (const client of clients) client.close() }, 500);
        closeClients.unref();
        await closeServer(control).finally(() => clearTimeout(closeClients));
        await closeServer(coordination);
      }
    } finally {
      clearTimeout(deadline);
    }
  }
}
