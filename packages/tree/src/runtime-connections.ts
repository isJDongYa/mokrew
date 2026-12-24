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
import { optionalField, isList } from '@mokrew/contracts/field-values';
import { randomUUID } from 'node:crypto';
import { mkdirSync, readFileSync } from 'node:fs';
import { dirname } from 'node:path';
import type { RuntimeConnection, RuntimeConnections, RuntimeRelay } from '@mokrew/contracts/server';
import { atomicWrite } from '@mokrew/storage';
import { sshAvailable, sshHost, sshUnavailable, SshRuntime } from './ssh-transport.js';

type Attempt = { id: string; link: SshRuntime };
type Route = { id: string; link: SshRuntime; lifetime: AbortController };
type Scope = { active?: Route; attempt?: Attempt };

export class RuntimeConnectionRegistry implements RuntimeConnections {
  private readonly scopes = new Map<string, Scope>();
  private readonly links = new Map<string, SshRuntime>();
  private hosts?: string[];

  constructor(private readonly file: string) {}

  private savedHosts(): string[] {
    if (this.hosts) return this.hosts;
    try {
      const saved: unknown = JSON.parse(readFileSync(this.file, 'utf8'));
      if (!isList(saved) || !saved.every(host => typeof host === 'string')) throw new Error('已保存的 SSH 主机格式无效');
      return this.hosts = saved;
    } catch (error) {
      if (error instanceof Error && 'code' in error && error.code === 'ENOENT') return this.hosts = [];
      throw error;
    }
  }

  private release(link?: SshRuntime): void {
    if (!link || [...this.scopes.values()].some(scope => scope.active?.link === link || scope.attempt?.link === link)) return;
    if (this.links.get(link.host) === link) this.links.delete(link.host);
    link.close();
  }

  private status(scope?: Scope): RuntimeConnection {
    const active = scope?.active;
    const attempt = scope?.attempt;
    return {
      available: sshAvailable(), hosts: this.savedHosts(),
      ...optionalField('target', active && { host: active.link.host, route: active.id, online: active.link.online, ...optionalField('error', active.link.error) }),
      ...optionalField('attempt', attempt && {
        id: attempt.id, host: attempt.link.host,
        state: attempt.link.online ? 'ready' : attempt.link.error ? 'failed' : 'connecting',
        ...optionalField('prompt', attempt.link.prompt), ...optionalField('error', attempt.link.error),
      }),
    };
  }

  disconnect(key: string): void {
    const scope = this.scopes.get(key);
    this.scopes.delete(key);
    scope?.active?.lifetime.abort();
    this.release(scope?.attempt?.link);
    this.release(scope?.active?.link);
  }

  control(key: string, action: string, args: Record<string, unknown>): RuntimeConnection {
    let scope = this.scopes.get(key);
    if (action === 'runtime.ssh.status') return this.status(scope);
    if (action === 'runtime.ssh.disconnect') {
      this.disconnect(key);
      return this.status();
    }
    if (action === 'runtime.ssh.connect') {
      const host = sshHost(args.host);
      if (!sshAvailable()) throw new Error('当前环境缺少 SSH 客户端，远程连接不可用');
      scope ??= {};
      this.scopes.set(key, scope);
      const previous = scope.attempt?.link;
      let link = this.links.get(host);
      if (!link || link.error) {
        this.links.set(host, link = new SshRuntime(host));
        void link.ready.catch(() => {});
      }
      scope.attempt = { id: randomUUID(), link };
      this.release(previous);
      return this.status(scope);
    }
    const attempt = scope?.attempt;
    if (!scope || !attempt || attempt.id !== args.id) throw new Error('SSH 连接请求已结束');
    switch (action) {
      case 'runtime.ssh.answer':
        attempt.link.answer(String(args.prompt), args.response);
        break;
      case 'runtime.ssh.cancel':
        delete scope.attempt;
        this.release(attempt.link);
        if (!scope.active) this.scopes.delete(key);
        break;
      case 'runtime.ssh.use': {
        if (!attempt.link.online) throw sshUnavailable(attempt.link.error ?? '远端 Mokrew 尚未就绪');
        const host = attempt.link.host;
        const next = [host, ...this.savedHosts().filter(item => item !== host)];
        mkdirSync(dirname(this.file), { recursive: true, mode: 0o700 });
        atomicWrite(this.file, JSON.stringify(next) + '\n');
        this.hosts = next;
        const previous = scope.active;
        delete scope.attempt;
        scope.active = { id: randomUUID(), link: attempt.link, lifetime: new AbortController() };
        previous?.lifetime.abort();
        this.release(previous?.link);
        break;
      }
      default: throw new Error('未知 SSH 连接操作');
    }
    return this.status(scope);
  }

  route(key: string, id: string): RuntimeRelay {
    const active = this.scopes.get(key)?.active;
    if (!active || active.id !== id) throw sshUnavailable('远程连接已切换，请重新选择运行端');
    if (!active.link.online) throw sshUnavailable(active.link.error ?? 'SSH 连接已断开，请重连或断开连接');
    return {
      request: (entry, method, path, body, signal) => active.link.request(
        entry, method, path, body, AbortSignal.any([active.lifetime.signal, signal]),
      ),
    };
  }

  close(): void {
    for (const { active } of this.scopes.values()) active?.lifetime.abort();
    for (const link of this.links.values()) link.close();
    this.links.clear();
    this.scopes.clear();
  }
}
