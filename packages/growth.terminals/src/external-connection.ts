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
import { randomUUID } from 'node:crypto';
import { setTimeout as delay } from 'node:timers/promises';
import type { ProcessEnvironment } from '@mokrew/contracts/environment';
import { obj } from '@mokrew/contracts/json-values';
import { StaleToolError } from '@mokrew/contracts/tool';
import type { Store } from '@mokrew/storage';
import type { TerminalOwner, TerminalSession } from './terminal-session.js';

type Bridge = Pick<ProcessEnvironment, 'terminalApplications' | 'launchExternalTerminal'>;
type Application = ReturnType<Bridge['terminalApplications']>[number];
type Placement = Application['placements'][number];
type Grant = { id: string; application: Application };
type Request = TerminalOwner & { id: string; application: Application; source: 'agent' | 'user'; resolve(value: Grant | undefined): void;
  result: Promise<Grant | undefined>; timeout: NodeJS.Timeout };
type Attachment = { terminal: TerminalSession; handle?: string; ticket?: string; release?: () => void;
  connected?: () => void };

export class ExternalTerminals {
  private grant: Grant | undefined;
  private request: Request | undefined;
  private readonly attachments = new Map<string, Attachment>();
  private applications: Application[] = [];
  private detectedAt = -Infinity;

  constructor(private readonly bridge: Bridge, private readonly store: Pick<Store, 'directory' | 'read' | 'write'>,
    private readonly changed: () => void) {
    const saved = obj(obj(store.read().settings.runtime).externalTerminal);
    const application = this.detect().find(app => app.id === saved.application && app.path === saved.path);
    if (application && typeof saved.id === 'string') this.grant = { id: saved.id, application };
  }
  private detect(): Application[] {
    if (Date.now() - this.detectedAt > 3000) {
      this.detectedAt = Date.now();
      this.applications = this.bridge.terminalApplications();
    }
    return this.applications;
  }
  get connecting(): boolean { return Boolean(this.request) }
  get connection(): Grant | undefined { return this.grant }
  refreshAvailable(): boolean {
    this.detectedAt = -Infinity;
    const current = this.grant?.application;
    return this.detect().some(app => !current || app.id === current.id && app.path === current.path);
  }
  status(refresh = false) {
    if (refresh) this.detectedAt = -Infinity;
    const candidate = ({ id, name, placements }: Application) => ({ id, name, placements });
    return omitUndefined({ candidates: this.detect().map(candidate), connection: this.grant && {
      id: this.grant.id, application: candidate(this.grant.application),
    }, pending: this.request && omitUndefined({ id: this.request.id, application: candidate(this.request.application), source: this.request.source,
      sessionId: this.request.sessionId, homeWorkspaceId: this.request.homeWorkspaceId }) });
  }
  ask(application: unknown, owner: TerminalOwner, source: Request['source'] = 'user'): Request {
    if (this.grant) throw new Error('外部终端已经连接');
    if (this.request) throw new Error('正在等待外部终端连接确认');
    const selected = application === undefined ? this.detect()[0] : this.detect().find(app => app.id === application);
    if (!selected) throw new Error('当前运行端没有可接入的外部终端');
    const id = randomUUID();
    const { promise: result, resolve } = Promise.withResolvers<Grant | undefined>();
    const timeout = setTimeout(() => this.cancel(id), 90_000);
    timeout.unref();
    this.request = { ...owner, id, application: selected, source, resolve, result, timeout };
    this.changed();
    return this.request;
  }
  cancel(id: string): void {
    if (this.request?.id === id) this.settle(undefined);
  }
  async connect(application: unknown, owner: TerminalOwner, signal: AbortSignal): Promise<Grant> {
    signal.throwIfAborted();
    const request = this.ask(application, owner, 'agent');
    const cancel = () => this.cancel(request.id);
    signal.addEventListener('abort', cancel, { once: true });
    try {
      const grant = await request.result;
      signal.throwIfAborted();
      if (!grant) throw new Error('外部终端连接被取消或确认已过期');
      return grant;
    } finally { signal.removeEventListener('abort', cancel) }
  }
  resolve(id: string, allow: boolean): Grant | undefined {
    const request = this.request;
    if (!request || request.id !== id) throw new Error('外部终端连接请求已过期');
    if (!allow) { this.settle(undefined); return }
    this.detectedAt = -Infinity;
    const application = this.detect().find(app => app.id === request.application.id && app.path === request.application.path);
    if (!application) {
      this.settle(undefined);
      throw new Error('外部终端已不可用');
    }
    const grant = { id: randomUUID(), application };
    this.store.write(state => {
      state.settings.runtime = { ...obj(state.settings.runtime),
        externalTerminal: { id: grant.id, application: application.id, path: application.path } };
    });
    this.grant = grant;
    this.settle(grant);
    return grant;
  }
  disconnect(): void {
    this.store.write(state => {
      const settings = { ...obj(state.settings.runtime) };
      delete settings.externalTerminal;
      state.settings.runtime = settings;
    });
    this.grant = undefined;
    if (this.request) this.settle(undefined);
    for (const id of this.attachments.keys()) this.remove(id);
    this.changed();
  }
  dispose(): void {
    if (this.request) this.settle(undefined);
    for (const id of this.attachments.keys()) this.remove(id);
  }
  private settle(grant: Grant | undefined): void {
    const request = this.request;
    if (!request) return;
    this.request = undefined;
    clearTimeout(request.timeout);
    request.resolve(grant);
    this.changed();
  }
  require(connectionId: unknown): Grant {
    if (!this.grant || connectionId !== this.grant.id) throw new StaleToolError('外部终端连接已改变，请重新列出连接');
    return this.grant;
  }
  attached(id: string): boolean { return Boolean(this.attachments.get(id)?.handle) }
  requireLive(terminal: TerminalSession): void {
    if (terminal.closed || !terminal.active) throw new StaleToolError('终端进程已结束，无法重新接入。请在原工作目录新建终端。');
  }
  requireAttached(terminal: TerminalSession): void {
    this.require(terminal.location.connectionId);
    if (terminal.closed || !terminal.active) throw new StaleToolError('终端进程已结束，请在原工作目录新建终端。');
    if (!this.attached(terminal.id)) throw new StaleToolError('外部终端窗口已断开，请先重新接入原终端。');
  }
  async open(terminal: TerminalSession, grant: Grant, placement: Placement, signal: AbortSignal): Promise<void> {
    signal.throwIfAborted();
    this.requireLive(terminal);
    if (!grant.application.placements.includes(placement)) throw new Error('外部终端不支持所选窗口位置');
    this.require(grant.id);
    if (this.attachments.has(terminal.id)) throw new Error('此终端的外部窗口已经打开或正在接入');
    const windowId = terminal.location.windowId;
    const ticket = randomUUID();
    const attachment: Attachment = { terminal, ticket };
    this.attachments.set(terminal.id, attachment);
    const ready = new Promise<void>(resolve => { attachment.connected = resolve });
    const exited = () => attachment.connected?.();
    terminal.exitWaiters.add(exited);
    try {
      const release = await this.bridge.launchExternalTerminal(grant.application, { ticket,
        directory: this.store.directory, title: terminal.title ?? 'Mokrew', placement, ...(windowId !== undefined && { windowId }) });
      if (this.attachments.get(terminal.id) !== attachment) { release(); throw new Error('外部终端连接已断开') }
      attachment.release = release;
      await Promise.race([ready, delay(18_000, undefined, { signal, ref: false })]);
      this.require(grant.id);
      signal.throwIfAborted();
      this.requireLive(terminal);
      if (this.attachments.get(terminal.id) !== attachment || !attachment.handle) throw new Error('外部终端未完成接入');
    } catch (error) {
      if (this.attachments.get(terminal.id) === attachment) this.remove(terminal.id);
      throw error;
    } finally { terminal.exitWaiters.delete(exited) }
  }
  attach(ticket: string) {
    const attachment = [...this.attachments.values()].find(item => item.ticket === ticket);
    if (!attachment || !attachment.terminal.active) throw new Error('终端接入凭证无效或已使用');
    this.require(attachment.terminal.location.connectionId);
    delete attachment.ticket;
    attachment.handle = randomUUID();
    attachment.connected?.();
    this.changed();
    return { handle: attachment.handle, ...attachment.terminal.transcript() };
  }
  use(handle: string): TerminalSession {
    const attachment = [...this.attachments.values()].find(item => item.handle === handle);
    if (!attachment) throw new Error('外部终端已断开');
    this.require(attachment.terminal.location.connectionId);
    return attachment.terminal;
  }
  detach(handle: string): boolean {
    const attachment = [...this.attachments.values()].find(item => item.handle === handle);
    if (!attachment) return false;
    this.remove(attachment.terminal.id);
    return true;
  }
  remove(id: string): void {
    const attachment = this.attachments.get(id);
    if (!attachment) return;
    this.attachments.delete(id);
    attachment.connected?.();
    try { attachment.release?.() } catch { /* The terminal launcher may still be exiting. */ }
    this.changed();
  }
}
