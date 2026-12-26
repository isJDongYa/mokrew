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
import { omitUndefined, optionalField, evictOldest, itemAt, isList, isObject } from '@mokrew/contracts/field-values';
import { createHash, randomUUID } from 'node:crypto';
import { basename, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import type { EmbeddedPage, FileEnvironment, NetworkEnvironment, WindowEnvironment } from '@mokrew/contracts/environment';
import type { Operations } from '@mokrew/contracts/operations';
import { decodeJson, obj, str, array } from '@mokrew/contracts/json-values';
import type { Obj } from '@mokrew/contracts/json-values';
import type { Resources } from '@mokrew/growth.resources/resources';
import { optionalString, sessionPermissionMode, string } from '@mokrew/contracts/schema';
import type { ApprovalTarget } from '@mokrew/contracts/schema';
import type { ToolKit } from '@mokrew/growth.tools/toolkit';
import { sessionOwner, tool } from '@mokrew/contracts/tool';
import type { Tool, ToolAvailability, ToolContext } from '@mokrew/contracts/tool';
import { ExtensionBridge } from './extension-bridge.js';
import { groupProperties, tabIds } from './chrome-extension/protocol.js';
import type { ExtensionInventory, ExtensionTab } from './chrome-extension/protocol.js';
import { abortable, loopback, Wire } from './devtools.js';
import type { PageCommands } from './devtools.js';

type Owner = { sessionId?: string; homeWorkspaceId?: string };
type Driver = { kind: 'embedded'; page: EmbeddedPage } |
  { kind: 'external'; wire: Wire; targetId: string; cdpSession: string; grant: string };
type Target = Owner & { id: string; title: string; url: string; driver: Driver };
type ExternalTab = { id: string; title: string; url: string };
type BrowserGrant = Owner & {
  id: string; wire: Wire; kind: 'window' | 'group' | 'tab'; selector?: number;
  cdpWindow?: number; nativeWindow?: number; extension?: string;
};

const chromeId = 'chrome';
const extensionId = 'oklnffmgillgaccondcfglnnjilblpgh';
const sameOwner = (a: Owner, b: Owner) => a.sessionId === b.sessionId && a.homeWorkspaceId === b.homeWorkspaceId;
const browserOwner = (context: ToolContext): Owner => (omitUndefined({ sessionId: sessionOwner(context), homeWorkspaceId: context.homeWorkspaceId }));
const bounded = (signal?: AbortSignal) => AbortSignal.any([AbortSignal.timeout(12_000), ...(signal ? [signal] : [])]);

function externalTab(value: unknown): ExternalTab | undefined {
  const target = obj(value);
  if (target.type !== 'page' || target.subtype === 'prerender' || typeof target.targetId !== 'string' || typeof target.url !== 'string') return;
  try {
    webAddress(target.url);
    return { id: target.targetId, title: str(target.title) ?? '', url: target.url };
  } catch { /* only web pages are exposed to tools */ }
  return undefined;
}
function webAddress(value: string): string {
  if (value === 'about:blank') return value;
  const url = new URL(value);
  if (!['http:', 'https:'].includes(url.protocol) || url.username || url.password) throw new Error('浏览器地址须为 HTTP 或 HTTPS');
  return url.toString();
}
function tabGrant(id: string, label: string): ApprovalTarget[] {
  return [{ kind: 'operation', capability: 'browser.tab', value: id, label: label || id }];
}
function debuggerRoot(value: string): string {
  const url = new URL(value);
  if (!['http:', 'https:'].includes(url.protocol) || !loopback.has(url.hostname) || url.username || url.password) {
    throw new Error('请输入运行端本机的 Chrome 调试地址');
  }
  return url.origin;
}
async function metadata(network: NetworkEnvironment, root: string, signal: AbortSignal) {
  const result = await network.request(new URL('/json/version', root), {
    redirect: 'error', signal: AbortSignal.any([signal, AbortSignal.timeout(4500)]),
  });
  if (!result.ok) { await result.body?.cancel(); throw new Error('Chrome 调试入口 HTTP ' + result.status); }
  const metadata:unknown=await result.json();
  return obj(metadata);
}

export class Browser {
  private readonly pages = new Map<string, Target>();
  private readonly grants = new Map<string, BrowserGrant>();
  private readonly attachJobs = new Map<string, Promise<Target>>();
  private wire: Wire | undefined;
  private extension: string | undefined;
  private pairing: Promise<void> | undefined;
  private pairRetry: NodeJS.Timeout | undefined;
  private address: string | undefined;
  private pending: { controller: AbortController; result: Promise<void> } | undefined;
  private readonly lifetime = new AbortController();
  private readonly bridge = new ExtensionBridge(() => {
    if (!this.bridge.has(this.extension)) this.extension = undefined;
    this.emit();
    if (!this.extension) void this.pairExtension();
  });
  readonly listeners = new Set<() => void>();

  constructor(private readonly directory: string, private readonly dataDirectory: string,
    readonly toolKit: Pick<ToolKit, 'path' | 'plan' | 'scope' | 'register'>, readonly resources: Pick<Resources, 'create'>,
    private readonly network: NetworkEnvironment, private readonly window: WindowEnvironment, private readonly files: FileEnvironment,
    readonly context: (args: Record<string, unknown>, signal: AbortSignal) => ToolContext) { this.install() }

  subscribe(listener: () => void): () => void {
    this.listeners.add(listener);
    return () => this.listeners.delete(listener);
  }
  private emit(): void { for (const listener of this.listeners) listener() }
  private publicPage(target: Target) {
    const external = target.driver.kind === 'external';
    return { id: target.id, title: target.title, url: target.url, backend: external ? chromeId : 'embedded',
      ...(external && { externalBrowser: chromeId }), managed: !external,
      ...optionalField('sessionId', target.sessionId), ...optionalField('homeWorkspaceId', target.homeWorkspaceId) };
  }
  list(owner?: Owner) {
    return [...this.pages.values()].filter(page => !owner || sameOwner(page, owner)).map(page => this.publicPage(page));
  }
  private get(id: string): Target {
    const page = this.pages.get(id);
    if (!page) throw new Error('页面已关闭或未连接');
    return page;
  }
  pageInScope(id: string, owner?: Owner): string {
    if (owner && !sameOwner(this.get(id), owner)) throw new Error('页面不属于当前会话或首页');
    return id;
  }
  exposedPage(id: string, context: ToolContext): string {
    const page = this.get(this.pageInScope(id, browserOwner(context)));
    if (page.driver.kind === 'embedded' && !this.embedded(context)) throw new Error('当前客户端没有内置浏览器宿主');
    return page.id;
  }
  private remember(page: Target): Target {
    this.pages.set(page.id, page);
    this.emit();
    return page;
  }
  private location(page: Target, title: string, url: string): void {
    if (page.title === title && page.url === url) return;
    page.title = title;
    page.url = url;
    this.emit();
  }
  private embedded(context?: ToolAvailability) { return context?.entry === 'desktop' && this.window.hasEmbedded(); }
  open(url: string, context: ToolContext, id: string = randomUUID()) {
    if (!this.embedded(context)) throw new Error('当前客户端没有内置浏览器宿主');
    const destination = webAddress(url);
    const owner = browserOwner(context);
    const existing = this.pages.get(id);
    if (existing) {
      this.pageInScope(id, owner);
      return this.publicPage(existing);
    }
    const page = this.window.openEmbedded(id, destination, {
      changed: (title, address) => {
        const target = this.pages.get(id);
        if (target) this.location(target, title, address || target.url);
      },
      closed: () => { if (this.pages.delete(id)) this.emit() },
    });
    if (!page) throw new Error('内置浏览器宿主不可用');
    return this.publicPage(this.remember({ id, title: '', url: destination, driver: { kind: 'embedded', page }, ...owner }));
  }

  private async reachable(signal: AbortSignal): Promise<boolean> {
    // Reading a profile or finding an installed app does not prove a debugger is listening.
    const endpoint = this.window.chromeEndpoint();
    const origins = new Set([this.address, endpoint?.replace(/^ws:/u, 'http:')].filter((x): x is string => !!x));
    for (const address of origins) {
      try {
        const info = await metadata(this.network, debuggerRoot(address), AbortSignal.any([signal, AbortSignal.timeout(900)]));
        if (str(info.webSocketDebuggerUrl)) return true;
      } catch { signal.throwIfAborted() }
    }
    return false;
  }
  private candidate(): boolean { return this.bridge.ready || Boolean(this.window.chromeEndpoint()) || this.window.chromeCandidate(); }
  externalBrowsers() {
    return [{ id: chromeId, name: 'Chrome', settingsUrl: 'chrome://inspect/#remote-debugging', minimumVersion: 144, ...optionalField('address', this.address),
      status: this.wire?.connected ? 'connected' as const : this.pending ? 'connecting' as const : 'disconnected' as const,
      available: this.candidate(), extension: this.bridge.has(this.extension) }];
  }
  private settingsPath() { return join(this.directory, 'connection.json') }
  private saveConnection(active: boolean) {
    this.files.mkdirSync(this.directory, { recursive: true, mode: 0o700 });
    this.files.atomicWrite(this.settingsPath(), Buffer.from(JSON.stringify({ address: this.address, active }) + '\n'));
  }
  async recover() {
    if (!this.files.existsSync(this.settingsPath())) return;
    try {
      const saved = decodeJson(this.files.readFileSync(this.settingsPath(), 'utf8'),obj);
      if (typeof saved.address === 'string') this.address = debuggerRoot(saved.address);
      if (saved.active === true && (this.window.chromeEndpoint() || this.address)) {
        // Chrome can require the user to approve again. Recovery must not stall startup.
        void this.connectExternal(chromeId, undefined, false, this.lifetime.signal).catch(() => {});
      }
    } catch { /* Browsers can be connected again from their current endpoint. */ }
  }
  installExtension() {
    const assets = fileURLToPath(new URL('../assets/chrome-extension/', import.meta.url));
    const cli = fileURLToPath(new URL('../../../../cli.js', import.meta.url));
    return this.window.prepareChromeExtension(assets, this.dataDirectory, cli, extensionId);
  }
  joinExtension(id: string) {
    if (id !== extensionId) throw new Error('不是 Mokrew 随包提供的 Chrome 扩展');
    return this.bridge.join();
  }
  nextExtension(id: string, signal: AbortSignal) { return this.bridge.next(id, signal); }
  replyExtension(id: string, message: unknown) { this.bridge.reply(id, message); }
  leaveExtension(id: string) { this.bridge.leave(id); }

  private clearWire(wire: Wire) {
    if (this.wire !== wire) return;
    clearTimeout(this.pairRetry);
    this.pairRetry = undefined;
    this.wire = undefined;
    this.extension = undefined;
    for (const [id, page] of this.pages) if (page.driver.kind === 'external' && page.driver.wire === wire) this.pages.delete(id);
    this.grants.clear();
    this.emit();
  }
  disconnectExternal(browser: string, preserve = false) {
    if (browser !== chromeId) throw new Error('该外部浏览器尚未接入');
    const pending = this.pending;
    this.pending = undefined;
    pending?.controller.abort(new Error('已取消连接 Chrome'));
    const wire = this.wire;
    if (wire) { this.clearWire(wire); wire.close(); }
    if (!preserve) this.saveConnection(false);
    this.emit();
  }
  async connectExternal(browser: string, address: string | undefined, reconnect: boolean, signal: AbortSignal): Promise<void> {
    signal.throwIfAborted();
    this.lifetime.signal.throwIfAborted();
    if (browser !== chromeId) throw new Error('该外部浏览器尚未接入');
    if (reconnect) this.disconnectExternal(browser, true);
    if (this.wire?.connected) return;
    if (this.pending) return abortable(this.pending.result, signal);
    const root = address ? debuggerRoot(address) : this.address;
    const controller = new AbortController();
    const deadline = AbortSignal.any([controller.signal, this.lifetime.signal, signal, AbortSignal.timeout(65_000)]);
    const result = this.authorizeExternal(root, deadline).finally(() => {
      if (this.pending?.controller === controller) { this.pending = undefined; this.emit(); }
    });
    this.pending = { controller, result };
    this.emit();
    await result;
  }
  private async authorizeExternal(root: string | undefined, signal: AbortSignal) {
    const detected = this.window.chromeEndpoint();
    let origin = root;
    let endpoint: string | undefined;
    if (origin) {
      try { endpoint = str((await metadata(this.network, origin, signal)).webSocketDebuggerUrl); }
      catch (error) { if (!detected) throw error; origin = undefined; }
    }
    endpoint ??= detected;
    if (!endpoint) throw new Error('没有可连接的 Chrome 调试端点，请在 Chrome 的 chrome://inspect/#remote-debugging 开启远程调试');
    let wire: Wire | undefined;
    try {
      wire = await Wire.connect(this.window, endpoint, signal);
      await wire.send('Target.setDiscoverTargets', { discover: true }, undefined, signal);
      signal.throwIfAborted();
      this.address = origin;
      this.saveConnection(true);
    } catch (error) {
      wire?.close();
      try { signal.throwIfAborted() }
      catch (reason) { if (!isObject(reason) || reason.name !== 'TimeoutError') throw reason }
      throw new Error('Chrome 调试连接未建立。请在 Chrome 中确认授权后重试', { cause: error });
    }
    const active = wire;
    this.wire = active;
    active.onClose = () => this.clearWire(active);
    active.onEvent = (method, params) => {
      for (const [id, page] of this.pages) {
        if (page.driver.kind !== 'external' || page.driver.wire !== active) continue;
        if (method === 'Target.targetInfoChanged' && obj(params.targetInfo).targetId === page.driver.targetId) {
          const tab = externalTab(params.targetInfo);
          if (tab) this.location(page, tab.title, tab.url);
          else { this.pages.delete(id); this.emit(); }
        }
        if (method === 'Target.targetDestroyed' && params.targetId === page.driver.targetId ||
          method === 'Target.detachedFromTarget' && params.sessionId === page.driver.cdpSession) {
          this.pages.delete(id);
          this.emit();
        }
      }
    };
    await this.pairExtension();
    this.emit();
  }
  private pairExtension() {
    const wire = this.wire;
    if (!wire?.connected || !this.bridge.ready || this.bridge.has(this.extension)) return Promise.resolve();
    if (this.pairing) return this.pairing;
    clearTimeout(this.pairRetry);
    this.pairRetry = undefined;
    this.pairing = (async () => {
      const signal = AbortSignal.any([this.lifetime.signal, AbortSignal.timeout(3500)]);
      try {
        const { targetInfos } = await wire.send('Target.getTargets', {}, undefined, signal);
        const targets = new Set(array(targetInfos).flatMap(info => typeof obj(info).targetId === 'string' ? [String(obj(info).targetId)] : []));
        const extension = await this.bridge.locate(targets, signal);
        if (this.wire === wire && extension && this.bridge.has(extension)) { this.extension = extension; this.emit(); }
      } catch { /* CDP still works while the extension is unavailable. */ }
    })().finally(() => {
      this.pairing = undefined;
      if (this.wire?.connected && this.bridge.ready && !this.bridge.has(this.extension)) {
        this.pairRetry = setTimeout(() => { void this.pairExtension(); }, 3000);
        this.pairRetry.unref();
      }
    });
    return this.pairing;
  }
  private connected(id: unknown): Wire {
    if (id !== chromeId || !this.wire?.connected) throw new Error('外部 Chrome 连接不可用');
    return this.wire;
  }
  private async inventory(wire: Wire, signal: AbortSignal) {
    await this.pairExtension();
    const extension = this.extension;
    if (wire !== this.wire || !this.bridge.has(extension)) throw new Error('当前 Chrome 连接需要配套扩展');
    return { extension, state: await this.bridge.call(extension, { method: 'inventory', params: {} }, signal) };
  }
  private async attach(grant: BrowserGrant, targetId: string, signal: AbortSignal): Promise<Target> {
    const existing = [...this.pages.values()].find(page => page.driver.kind === 'external' &&
      page.driver.targetId === targetId && page.driver.grant === grant.id);
    if (existing) return existing;
    const key = grant.id + ':' + targetId;
    const pending = this.attachJobs.get(key);
    if (pending) return abortable(pending, signal);
    const active = (async () => {
      const { targetInfo } = await grant.wire.send('Target.getTargetInfo', { targetId }, undefined, signal);
      const tab = externalTab(targetInfo);
      if (!tab) throw new Error('Chrome 页面已关闭或不可读取');
      const reply = await grant.wire.send('Target.attachToTarget', { targetId, flatten: true }, undefined, signal);
      const cdpSession = string(reply.sessionId, 'Chrome 标签页调试连接');
      if (grant.wire !== this.wire || !this.grants.has(grant.id) || signal.aborted) {
        void grant.wire.send('Target.detachFromTarget', { sessionId: cdpSession }).catch(() => {});
        throw new Error('外部窗口授权已失效');
      }
      return this.remember({ ...tab, ...optionalField('sessionId', grant.sessionId), ...optionalField('homeWorkspaceId', grant.homeWorkspaceId), id: randomUUID(),
        driver: { kind: 'external', wire: grant.wire, targetId, cdpSession, grant: grant.id } });
    })().finally(() => this.attachJobs.delete(key));
    this.attachJobs.set(key, active);
    return active;
  }

  private grant(id: unknown, owner?: Owner): BrowserGrant {
    const grant = typeof id === 'string' ? this.grants.get(id) : undefined;
    if (!grant || grant.wire !== this.wire || !grant.wire.connected || owner && !sameOwner(grant, owner)) {
      throw new Error('外部窗口或共享范围不属于当前会话');
    }
    if (grant.extension && !this.bridge.has(grant.extension)) throw new Error('外部浏览器共享已断开，请重新共享');
    return grant;
  }
  private windowGrant(id: unknown, owner: Owner): BrowserGrant {
    const grant = this.grant(id, owner);
    if (grant.kind !== 'window') throw new Error('此操作需要窗口级授权');
    return grant;
  }
  private async cdpWindow(wire: Wire, targetId: string, signal: AbortSignal): Promise<number> {
    const result = await wire.send('Browser.getWindowForTarget', { targetId }, undefined, signal);
    if (typeof result.windowId !== 'number') throw new Error('无法确定目标所在的 Chrome 窗口');
    return result.windowId;
  }
  private async matchNativeWindow(grant: BrowserGrant, state: ExtensionInventory, signal: AbortSignal): Promise<number | undefined> {
    if (grant.nativeWindow !== undefined) return grant.nativeWindow;
    const existing = [...this.pages.values()].flatMap(page => page.driver.kind === 'external' && page.driver.grant === grant.id
      ? [page.driver.targetId] : []);
    const candidate = state.tabs.find(tab => existing.includes(tab.target));
    if (candidate && await this.cdpWindow(grant.wire, candidate.target, signal).catch(() => undefined) === grant.cdpWindow) {
      return grant.nativeWindow = candidate.windowId;
    }
    for (const window of state.windows) {
      const tab = state.tabs.find(tab => tab.windowId === window.id);
      if (tab && await this.cdpWindow(grant.wire, tab.target, signal).catch(() => undefined) === grant.cdpWindow) {
        return grant.nativeWindow = window.id;
      }
    }
    return undefined;
  }
  private async scopedTabs(grant: BrowserGrant, state: ExtensionInventory, signal: AbortSignal): Promise<ExtensionTab[]> {
    if (grant.kind === 'tab') return state.tabs.filter(tab => tab.id === grant.selector);
    if (grant.kind === 'group') return state.tabs.filter(tab => tab.groupId === grant.selector);
    const window = await this.matchNativeWindow(grant, state, signal);
    return state.tabs.filter(tab => tab.windowId === window);
  }
  private async checkExternalPage(page: Target, signal: AbortSignal) {
    const driver = page.driver;
    if (driver.kind !== 'external') return;
    const grant = this.grant(driver.grant);
    if (grant.extension) {
      const state = await this.bridge.call(grant.extension, { method: 'inventory', params: {} }, signal);
      if ((await this.scopedTabs(grant, state, signal)).some(tab => tab.target === driver.targetId)) return;
      throw new Error('Chrome 标签页已移出所授权的范围');
    }
    if (await this.cdpWindow(grant.wire, driver.targetId, signal) !== grant.cdpWindow) {
      throw new Error('Chrome 标签页已移出所授权的窗口');
    }
  }
  private async externalList(owner: Owner, signal: AbortSignal) {
    const wire = this.connected(chromeId);
    const deadline = bounded(signal);
    const live = this.bridge.has(this.extension) ? await this.inventory(wire, deadline) : undefined;
    const windows: {
      id: string; scope: BrowserGrant['kind']; tabs: ReturnType<Browser['publicPage']>[];
      groups: ExtensionInventory['groups'];
    }[] = [];
    for (const grant of this.grants.values()) {
      if (grant.wire !== wire || !sameOwner(grant, owner) || grant.extension && !this.bridge.has(grant.extension)) continue;
      const tabs = live ? await this.scopedTabs(grant, live.state, deadline) : undefined;
      if (tabs) {
        for (const tab of tabs) await this.attach(grant, tab.target, deadline).catch(() => {});
      }
      const targets = tabs && new Set(tabs.map(tab => tab.target));
      const pages = [...this.pages.values()].filter(page => page.driver.kind === 'external' &&
        page.driver.grant === grant.id && (!targets || targets.has(page.driver.targetId))).map(page => this.publicPage(page));
      const groups = live?.state.groups.filter(group => tabs?.some(tab => tab.groupId === group.id)) ?? [];
      windows.push({ id: grant.id, scope: grant.kind, tabs: pages, groups });
    }
    return { connections: [{ id: chromeId, name: 'Chrome', debugging: true, extension: Boolean(live), windows }] };
  }
  private async createWindow(wire: Wire, owner: Owner, url: string, signal: AbortSignal) {
    const reply = await wire.send('Target.createTarget', { url: 'about:blank', newWindow: true }, undefined, signal);
    const targetId = string(reply.targetId, 'Chrome 新建标签页');
    const id = randomUUID();
    try {
      const cdpWindow = await this.cdpWindow(wire, targetId, signal);
      if (wire !== this.wire) throw new Error('Chrome 连接已改变');
      const grant: BrowserGrant = { ...owner, id, cdpWindow, kind: 'window', wire };
      this.grants.set(id, grant);
      const page = await this.attach(grant, targetId, signal);
      if (url !== 'about:blank') await this.navigate(page.id, url, signal);
      return { windowId: id, tab: this.publicPage(page) };
    } catch (error) {
      this.grants.delete(id);
      for (const [pageId, page] of this.pages) if (page.driver.kind === 'external' && page.driver.grant === id) this.pages.delete(pageId);
      await wire.send('Target.closeTarget', { targetId }).catch(() => {});
      this.emit();
      throw error;
    }
  }
  private async windowTargets(grant: BrowserGrant, signal: AbortSignal) {
    const { targetInfos } = await grant.wire.send('Target.getTargets', {}, undefined, signal);
    const candidates = array(targetInfos).map(externalTab).filter((tab): tab is ExternalTab => tab !== undefined);
    const targets = await Promise.all(candidates.map(async tab => {
      const id = await this.cdpWindow(grant.wire, tab.id, signal).catch(() => undefined);
      return id === grant.cdpWindow ? tab.id : undefined;
    }));
    return targets.filter((id): id is string => id !== undefined);
  }
  private async windowAction(wire: Wire, args: Obj, owner: Owner, signal: AbortSignal) {
    const action = args.action;
    if (action === 'create') return this.createWindow(wire, owner, webAddress(optionalString(args.url, '网址') ?? 'about:blank'), signal);
    if (action !== 'focus' && action !== 'close') throw new Error('未知窗口操作');
    const grant = this.windowGrant(args.windowId, owner);
    if (this.bridge.has(this.extension)) {
      const { extension, state } = await this.inventory(wire, signal);
      const id = await this.matchNativeWindow(grant, state, signal);
      if (id === undefined || !state.windows.some(window => window.id === id)) throw new Error('Chrome 窗口已关闭');
      await this.bridge.call(extension, { method: action === 'focus' ? 'window.focus' : 'window.close', params: { windowId: id } }, signal);
    } else {
      if (grant.cdpWindow === undefined) throw new Error('该窗口的 Chrome 扩展连接已断开');
      const targets = await this.windowTargets(grant, signal);
      if (!targets.length) throw new Error('Chrome 窗口已关闭');
      if (action === 'focus') await wire.send('Target.activateTarget', { targetId: targets[0] }, undefined, signal);
      else for (const targetId of targets) await wire.send('Target.closeTarget', { targetId }, undefined, signal);
    }
    if (action === 'close') { this.grants.delete(grant.id); this.emit(); }
    return { windowId: grant.id };
  }
  private async browserShare(wire: Wire, kind: BrowserGrant['kind'], context: ToolContext) {
    const { extension } = await this.inventory(wire, bounded(context.signal));
    const selected = await this.bridge.call(extension, { method: 'share',
      params: { kind, title: context.session.name } }, context.signal, 80_000);
    if (selected.kind !== kind || !Number.isSafeInteger(selected.id)) throw new Error('Chrome 共享范围无效');
    const { extension: active, state } = await this.inventory(wire, bounded(context.signal));
    if (active !== extension) throw new Error('Chrome 扩展连接已改变');
    const id = randomUUID();
    const grant: BrowserGrant = { ...browserOwner(context), id, kind, wire, extension, selector: selected.id,
      ...((kind === 'window') && { nativeWindow: selected.id }) };
    const tabs = await this.scopedTabs(grant, state, bounded(context.signal));
    if (!tabs.length) throw new Error('所选的 Chrome 资源已不可用');
    this.grants.set(id, grant);
    this.emit();
    return { windowId: id, scope: kind };
  }
  private async scopedTab(id: unknown, owner: Owner, state: ExtensionInventory, signal: AbortSignal) {
    const page = this.get(this.pageInScope(string(id, '页面 ID'), owner));
    const driver = page.driver;
    if (driver.kind !== 'external') throw new Error('请选择外部 Chrome 标签页');
    const grant = this.grant(driver.grant, owner);
    const tab = (await this.scopedTabs(grant, state, signal)).find(item => item.target === driver.targetId);
    if (!tab) throw new Error('Chrome 标签页已关闭或移出授权范围');
    return { grant, tab, page };
  }
  private async tabAction(wire: Wire, args: Obj, owner: Owner, signal: AbortSignal) {
    const { extension, state } = await this.inventory(wire, signal);
    if (args.action === 'open') {
      const grant = this.windowGrant(args.windowId, owner);
      const windowId = await this.matchNativeWindow(grant, state, signal);
      if (windowId === undefined || !state.windows.some(window => window.id === windowId)) throw new Error('Chrome 窗口已关闭');
      const tab = await this.bridge.call(extension, { method: 'tab.create',
        params: { windowId, url: webAddress(optionalString(args.url, '网址') ?? 'about:blank') } }, signal);
      // Chrome can report the new tab before DevTools publishes the page target.
      for (let attempt = 0; attempt < 4; attempt += 1) {
        const next = await this.bridge.call(extension, { method: 'inventory', params: {} }, signal);
        const target = next.tabs.find(item => item.id === tab.id && item.windowId === windowId);
        if (target) return this.publicPage(await this.attach(grant, target.target, signal));
        await abortable(new Promise(resolve => setTimeout(resolve, 150)), signal);
      }
      return { windowId: grant.id, tabId: tab.id };
    }
    const { tab, page, grant } = await this.scopedTab(args.id, owner, state, signal);
    if (args.action === 'move') {
      this.windowGrant(grant.id, owner);
      const destination = this.windowGrant(args.windowId, owner);
      const windowId = await this.matchNativeWindow(destination, state, signal);
      if (windowId === undefined || !state.windows.some(window => window.id === windowId)) throw new Error('目标 Chrome 窗口已关闭');
      const index = args.index ?? -1;
      if (typeof index !== 'number' || !Number.isSafeInteger(index) || index < -1) throw new Error('标签页位置无效');
      await this.bridge.call(extension, { method: 'tab.move', params: { tabId: tab.id, windowId, index } }, signal);
      if (page.driver.kind === 'external') page.driver.grant = destination.id;
      this.emit();
    } else if (args.action === 'focus' || args.action === 'close') {
      await this.bridge.call(extension, { method: args.action === 'focus' ? 'tab.focus' : 'tab.close', params: { tabId: tab.id } }, signal);
    } else throw new Error('未知标签页操作');
    return { id: page.id };
  }
  private async groupAction(wire: Wire, args: Obj, owner: Owner, signal: AbortSignal) {
    const { extension, state } = await this.inventory(wire, signal);
    const grant = this.grant(args.windowId, owner);
    const tabs = await this.scopedTabs(grant, state, signal);
    const group = args.action === 'create' ? undefined : state.groups.find(item => item.id === args.groupId && tabs.some(tab => tab.groupId === item.id)
      && state.tabs.every(tab => tab.groupId !== item.id || tabs.some(scoped => scoped.id === tab.id)));
    if (args.action !== 'create' && !group) throw new Error('该标签组已关闭或未授权');
    const properties = { title: args.title, color: args.color, collapsed: args.collapsed };
    if (!groupProperties(properties)) throw new Error('标签组属性无效');
    if (group && args.action === 'update') return this.bridge.call(extension, { method: 'group.update', params: { groupId: group.id, properties } }, signal);
    if (group && args.action === 'ungroup') {
      const members = tabs.filter(tab => tab.groupId === group.id).map(tab => tab.id);
      if (!tabIds(members)) throw new Error('该标签组已关闭或未授权');
      return this.bridge.call(extension, { method: 'group.ungroup', params: { tabIds: members } }, signal);
    }
    if (group && args.action === 'move') {
      const index = args.index ?? -1;
      if (typeof index !== 'number' || !Number.isSafeInteger(index) || index < -1) throw new Error('分组位置无效');
      return this.bridge.call(extension, { method: 'group.move', params: { groupId: group.id, index } }, signal);
    }
    if (args.action !== 'create' && args.action !== 'add') throw new Error('未知标签组操作');
    this.windowGrant(grant.id, owner);
    if (!isList(args.tabs) || !args.tabs.length) throw new Error('请选择至少一个页面加入标签组');
    const selected: number[] = [];
    for (const id of new Set<unknown>(args.tabs)) {
      const { tab } = await this.scopedTab(id, owner, state, signal);
      if (!tabs.some(authorized => authorized.id === tab.id)) throw new Error('请选择目标窗口内的标签页');
      selected.push(tab.id);
    }
    const windowId = await this.matchNativeWindow(grant, state, signal);
    if (!tabIds(selected)) throw new Error('请选择至少一个页面加入标签组');
    if (group) return this.bridge.call(extension, { method: 'group.add', params: { groupId: group.id, tabIds: selected } }, signal);
    if (windowId === undefined) throw new Error('Chrome 窗口已关闭');
    return this.bridge.call(extension, { method: 'group.create', params: { windowId, tabIds: selected, properties } }, signal);
  }

  private async run<T>(id: string, action: (wire: PageCommands, page: Target) => Promise<T>, signal?: AbortSignal): Promise<T> {
    const page = this.get(id);
    const abort = bounded(signal ? AbortSignal.any([this.lifetime.signal, signal]) : this.lifetime.signal);
    const { driver } = page;
    if (driver.kind === 'embedded') return action({ send: (method, params) => {
      abort.throwIfAborted();
      return abortable(driver.page.command(method, params ?? {}), abort);
    } }, page);
    await this.checkExternalPage(page, abort);
    return action({ send: (method, params) => driver.wire.send(method, params, driver.cdpSession, abort) }, page);
  }

  async focus(id: string, signal: AbortSignal): Promise<void> {
    const page = this.get(id);
    const { driver } = page;
    if (driver.kind === 'external') {
      await this.checkExternalPage(page, bounded(signal));
      await driver.wire.send('Target.activateTarget', { targetId: driver.targetId }, undefined, signal);
    }
    else await this.run(id, wire => wire.send('Page.bringToFront'), signal);
  }
  async reload(id: string, signal: AbortSignal): Promise<void> {
    await this.run(id, wire => wire.send('Page.reload'), signal);
  }
  async history(id: string, direction: number, signal: AbortSignal): Promise<void> {
    await this.run(id, async wire => {
      const { currentIndex, entries } = await wire.send('Page.getNavigationHistory');
      const entry = obj(array(entries)[Number(currentIndex) + direction]);
      if (typeof entry.id !== 'number') return;
      await wire.send('Page.navigateToHistoryEntry', { entryId: entry.id });
    }, signal);
  }
  async navigate(id: string, url: string, signal?: AbortSignal) {
    return this.run(id, async (wire, page) => {
      const destination = webAddress(url);
      const result = await wire.send('Page.navigate', { url: destination });
      if (result.errorText) throw new Error(String(result.errorText));
      page.url = destination; this.emit();
      return this.publicPage(page);
    }, signal);
  }
  /** Device sharing can operate only on an already-open embedded page of this session.
   * Reconstruct the visible control list on every action. Peers never supply executable
   * code, DOM queries, external browser tab IDs, navigation URLs or local file paths. */
  async observePeer(session:string,id:string,action:Obj,signal:AbortSignal) {
    return this.run(id,async (wire,page)=>{
      if (page.driver.kind!=='embedded'||page.sessionId!==session) throw new Error('页面不属于当前会话');
      webAddress(page.url);
      if (action.action==='snapshot') {
        const frame=await wire.send('Page.captureScreenshot',{format:'png',fromSurface:true});
        return {id,title:page.title,url:page.url,data:string(frame.data,'截图内容')};
      }
      const inspect=async()=>{
        const frame=await wire.send('Runtime.evaluate',{returnByValue:true,expression:`(() => {
          const controls=[];
          const candidates=document.querySelectorAll('a[href],button,textarea,input,[role="button"]');
          for (let index=0; index<candidates.length && controls.length<120 && index<3000; index++) {
            const el=candidates[index],box=el.getBoundingClientRect();
            if (el.disabled || !box.width || !box.height || box.bottom<=0 || box.top>=innerHeight ||
                box.right<=0 || box.left>=innerWidth || getComputedStyle(el).visibility!=='visible') continue;
            if (el.tagName==='INPUT' && !['text','search','email','url','tel'].includes(el.type)) continue;
            if (el.tagName==='A' && !['http:','https:'].includes(el.protocol)) continue;
            const editable=!el.readOnly && ['INPUT','TEXTAREA'].includes(el.tagName);
            const label=(el.getAttribute('aria-label') || el.innerText || el.placeholder || el.title || el.tagName).slice(0,180);
            controls.push({selector:'ref-'+index,label,editable,x:Math.round(box.left+box.width/2),y:Math.round(box.top+box.height/2)});
          }
          return {title:document.title,url:location.href,width:innerWidth,height:innerHeight,
            text:document.body?.innerText?.slice(0,60000)||'',controls,epoch:performance.timeOrigin,scrollY};
        })()`});
        const value=obj(obj(frame.result).value);
        webAddress(string(value.url,'网址'));
        const token=createHash('sha256').update(JSON.stringify(value)).digest('base64url');
        return {...value,token};
      };
      const previous=await inspect();
      if (!action.action) return previous;
      if (previous.token!==action.token) throw new Error('页面已变化，请重新查看');
      if (action.action==='scroll') {
        await wire.send('Input.dispatchMouseEvent',{type:'mouseWheel',x:150,y:160,deltaX:0,deltaY:action.delta});
      } else {
        const target=array(obj(previous).controls).map(obj).find(t=>t.selector===action.selector);
        if (!target||action.action==='type'&&!target.editable) throw new Error('控件已变化');
        for (const type of ['mousePressed','mouseReleased']) {
          await wire.send('Input.dispatchMouseEvent',{type,x:target.x,y:target.y,button:'left',clickCount:1});
        }
        if (action.action==='type') {
          const focused=await wire.send('Runtime.evaluate',{returnByValue:true,expression:`(() => {
            const el=document.activeElement;
            if (!el||el.disabled||el.readOnly||!(el.tagName==='TEXTAREA'||el.tagName==='INPUT'&&
              ['text','search','email','url','tel'].includes(el.type))) return null;
            return 'ref-'+String([...document.querySelectorAll('a[href],button,textarea,input,[role="button"]')].indexOf(el));
          })()`});
          if (obj(focused.result).value!==target.selector) throw new Error('请重新选择输入框');
          await wire.send('Input.insertText',{text:action.text});
        }
      }
      this.emit();
      return inspect();
    },signal);
  }
  async read(id: string, signal?: AbortSignal, fullText = false) {
    return this.run(id, async (wire, page) => {
      const text = fullText ? 'document.body?.innerText' : 'document.body?.innerText?.slice(0,60000)';
      const expression = '({title:document.title,url:location.href,text:' + text + '||"",width:innerWidth,height:innerHeight})';
      const frame = await wire.send('Runtime.evaluate', { expression, returnByValue: true });
      const value = obj(obj(frame.result).value);
      this.location(page, str(value.title) ?? page.title, str(value.url) ?? page.url);
      return { ...this.publicPage(page), ...value };
    }, signal);
  }
  screenshot(id: string, signal?: AbortSignal) {
    return this.run(id, async (wire, page) => {
      const frame = await wire.send('Page.captureScreenshot', { format: 'png', fromSurface: true });
      return { ...this.publicPage(page), base64: string(frame.data, '截图内容') };
    }, signal);
  }
  async click(id: string, args: Obj, signal?: AbortSignal) {
    return this.run(id, async wire => {
      let { x, y } = args;
      if (typeof args.selector === 'string') {
        const root = obj((await wire.send('DOM.getDocument')).root);
        const node = await wire.send('DOM.querySelector', { nodeId: root.nodeId, selector: args.selector });
        if (!node.nodeId) throw new Error('所选元素不存在');
        await wire.send('DOM.scrollIntoViewIfNeeded', { nodeId: node.nodeId });
        const box = array(obj((await wire.send('DOM.getBoxModel', { nodeId: node.nodeId })).model).content).map(Number);
        if (box.length !== 8) throw new Error('无法定位页面元素');
        x = (itemAt(box, 0) + itemAt(box, 4)) / 2;
        y = (itemAt(box, 1) + itemAt(box, 5)) / 2;
      }
      if (typeof x !== 'number' || typeof y !== 'number' || !Number.isFinite(x) || !Number.isFinite(y)) throw new Error('页面坐标无效');
      for (const type of ['mousePressed', 'mouseReleased']) {
        await wire.send('Input.dispatchMouseEvent', { type, x, y, button: 'left', clickCount: 1 });
      }
      this.emit();
    }, signal);
  }
  async type(id: string, text: string, signal?: AbortSignal) {
    return this.run(id, async wire => {
      await wire.send('Input.insertText', { text });
      this.emit();
    }, signal);
  }
  async upload(id: string, selector: string, path: string, signal?: AbortSignal) {
    return this.run(id, async wire => {
      const root = obj((await wire.send('DOM.getDocument')).root);
      const node = await wire.send('DOM.querySelector', { nodeId: root.nodeId, selector });
      if (!node.nodeId) throw new Error('找不到上传控件');
      await wire.send('DOM.setFileInputFiles', { nodeId: node.nodeId, files: [path] });
      this.emit();
    }, signal);
  }
  async scroll(id: string, direction: number, signal?: AbortSignal) {
    return this.run(id, async wire => {
      await wire.send('Input.dispatchMouseEvent', { type: 'mouseWheel', x: 150, y: 160, deltaX: 0, deltaY: direction });
      this.emit();
    }, signal);
  }
  async download(id: string, url: string, context: ToolContext) {
    const page = this.get(id);
    const destination = webAddress(new URL(url, page.url).href);
    return this.run(id, async wire => {
      const tree = await wire.send('Page.getFrameTree');
      const frameId = string(obj(obj(tree.frameTree).frame).id, '浏览器主框架');
      const response = obj((await wire.send('Network.loadNetworkResource', {
        frameId, url: destination, options: { disableCache: false, includeCredentials: true },
      })).resource);
      const stream = str(response.stream);
      if (!response.success || !stream) {
        throw new Error('浏览器下载失败 ' + String(response.httpStatusCode ?? response.netErrorName ?? ''));
      }
      const chunks: Buffer[] = [];
      let size = 0;
      try {
        for (;;) {
          context.signal.throwIfAborted();
          const chunk = await wire.send('IO.read', { handle: stream, size: 256 * 1024 });
          if (typeof chunk.data === 'string') {
            const bytes = Buffer.from(chunk.data, chunk.base64Encoded ? 'base64' : 'utf8');
            size += bytes.length;
            if (size > 100 * 1024 * 1024) throw new Error('单个下载超过 100 MiB');
            chunks.push(bytes);
          }
          if (chunk.eof) break;
        }
      } finally { await wire.send('IO.close', { handle: stream }).catch(() => undefined) }
      const headers = Object.fromEntries(Object.entries(obj(response.headers)).map(([key, value]) => [key.toLowerCase(), value]));
      const encoded = str(headers['content-disposition'])?.match(/filename\*\s*=\s*UTF-8''([^;]+)/i)?.[1]
        ?? basename(new URL(destination).pathname);
      let name = str(headers['content-disposition'])?.match(/filename\s*=\s*"([^"]+)"/i)?.[1] || encoded || 'download';
      try { name = decodeURIComponent(name) } catch { /* Preserve a literal legacy filename. */ }
      const mime = str(headers['content-type'])?.split(';')[0];
      return this.resources.create(name, Buffer.concat(chunks), this.toolKit.scope(context), mime);
    }, context.signal);
  }
  closePage(id: string): void {
    const { driver } = this.get(id);
    if (driver.kind !== 'embedded') throw new Error('外部 Chrome 标签页由外部浏览器工具管理');
    try { driver.page.close(); }
    finally { if (this.pages.delete(id)) this.emit(); }
  }
  async close(): Promise<void> {
    this.lifetime.abort(new Error('浏览器 Growth 正在退出'));
    const pending = this.pending?.result;
    this.disconnectExternal(chromeId, true);
    this.bridge.close();
    for (const { driver } of this.pages.values()) if (driver.kind === 'embedded') driver.page.close();
    this.pages.clear();
    await pending?.catch(() => {});
  }

  private install(): void {
    const text = { type: 'string' };
    const number = { type: 'integer' };
    const bool = { type: 'boolean' };
    const connection = { connectionId: { ...text, enum: [chromeId] } };
    const active = () => this.wire?.connected === true;
    const extension = () => active() && this.bridge.has(this.extension);
    const internal = (context?: ToolAvailability) => this.embedded(context);
    const register = (value: Tool, enabled: NonNullable<Tool['enabled']>) => this.toolKit.register({ ...value, enabled,
      ...(value.name === 'external_browser_connect' && { probe: (_context, signal) => this.reachable(signal) }) });
    const output = (value: unknown, page?: Target) => ({
      ok: true, value, text: value === undefined ? '页面操作完成' : JSON.stringify(value),
      ...(page ? { views: [{ type: 'webpage' as const, resource: page.id, name: page.title || page.url }] } : {}),
    });
    const views = new Map<string, { id: string; turn: string; page: string; url: string }>();
    const observe = (page: Target, context: ToolContext) => {
      const id = randomUUID();
      views.delete(context.session.id);
      views.set(context.session.id, { id, turn: context.turnId, page: page.id, url: page.url });
      if (views.size > 128) evictOldest(views);
      return id;
    };
    const checked = (args: Obj, context: ToolContext, kind: Driver['kind']) => {
      const page = this.get(this.pageInScope(string(args.id, '页面 ID'), browserOwner(context)));
      if (page.driver.kind !== kind) throw new Error('页面与当前浏览器工具不匹配');
      if (page.driver.kind === 'external' && page.driver.wire !== this.connected(args.connectionId)) {
        throw new Error('页面与当前浏览器连接不匹配');
      }
      return page;
    };

    register(tool('internal_browser_list', '列出此会话的 Mokrew 内置标签页。', {}, [], (_args, context) => ({
      canRetry: true, execute: () => output(this.list(browserOwner(context)).filter(page => page.backend === 'embedded')),
    }), true), internal);
    register(tool('internal_browser_open', '在 Mokrew 的原生浏览器 Dock 打开页面。', { url: text }, [], (args, context) => {
      const url = webAddress(optionalString(args.url, '网址') ?? 'about:blank');
      const approval = Boolean(context.callId) && sessionPermissionMode(context.session) === 'approval';
      const id = approval ? 'tab-' + createHash('sha256').update(JSON.stringify([
        context.session.id, context.turnId, context.callIndex, context.callId, url,
      ])).digest('hex').slice(0, 32) : undefined;
      return this.toolKit.plan(context, false, () => {
        const page = this.open(url, context, id);
        return output(page, this.get(page.id));
      }, id === undefined ? undefined : tabGrant(id, url));
    }), internal);
    register(tool('internal_browser_close', '关闭当前会话的 Mokrew 内置标签页。', { id: text }, ['id'], (args, context) => {
      const page = checked(args, context, 'embedded');
      return this.toolKit.plan(context, false, () => { this.closePage(page.id); return output(undefined); }, tabGrant(page.id, page.url));
    }), internal);

    register(tool('external_browser_connect', '自动探测并连接外部 Chrome，等待用户在 Chrome 中确认。', {}, [], (_args, context) =>
      this.toolKit.plan(context, true, async () => {
        if (!this.address && !this.window.chromeEndpoint()) throw new Error('运行端没有可连接的外部浏览器');
        await this.connectExternal(chromeId, undefined, false, context.signal);
        return output({ connectionId: chromeId, status: 'connected' });
      }), true), () => !active() && !this.pending && Boolean(this.address || this.window.chromeEndpoint()));
    register(tool('external_browser_list', '列出在线的外部浏览器连接及当前会话的窗口、标签页和分组。', {}, [], (_args, context) =>
      this.toolKit.plan(context, true, async () => output(await this.externalList(browserOwner(context), context.signal))), true), active);
    register(tool('external_browser_share', '在 Chrome 中请用户共享已有窗口、标签组或标签页。', {
      ...connection, scope: { ...text, enum: ['window', 'group', 'tab'] },
    }, ['connectionId', 'scope'], (args, context) => this.toolKit.plan(context, true, async () => {
      const kind = args.scope;
      if (kind !== 'window' && kind !== 'group' && kind !== 'tab') throw new Error('共享范围无效');
      return output(await this.browserShare(this.connected(args.connectionId), kind, context));
    }), true), extension);

    const manage = (name: string, description: string, fields: Obj, required: string[], enabled: () => boolean,
      execute: (wire: Wire, args: Obj, owner: Owner, signal: AbortSignal) => Promise<unknown>) => {
      register(tool(name, description, { ...connection, ...fields }, ['connectionId', ...required], (args, context) => {
        const wire = this.connected(args.connectionId);
        return this.toolKit.plan(context, false, async () => {
          if (!enabled() || wire !== this.connected(args.connectionId)) throw new Error('外部浏览器能力或连接已改变');
          return output(await execute(wire, args, browserOwner(context), bounded(context.signal)));
        });
      }), enabled);
    };
    manage('external_browser_window', '新建、激活或关闭一个获授权的真实 Chrome 窗口。新建窗口归当前会话。', {
      action: { ...text, enum: ['create', 'focus', 'close'] }, windowId: text, url: text,
    }, ['action'], active, (wire, args, owner, signal) => this.windowAction(wire, args, owner, signal));
    manage('external_browser_tab', '在授权的 Chrome 窗口打开、移动、激活或关闭标签页。', {
      action: { ...text, enum: ['open', 'move', 'focus', 'close'] }, id: text, windowId: text, url: text, index: number,
    }, ['action'], extension, (wire, args, owner, signal) => this.tabAction(wire, args, owner, signal));
    manage('external_browser_group', '创建或调整真实 Chrome 标签组，支持添加标签页和解组。', {
      action: { ...text, enum: ['create', 'update', 'add', 'move', 'ungroup'] }, windowId: text, groupId: number,
      tabs: { type: 'array', items: text }, title: text, collapsed: bool, index: number,
      color: { ...text, enum: ['grey', 'blue', 'red', 'yellow', 'green', 'pink', 'purple', 'cyan', 'orange'] },
    }, ['action', 'windowId'], extension, (wire, args, owner, signal) => this.groupAction(wire, args, owner, signal));

    for (const kind of ['internal', 'external'] as const) {
      const prefix = kind + '_browser_';
      const isExternal = kind === 'external';
      const driver = isExternal ? 'external' : 'embedded';
      const enabled = isExternal ? active : internal;
      const fields = { id: text, ...(isExternal ? connection : {}) };
      const required = isExternal ? ['connectionId', 'id'] : ['id'];
      register(tool(prefix + 'read', '读取此浏览器标签页的标题、网址和正文。', fields, required, (args, context) => {
        const page = checked(args, context, driver);
        return this.toolKit.plan(context, true, async () => {
          const value = { ...await this.read(page.id, context.signal, true), viewId: observe(page, context) };
          return { ...output(value, page), summary: { viewId: value.viewId } };
        });
      }, true), enabled);
      register(tool(prefix + 'screenshot', '截取此浏览器标签页的当前画面并保存为资源。', fields, required, (args, context) => {
        const page = checked(args, context, driver);
        return this.toolKit.plan(context, true, async () => {
          const image = await this.screenshot(page.id, context.signal);
          const asset = this.resources.create('浏览器.png', Buffer.from(image.base64, 'base64'), this.toolKit.scope(context));
          return { ...output({ page: page.id, viewId: observe(page, context) }, page),
            text: '截图资源 ' + asset.id, resources: [asset.id] };
        });
      }, true), enabled);
      register(tool(prefix + 'act', '在此浏览器标签页导航、点击、输入、滚动或刷新。坐标点击使用当前轮读取或截图的 viewId。', {
        ...fields, action: { ...text, enum: ['navigate', 'click', 'type', 'scroll', 'reload'] },
        url: text, selector: text, x: { type: 'number' }, y: { type: 'number' }, delta: { type: 'number' }, text, viewId: text,
      }, [...required, 'action'], (args, context) => {
        const page = checked(args, context, driver);
        return this.toolKit.plan(context, false, async () => {
          if (args.action === 'click' && !args.selector) {
            const view = views.get(context.session.id);
            if (!view || view.id !== args.viewId || view.turn !== context.turnId || view.page !== page.id || view.url !== this.get(page.id).url) {
              throw new Error('请先观察当前页面，再用返回的 viewId 和坐标点击');
            }
          }
          views.delete(context.session.id);
          const signal = context.signal;
          if (args.action === 'navigate') return output(await this.navigate(page.id, string(args.url, '网址'), signal), page);
          if (args.action === 'click') await this.click(page.id, args, signal);
          else if (args.action === 'type') await this.type(page.id, string(args.text, '文本'), signal);
          else if (args.action === 'scroll') await this.scroll(page.id, Number(args.delta) || 0, signal);
          else if (args.action === 'reload') await this.reload(page.id, signal);
          else throw new Error('未知浏览器操作');
          return output(undefined, page);
        }, tabGrant(page.id, page.title || page.url));
      }), enabled);
    }
  }
}

const scope = (owner: Browser, args: Obj, signal: AbortSignal) => args.session === undefined && args.homeWorkspace === undefined
  ? undefined : browserOwner(owner.context(args, signal));
const pageId = (owner: Browser, args: Obj, signal: AbortSignal) =>
  owner.exposedPage(string(args.id, '页面 ID'), owner.context(args, signal));

export const browserOperations = {
  'browser.list': (owner, args, signal) => owner.list(scope(owner, args, signal)),
  'browser.open': (owner, args, signal) => owner.open(optionalString(args.url, '网址') ?? 'about:blank', owner.context(args, signal)),
  'browser.external.connect': (owner, args, signal) => owner.connectExternal(string(args.browser, '浏览器'),
    optionalString(args.address, '调试地址'), args.reconnect === true, signal),
  'browser.external.disconnect': (owner, args) => owner.disconnectExternal(string(args.browser, '浏览器')),
  'browser.extension.install': owner => owner.installExtension(),
  'browser.extension.join': (owner, args) => owner.joinExtension(string(args.extension, 'Chrome 扩展 ID')),
  'browser.extension.next': (owner, args, signal) => owner.nextExtension(string(args.id, '扩展连接 ID'), signal),
  'browser.extension.reply': (owner, args) => owner.replyExtension(string(args.id, '扩展连接 ID'), args.message),
  'browser.extension.leave': (owner, args) => owner.leaveExtension(string(args.id, '扩展连接 ID')),
  'browser.focus': (owner, args, signal) => owner.focus(pageId(owner, args, signal), signal),
  'browser.reload': (owner, args, signal) => owner.reload(pageId(owner, args, signal), signal),
  'browser.history': (owner, args, signal) => owner.history(pageId(owner, args, signal), args.direction === 'back' ? -1 : 1, signal),
  'browser.navigate': (owner, args, signal) => owner.navigate(pageId(owner, args, signal), string(args.url, '网址'), signal),
  'browser.read': (owner, args, signal) => owner.read(pageId(owner, args, signal), signal),
  'browser.screenshot': (owner, args, signal) => owner.screenshot(pageId(owner, args, signal), signal),
  'browser.click': (owner, args, signal) => owner.click(pageId(owner, args, signal), args, signal),
  'browser.type': (owner, args, signal) => owner.type(pageId(owner, args, signal), string(args.text, '输入内容'), signal),
  'browser.upload': (owner, args, signal) => owner.upload(pageId(owner, args, signal), string(args.selector, '上传控件'),
    owner.toolKit.path(owner.context(args, signal), args.path), signal),
  'browser.download': (owner, args, signal) => owner.download(pageId(owner, args, signal), string(args.url, '下载地址'), owner.context(args, signal)),
  'browser.scroll': (owner, args, signal) => owner.scroll(pageId(owner, args, signal), Number(args.delta) || 0, signal),
  'browser.close': (owner, args, signal) => owner.closePage(pageId(owner, args, signal)),
} satisfies Operations<Browser>;
