import type { ChildProcess } from 'node:child_process';
import { createHash, randomUUID } from 'node:crypto';
import { once } from 'node:events';
import { basename, join } from 'node:path';
import type { EmbeddedPage, FileEnvironment, NetworkEnvironment, WindowEnvironment } from '@mokrew/contracts/environment';
import type { Operations } from '@mokrew/contracts/operations';
import { obj, str, array } from '@mokrew/contracts/json-values';
import type { Obj } from '@mokrew/contracts/json-values';
import type { Resources } from '@mokrew/growth.resources/resources';
import type { Environment } from '@mokrew/growth.environment/environment';
import { optionalString, string } from '@mokrew/contracts/schema';
import { sessionPermissionMode } from '@mokrew/contracts/schema';
import type { ApprovalTarget } from '@mokrew/contracts/schema';
import type { ToolKit } from '@mokrew/growth.tools/toolkit';
import { sessionOwner, tool } from '@mokrew/contracts/tool';
import type { ToolContext } from '@mokrew/contracts/tool';

import { abortable, loopback, Wire } from './devtools.js';
import type { PageCommands } from './devtools.js';

type Owner = { sessionId?: string; homeWorkspaceId?: string };
type Driver =
  | { kind: 'embedded'; page: EmbeddedPage }
  | { kind: 'external'; browser: string; wire: Wire; targetId: string; cdpSession: string }
  | { kind: 'managed' | 'debug'; socket: string; root: string };
type Target = Owner & { id: string; title: string; url: string; driver: Driver; windowId?: number };
type DebugTarget = Target & { driver: Extract<Driver, { socket: string }> };
type ExternalTab = { id: string; title: string; url: string };
type TabChoice = { owner: Owner; browser: string; wire: Wire; targets: Set<string>; timer: ReturnType<typeof setTimeout> };
interface ExternalConnection {
  id: string;
  name: string;
  settingsUrl: string;
  minimumVersion: number;
  endpoint(): string | undefined;
  wire?: Wire;
  address?: string;
  pending?: { controller: AbortController; result: Promise<void> };
}
const wait = (ms: number) => new Promise(resolve => setTimeout(resolve, ms));
const sameOwner = (a: Owner, b: Owner) => a.sessionId === b.sessionId && a.homeWorkspaceId === b.homeWorkspaceId;
const browserOwner = (context: ToolContext): Owner => ({ sessionId: sessionOwner(context), homeWorkspaceId: context.homeWorkspaceId });

function externalTab(value: unknown): ExternalTab | undefined {
  const target = obj(value);
  if (target.type !== 'page' || target.subtype === 'prerender' || typeof target.targetId !== 'string' || typeof target.url !== 'string') return;
  try {
    webAddress(target.url);
    return { id: target.targetId, title: str(target.title) ?? '', url: target.url };
  } catch { /* Only browsable pages can be picked. */ }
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
function requiresBrowserApproval(context: ToolContext): boolean {
  return Boolean(context.callId) && sessionPermissionMode(context.session) === 'approval';
}
function debuggerRoot(value: string): string {
  const url = new URL(value);
  if (!['http:', 'https:'].includes(url.protocol) || !loopback.has(url.hostname) || url.username || url.password) {
    throw new Error('请输入运行端本机的 Chrome 调试地址');
  }
  return url.origin;
}
async function metadata(network: NetworkEnvironment, root: string, path: string, method = 'GET', signal?: AbortSignal): Promise<unknown> {
  const timeout = AbortSignal.timeout(4500);
  const result = await network.request(new URL(path, root), { method, redirect: 'error', signal: signal ? AbortSignal.any([signal, timeout]) : timeout });
  if (!result.ok) throw new Error('Chrome 调试入口 HTTP ' + result.status);
  return result.json();
}

export class Browser {
  private pages = new Map<string, Target>();
  private child?: ChildProcess;
  private launchTask?: Promise<string>;
  private readonly external = new Map<string, ExternalConnection>([
    ['chrome', { id: 'chrome', name: 'Chrome', settingsUrl: 'chrome://inspect/#remote-debugging', minimumVersion: 144,
      endpoint: () => this.window.chromeEndpoint() }],
  ]);
  private readonly choices = new Map<string, TabChoice>();
  private root?: string;
  private closing = false;
  private readonly lifetime = new AbortController();
  readonly listeners = new Set<() => void>();
  constructor(readonly directory: string, readonly toolKit: Pick<ToolKit, 'path' | 'plan' | 'scope' | 'register'>,
    readonly resources: Pick<Resources, 'create'>,
    private readonly network: NetworkEnvironment, private readonly window: WindowEnvironment, private readonly files: FileEnvironment,
    private readonly environment: Pick<Environment, 'resolveProgram' | 'track'>,
    readonly context: (args: Record<string, unknown>, signal: AbortSignal) => ToolContext) { this.install() }
  subscribe(listener: () => void): () => void {
    this.listeners.add(listener);
    return () => this.listeners.delete(listener);
  }
  private emit(): void { for (const listener of this.listeners) listener() }
  private publicPage(target: Target) {
    const { driver } = target;
    return { id: target.id, title: target.title, url: target.url, backend: driver.kind === 'external' ? driver.browser : driver.kind,
      externalBrowser: driver.kind === 'external' ? driver.browser : driver.kind === 'debug' ? 'chrome' : undefined,
      managed: driver.kind === 'managed' || driver.kind === 'embedded', windowId: target.windowId,
      sessionId: target.sessionId, homeWorkspaceId: target.homeWorkspaceId };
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
  private targets(root: string, kind: 'managed' | 'debug'): Promise<DebugTarget[]> {
    return metadata(this.network, root, '/json/list').then(value => array(value).flatMap(row => {
      const data = obj(row);
      if (data.type !== 'page' || typeof data.webSocketDebuggerUrl !== 'string' || typeof data.id !== 'string') return [];
      return [{ id: data.id, title: String(data.title ?? ''), url: String(data.url ?? ''),
        driver: { socket: data.webSocketDebuggerUrl, root, kind } }];
    }));
  }
  async discover(url: string): Promise<ReturnType<Browser['list']>> {
    const root = debuggerRoot(url);
    const pages = await this.targets(root, 'debug');
    await Promise.all(pages.map(page => this.identifyWindow(page)));
    return pages.map(page => this.publicPage(page));
  }
  async attach(url: string, targetId: string, owner?: Owner): Promise<ReturnType<Browser['publicPage']>> {
    const root = debuggerRoot(url);
    const page = (await this.targets(root, 'debug')).find(item => item.id === targetId);
    if (!page) throw new Error('所选的 Chrome 标签页已经关闭');
    await this.identifyWindow(page);
    return this.rememberDebug({ ...page, ...owner });
  }
  private async identifyWindow(page: DebugTarget): Promise<void> {
    const signal = AbortSignal.timeout(1200);
    let wire: Wire | undefined;
    try {
      wire = await Wire.connect(this.window, page.driver.socket, signal);
      const { windowId } = await wire.send('Browser.getWindowForTarget', { targetId: page.id }, undefined, signal);
      if (typeof windowId === 'number') page.windowId = windowId;
    } catch { /* Some debugging targets have no native window. */ }
    finally { wire?.close() }
  }
  private rememberDebug(page: DebugTarget, id: string = randomUUID()) {
    const existing = [...this.pages.values()].find(({ driver }) => 'socket' in driver
      && driver.root === page.driver.root && driver.socket === page.driver.socket);
    if (!existing) return this.remember({ ...page, id });
    if (existing.sessionId || existing.homeWorkspaceId) this.pageInScope(existing.id, page);
    else if (page.sessionId || page.homeWorkspaceId) {
      existing.sessionId = page.sessionId;
      existing.homeWorkspaceId = page.homeWorkspaceId;
      this.emit();
    }
    return this.publicPage(existing);
  }
  private remember(page: Target) {
    this.pages.set(page.id, page);
    this.emit();
    return this.publicPage(page);
  }
  private location(page: Target, title: string, url: string): void {
    if (page.title === title && page.url === url) return;
    page.title = title;
    page.url = url;
    this.emit();
  }

  private connection(id: string): ExternalConnection {
    const connection = this.external.get(id);
    if (!connection) throw new Error('该外部浏览器尚未接入');
    return connection;
  }
  externalBrowsers() {
    return [...this.external.values()].map(({ id, name, settingsUrl, minimumVersion, wire, pending, address }) => ({
      id, name, settingsUrl, minimumVersion, address,
      status: wire?.connected ? 'connected' as const : pending ? 'connecting' as const : 'disconnected' as const,
    }));
  }

  async connectExternal(id: string, address: string | undefined, reconnect: boolean, signal: AbortSignal): Promise<void> {
    signal.throwIfAborted();
    this.lifetime.signal.throwIfAborted();
    const connection = this.connection(id);
    const root = address ? debuggerRoot(address) : reconnect ? connection.address : undefined;
    if (reconnect) this.disconnectExternal(id);
    if (connection.wire?.connected) return;
    if (connection.pending) return abortable(connection.pending.result, signal);

    const controller = new AbortController();
    const abort = AbortSignal.any([controller.signal, signal, this.lifetime.signal, AbortSignal.timeout(65_000)]);
    const result = this.authorizeExternal(connection, root, abort).finally(() => {
      if (connection.pending?.controller === controller) {
        connection.pending = undefined;
        this.emit();
      }
    });
    connection.pending = { controller, result };
    this.emit();
    await result;
  }
  private async authorizeExternal(connection: ExternalConnection, root: string | undefined, signal: AbortSignal): Promise<void> {
    let wire: Wire | undefined;
    let endpoint: string | undefined;
    try {
      endpoint = root
        ? str(obj(await metadata(this.network, root, '/json/version', 'GET', signal)).webSocketDebuggerUrl)
        : connection.endpoint();
      if (!endpoint) throw new Error(root ? '调试地址没有返回浏览器连接' : '请在运行端的 ' + connection.name + ' 中启用远程调试');
      wire = await Wire.connect(this.window, endpoint, signal);
      await wire.send('Target.setDiscoverTargets', { discover: true }, undefined, signal);
      signal.throwIfAborted();
    } catch (error) {
      wire?.close();
      if (signal.aborted) {
        if (signal.reason instanceof Error && signal.reason.name === 'TimeoutError') throw new Error('等待 ' + connection.name + ' 授权超时');
        throw signal.reason;
      }
      if (!root && !endpoint) throw error;
      throw new Error(root ? '无法连接调试地址，请检查运行端的地址和端口'
        : connection.name + ' 未授权连接或已关闭。请确认浏览器的允许连接提示后重试', { cause: error });
    }
    const active = wire;
    connection.wire = active;
    connection.address = root;
    active.onClose = () => {
      if (connection.wire !== active) return;
      connection.wire = undefined;
      this.clearExternalTabs(active);
      this.emit();
    };
    active.onEvent = (method, params) => {
      if (method === 'Target.targetInfoChanged') {
        const target = externalTab(params.targetInfo);
        const targetId = obj(params.targetInfo).targetId;
        for (const page of this.pages.values()) {
          if (page.driver.kind !== 'external' || page.driver.wire !== active || page.driver.targetId !== targetId) continue;
          if (!target) void this.closePage(page.id).catch(() => undefined);
          else this.location(page, target.title, target.url);
        }
      } else if (method === 'Target.targetDestroyed' || method === 'Target.detachedFromTarget') {
        for (const [id, { driver }] of this.pages) {
          if (driver.kind === 'external' && driver.wire === active
            && (driver.targetId === params.targetId || driver.cdpSession === params.sessionId)) {
            this.pages.delete(id);
            this.emit();
          }
        }
      }
    };
  }

  disconnectExternal(id: string): void {
    const connection = this.connection(id);
    const { pending, wire } = connection;
    if (!pending && !wire) return;
    connection.pending = undefined;
    connection.wire = undefined;
    pending?.controller.abort(new Error('已取消连接 ' + connection.name));
    if (wire) {
      this.clearExternalTabs(wire);
      wire.close();
    }
    this.emit();
  }
  private clearExternalTabs(wire: Wire): void {
    for (const [ticket, choice] of this.choices) if (choice.wire === wire) this.cancelChoice(ticket);
    for (const [id, { driver }] of this.pages) if (driver.kind === 'external' && driver.wire === wire) this.pages.delete(id);
  }

  async externalTabs(id: string, owner: Owner, signal: AbortSignal) {
    const connection = this.connection(id);
    const wire = connection.wire;
    if (!wire?.connected) throw new Error('请先在管理中心连接 ' + connection.name);
    const abort = AbortSignal.any([signal, this.lifetime.signal, AbortSignal.timeout(12_000)]);
    const { targetInfos } = await wire.send('Target.getTargets', {}, undefined, abort);
    abort.throwIfAborted();
    if (connection.wire !== wire) throw new Error('外部浏览器连接已断开');
    const attached = new Set([...this.pages.values()].flatMap(({ driver }) =>
      driver.kind === 'external' && driver.wire === wire ? [driver.targetId] : []));
    const targets = array(targetInfos).map(externalTab).filter((tab): tab is ExternalTab => tab !== undefined && !attached.has(tab.id));
    if (!targets.length) return { targets };
    const ticket = randomUUID();
    const timer = setTimeout(() => this.cancelChoice(ticket), 90_000);
    timer.unref();
    this.choices.set(ticket, { owner, browser: id, wire, timer, targets: new Set(targets.map(tab => tab.id)) });
    return { ticket, targets };
  }
  cancelChoice(ticket: string, owner?: Owner): void {
    const choice = this.choices.get(ticket);
    if (!choice || (owner && !sameOwner(choice.owner, owner))) return;
    clearTimeout(choice.timer);
    this.choices.delete(ticket);
  }
  async attachExternal(ticket: string, targetId: string, owner: Owner, signal: AbortSignal) {
    const choice = this.choices.get(ticket);
    if (!choice || !sameOwner(choice.owner, owner) || !choice.targets.has(targetId)) throw new Error('请重新选择要关联的外部标签页');
    const { wire, browser } = choice;
    const connection = this.connection(browser);
    try {
      const abort = AbortSignal.any([signal, this.lifetime.signal, AbortSignal.timeout(12_000)]);
      const { targetInfo } = await wire.send('Target.getTargetInfo', { targetId }, undefined, abort);
      const tab = externalTab(targetInfo);
      if (!tab) throw new Error('所选的外部标签页不可用');
      const existing = () => [...this.pages.values()].find(({ driver }) =>
        driver.kind === 'external' && driver.wire === wire && driver.targetId === targetId);
      const attached = existing();
      if (attached) { this.pageInScope(attached.id, owner); return this.publicPage(attached) }
      abort.throwIfAborted();
      if (connection.wire !== wire || !this.choices.has(ticket)) throw new Error('外部标签页选择已取消');
      const { sessionId } = await wire.send('Target.attachToTarget', { targetId, flatten: true });
      const cdpSession = string(sessionId, '浏览器连接编号');
      const duplicate = existing();
      if (abort.aborted || duplicate || connection.wire !== wire || !this.choices.has(ticket)) {
        await wire.send('Target.detachFromTarget', { sessionId: cdpSession }).catch(() => undefined);
        abort.throwIfAborted();
        if (!duplicate) throw new Error('外部标签页选择已取消');
        this.pageInScope(duplicate.id, owner);
        return this.publicPage(duplicate);
      }
      return this.remember({ ...tab, ...owner, id: randomUUID(), driver: { kind: 'external', browser, wire, targetId, cdpSession } });
    } finally { this.cancelChoice(ticket) }
  }
  private async launch(): Promise<string> {
    if (this.closing) throw new Error('浏览器 Growth 正在退出');
    if (this.root) return this.root;
    return this.launchTask ??= this.start().finally(() => { this.launchTask = undefined });
  }
  private async start(): Promise<string> {
    const program = await this.environment.resolveProgram('chrome', this.lifetime.signal);
    this.lifetime.signal.throwIfAborted();
    const profile = this.directory;
    this.files.mkdirSync(profile, { recursive: true, mode: 0o700 });
    const marker = join(profile, 'DevToolsActivePort');
    this.files.rmSync(marker, { force: true });
    const args = [
      '--remote-debugging-port=0', '--remote-debugging-address=127.0.0.1', '--user-data-dir=' + profile, '--no-first-run',
    ];
    if (process.env.MOKREW_BROWSER_HEADLESS === '1') args.push('--headless=new');
    args.push('about:blank');
    const child = this.window.startChrome(program.path, args);
    if (child.pid) child.once('close', this.environment.track('chrome', program));
    let failure: Error | undefined;
    child.once('error', error => { failure = error });
    this.child = child;
    child.once('exit', () => {
      if (this.child !== child) return;
      this.root = undefined;
      this.child = undefined;
      this.pages = new Map([...this.pages].filter(([, page]) => page.driver.kind !== 'managed'));
      this.emit();
    });
    for (let i = 0; i < 100; i += 1) {
      if (this.closing) throw new Error('浏览器 Growth 正在退出');
      if (failure) throw failure;
      if (child.exitCode !== null) throw new Error('Chrome 启动失败');
      if (this.files.existsSync(marker)) {
        const port = this.files.readFileSync(marker, 'utf8').split(/\r?\n/)[0];
        if (port && /^\d+$/.test(port)) return this.root = 'http://127.0.0.1:' + port;
      }
      await wait(65);
    }
    child.kill();
    throw new Error('等待 Chrome 调试端点超时');
  }
  async recover(): Promise<void> {
    const marker = join(this.directory, 'DevToolsActivePort');
    if (!this.files.existsSync(marker)) return;
    const [port, path] = this.files.readFileSync(marker, 'utf8').split(/\r?\n/u);
    if (!port || !/^[1-9]\d{0,4}$/u.test(port) || Number(port) > 65535
      || !path || !/^\/devtools\/browser\/[\da-f-]{36}$/u.test(path)) return;
    const signal = AbortSignal.timeout(900);
    let wire: Wire | undefined;
    const abort = () => wire?.close();
    try {
      const response = await this.network.request('http://127.0.0.1:' + port + '/json/version', { signal, redirect: 'error' });
      if (!response.ok) { await response.body?.cancel(); return }
      const advertised = str(obj(await response.json()).webSocketDebuggerUrl);
      if (advertised !== 'ws://127.0.0.1:' + port + path) return;
      wire = await Wire.connect(this.window, advertised, signal);
      signal.addEventListener('abort', abort, { once: true });
      signal.throwIfAborted();
      await wire.send('Browser.close');
    } catch { /* A stale marker or a closed socket needs no browser action. */ }
    finally { signal.removeEventListener('abort', abort); wire?.close() }
  }
  async open(url = 'about:blank', owner?: Owner, id: string = randomUUID()): Promise<ReturnType<Browser['publicPage']>> {
    const destination = webAddress(url);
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
    if (page) return this.remember({ id, title: '', url: destination, driver: { kind: 'embedded', page }, ...owner });

    const root = await this.launch();
    const first = (await this.targets(root, 'managed')).find(page => page.url === 'about:blank'
      && ![...this.pages.values()].some(({ driver }) => 'socket' in driver && driver.socket === page.driver.socket));
    if (first) {
      const opened = this.rememberDebug({ ...first, ...owner }, id);
      if (destination !== 'about:blank') await this.navigate(opened.id, destination);
      return this.publicPage(this.get(opened.id));
    }
    const created = obj(await metadata(this.network, root, '/json/new?' + encodeURIComponent(destination), 'PUT'));
    if (typeof created.webSocketDebuggerUrl !== 'string') throw new Error('Chrome 未创建页面');
    return this.rememberDebug({
      id: String(created.id), title: String(created.title ?? ''), url: String(created.url ?? destination),
      driver: { kind: 'managed', socket: created.webSocketDebuggerUrl, root }, ...owner,
    }, id);
  }

  private async run<T>(id: string, action: (wire: PageCommands, page: Target) => Promise<T>, signal?: AbortSignal): Promise<T> {
    const page = this.get(id);
    const abort = AbortSignal.any([this.lifetime.signal, AbortSignal.timeout(12_000), ...(signal ? [signal] : [])]);
    abort.throwIfAborted();
    const { driver } = page;
    if (driver.kind === 'embedded') return action({ send: (method, params) => {
      abort.throwIfAborted();
      return abortable(driver.page.command(method, params ?? {}), abort);
    } }, page);
    if (driver.kind === 'external') return action({
      send: (method, params) => driver.wire.send(method, params, driver.cdpSession, abort),
    }, page);
    const connection = await Wire.connect(this.window, driver.socket, abort);
    try { return await action({ send: (method, params) => connection.send(method, params, undefined, abort) }, page) }
    finally { connection.close() }
  }
  async focus(id: string, signal: AbortSignal): Promise<void> {
    const { driver } = this.get(id);
    if (driver.kind === 'external') await driver.wire.send('Target.activateTarget', { targetId: driver.targetId }, undefined, signal);
    else await this.run(id, wire => wire.send('Page.bringToFront'), signal);
  }
  async reload(id: string, signal: AbortSignal): Promise<void> {
    await this.run(id, wire => wire.send('Page.reload'), signal);
  }
  async history(id: string, direction: number, signal: AbortSignal): Promise<void> {
    await this.run(id, async (wire, page) => {
      const { currentIndex, entries } = await wire.send('Page.getNavigationHistory');
      const entry = obj(array(entries)[Number(currentIndex) + direction]);
      if (typeof entry.id !== 'number') return;
      await wire.send('Page.navigateToHistoryEntry', { entryId: entry.id });
      if (page.driver.kind === 'managed' && typeof entry.url === 'string') this.location(page, str(entry.title) ?? '', entry.url);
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
        x = (box[0]! + box[4]!) / 2;
        y = (box[1]! + box[5]!) / 2;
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
  async closePage(id: string, keepTab = false): Promise<void> {
    const { driver } = this.get(id);
    if (driver.kind === 'external') {
      this.pages.delete(id);
      this.emit();
      try { await driver.wire.send('Target.detachFromTarget', { sessionId: driver.cdpSession }) }
      catch (error) { if (driver.wire.connected) throw error }
      return;
    }
    try {
      if (driver.kind === 'embedded') driver.page.close();
      else if (driver.kind !== 'debug' || !keepTab) await this.run(id, wire => wire.send('Page.close'));
    } finally {
      if (this.pages.delete(id)) this.emit();
    }
  }
  async close(): Promise<void> {
    this.closing = true;
    this.lifetime.abort(new Error('浏览器 Growth 正在退出'));
    const pending = [...this.external.values()].flatMap(connection => connection.pending ? [connection.pending.result] : []);
    for (const id of this.external.keys()) this.disconnectExternal(id);
    await this.launchTask?.catch(() => undefined);
    await Promise.allSettled(pending);
    const child = this.child;
    this.child = undefined;
    this.root = undefined;
    for (const { driver } of this.pages.values()) if (driver.kind === 'embedded') driver.page.close();
    this.pages.clear();
    for (const ticket of this.choices.keys()) this.cancelChoice(ticket);
    if (!child?.pid || child.exitCode !== null || child.signalCode !== null) return;
    const exited = once(child, 'exit').catch(() => undefined);
    child.kill();
    const timer = setTimeout(() => child.kill('SIGKILL'), 1250);
    timer.unref();
    try { await exited } finally { clearTimeout(timer) }
  }

  private install(): void {
    const text = { type: 'string' };
    const number = { type: 'number' };
    const checked = (args: Obj, context: ToolContext) => {
      const page = this.get(string(args.id, '页面 ID'));
      if (page.driver.kind === 'external' || page.sessionId || page.homeWorkspaceId) this.pageInScope(page.id, browserOwner(context));
      return page;
    };
    const views = new Map<string, { id: string; turnId: string; page: string; url: string }>();
    const observe = (page: Target, context: ToolContext) => {
      const id = randomUUID();
      views.delete(context.session.id);
      views.set(context.session.id, { id, turnId: context.turnId, page: page.id, url: page.url });
      if (views.size > 128) views.delete(views.keys().next().value!);
      return id;
    };
    this.toolKit.register(tool('browser_list', '列出当前会话可用的浏览器标签页和 ID，包括已关联的外部标签页。', {}, [], (_args, context) => ({
      canRetry: true,
      execute: () => {
        const value = this.list(browserOwner(context));
        return { ok: true, text: JSON.stringify(value), value };
      },
    }), true));
    this.toolKit.register(tool('browser_open', '在运行端打开浏览器页面，返回共同使用的页面 ID。', { url: text }, [], (args, context) => {
      const url = webAddress(optionalString(args.url, '网址') ?? 'about:blank');
      const approval = requiresBrowserApproval(context);
      const id = approval ? 'tab-' + createHash('sha256').update(JSON.stringify([
        context.session.id, context.turnId, context.callIndex, context.callId, url,
      ])).digest('hex').slice(0, 32) : undefined;
      return this.toolKit.plan(context, false, async () => {
        const value = await this.open(url, browserOwner(context), id);
        return { ok: true, text: JSON.stringify(value), value,
          views: [{ type: 'webpage', resource: value.id, name: value.title || value.url }] };
      }, id === undefined ? undefined : tabGrant(id, url));
    }));
    this.toolKit.register(tool('browser_read', '读取已连接页面的标题、网址和文字。', { id: text }, ['id'], (args, context) => {
      const page = checked(args, context);
      return { canRetry: true, execute: async () => {
        const value = { ...await this.read(page.id, context.signal, true), viewId: observe(page, context) };
        return { ok: true, text: JSON.stringify(value), value, summary: { viewId: value.viewId },
          views: [{ type: 'webpage', resource: page.id, name: page.title || page.url }] };
      } };
    }, true));
    this.toolKit.register(tool('browser_screenshot', '将同一浏览器页面截图保存为资源。', { id: text }, ['id'], (args, context) => {
      const page = checked(args, context);
      return { canRetry: true, execute: async () => {
        const image = await this.screenshot(page.id, context.signal);
        const asset = this.resources.create('浏览器.png', Buffer.from(image.base64, 'base64'), this.toolKit.scope(context));
        const value = { viewId: observe(page, context), page: page.id };
        return { ok: true, text: '截图资源 ' + asset.id, value, resources: [asset.id],
          views: [{ type: 'webpage', resource: page.id, name: page.title || page.url }] };
      } };
    }, true));
    const approval = (page: Target) => tabGrant(page.id, page.title || page.url);
    const mutable = (name: string, description: string, fields: Obj, required: string[],
      run: (id: string, args: Obj, context: ToolContext) => Promise<unknown>) => {
      this.toolKit.register(tool(name, description, { id: text, ...fields }, ['id', ...required], (args, context) => {
        const page = checked(args, context);
        return this.toolKit.plan(context, false, async () => {
          const value = await run(page.id, args, context);
          return { ok: true, text: value === undefined ? '页面操作完成' : JSON.stringify(value), value,
            views: [{ type: 'webpage', resource: page.id, name: page.title || page.url }] };
        }, approval(page));
      }));
    };
    mutable('browser_act', '在标签页执行一次导航、点击或文本输入。坐标点击使用当前轮次 browser_read 或 browser_screenshot 的 viewId。',
      { action: { type: 'string', enum: ['navigate', 'click', 'type'] }, url: text, selector: text, x: number, y: number,
        text, viewId: text }, ['action'], async (id, args, context) => {
      if (args.action === 'click' && !args.selector) {
        const view = views.get(context.session.id);
        if (!view || view.id !== args.viewId || view.turnId !== context.turnId || view.page !== id || view.url !== this.get(id).url) {
          throw new Error('请先观察当前页面，再用返回的 viewId 和坐标点击');
        }
      }
      views.delete(context.session.id);
      if (args.action === 'navigate') return this.navigate(id, string(args.url, '网址'), context.signal);
      if (args.action === 'click') return this.click(id, args, context.signal);
      if (args.action === 'type') return this.type(id, string(args.text, '文本'), context.signal);
      throw new Error('未知浏览器动作');
    });
    mutable('browser_close', '关闭当前会话创建的本机托管标签页。', {}, [], async (id, _args, context) => {
      const page = this.get(id);
      if (page.driver.kind === 'external' || !page.sessionId || page.sessionId !== sessionOwner(context)) {
        throw new Error('请选择本会话创建的托管标签页');
      }
      views.delete(context.session.id);
      await this.closePage(id);
    });
  }
}

const scope = (owner: Browser, args: Record<string, unknown>, signal: AbortSignal) => args.session === undefined && args.homeWorkspace === undefined
  ? undefined : browserOwner(owner.context(args, signal));
const pageId = (owner: Browser, args: Record<string, unknown>, signal: AbortSignal) =>
  owner.pageInScope(string(args.id, '页面 ID'), scope(owner, args, signal));
export const browserOperations = {
  'browser.list': (owner, args, signal) => owner.list(scope(owner, args, signal)),
  'browser.open': (owner, args, signal) => owner.open(optionalString(args.url, '网址'), scope(owner, args, signal)),
  'browser.discover': (owner, args) => owner.discover(string(args.url, '调试地址')),
  'browser.attach': (owner, args, signal) => owner.attach(string(args.url, '调试地址'), string(args.id, '标签页 ID'), scope(owner, args, signal)),
  'browser.external.connect': (owner, args, signal) => owner.connectExternal(string(args.browser, '浏览器'),
    optionalString(args.address, '调试地址'), args.reconnect === true, signal),
  'browser.external.disconnect': (owner, args) => owner.disconnectExternal(string(args.browser, '浏览器')),
  'browser.external.tabs': (owner, args, signal) => owner.externalTabs(string(args.browser, '浏览器'), scope(owner, args, signal) ?? {}, signal),
  'browser.external.attach': (owner, args, signal) => owner.attachExternal(string(args.ticket, '连接编号'), string(args.id, '标签页 ID'),
    scope(owner, args, signal) ?? {}, signal),
  'browser.external.cancel': (owner, args, signal) => owner.cancelChoice(string(args.ticket, '连接编号'), scope(owner, args, signal) ?? {}),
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
  'browser.close': (owner, args, signal) => owner.closePage(pageId(owner, args, signal), args.keepTab === true),
} satisfies Operations<Browser>;
