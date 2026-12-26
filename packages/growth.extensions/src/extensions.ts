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
import { rejectIfAborted } from '@mokrew/contracts/diagnostics';
import { decodeJson } from '@mokrew/contracts/json-values';
import { scopedEnvironment } from './scoped-environment.js';
import { join, relative } from 'node:path';
import { createInterface } from 'node:readline';
import { fileURLToPath } from 'node:url';
import { once } from 'node:events';
import type { ChildProcessWithoutNullStreams } from 'node:child_process';
import type { Declaration, Wiring } from '@mokrew/growth';
import { packageEvidence } from '@mokrew/growth/manifest';
import { localMaterial, publicPackage } from '@mokrew/growth/catalogue';
import type { ViewSurface } from '@mokrew/growth/sdk';
import type { GrowthPackage } from '@mokrew/growth/catalogue';
import { definition } from '@mokrew/growth/module';
import type { ExtensionContext } from '@mokrew/growth/module';
import type { FileEnvironment, NetworkEnvironment, ProcessEnvironment } from '@mokrew/contracts/environment';
import type { Environment } from '@mokrew/growth.environment/environment';
import { operationAt, type Operations } from '@mokrew/contracts/operations';
import { createHash } from 'node:crypto';
import { errorText, record, string, strings } from '@mokrew/contracts/schema';
import { tool } from '@mokrew/contracts/tool';
import type { ToolKit } from '@mokrew/growth.tools/toolkit';
import { activationTools } from './activation.js';
import { DevelopmentFolders } from './development.js';

type ExternalTool = { name: string; operation: string; description: string; parameters: Record<string, unknown>; readOnly: boolean };
type ExternalView = { surface?: ViewSurface; id: string; operation: string; label: string; module?: string; shortcut?: string; placement?: string; extensions?: string[] };
type External = { exports: { operation: string; capability: string }[]; pack: GrowthPackage; declaration: Declaration; directory: string; file: string; tools: ExternalTool[]; views: ExternalView[] };

function identifier(value: unknown, label: string): string {
  const name = string(value, label);
  if (!/^[a-z][a-z0-9_.-]{0,63}$/iu.test(name) || ['__proto__', 'prototype', 'constructor'].includes(name)) {
    throw new Error('标识无效 ' + name);
  }
  return name;
}
function evidence(files: FileEnvironment, directory: string): string {
  const hashFiles = (root: string): [string, string][] => files.readdirSync(root, { withFileTypes: true }).flatMap(entry => {
    const path = join(root, entry.name);
    if (entry.isDirectory()) return hashFiles(path);
    if (!entry.isFile()) throw new Error('扩展 Growth 包包含无法核验的路径 ' + path);
    return [[relative(directory, path).replaceAll('\\', '/'), createHash('sha256').update(files.readFileSync(path)).digest('hex')]];
  });
  return packageEvidence(hashFiles(directory));
}
function viewSurface(value: unknown): ViewSurface | undefined {
  switch (value) {
    case undefined:
    case 'panel': case 'sidebar': case 'bottom': case 'editor':
    case 'floating': case 'window': case 'message': return value;
    default: throw new Error('无效的 Growth 视图类型');
  }
}

function external(pack: GrowthPackage): External {
  const { declaration: declared, id, directory = '' } = pack;
  const raw = record(declared);
  const names = new Set(declared.provides.flatMap(contract => contract.operations));
  function operation(value: unknown) {
    const name = identifier(value, '公开操作');
    if (!names.has(name)) throw new Error(id + ' 引用了未声明的操作 ' + name);
    return name;
  }
  const tools = (isList(raw.toolDefinitions) ? raw.toolDefinitions : []).map(item => {
    const specification = record(item);
    const name = id.replace(/[.-]/g, '_') + '_' + identifier(specification.name, '工具名').replace(/[.-]/g, '_');
    if (name.length > 64) throw new Error('扩展工具名过长 ' + name);
    const parameters = record(specification.parameters ?? { type: 'object', properties: {} });
    return { name, operation: operation(specification.operation), description: string(specification.description, '工具说明'),
      readOnly: specification.readOnly === true, parameters };
  });
  const messageOperations = new Set<string>();
  const views = (isList(raw.viewDefinitions) ? raw.viewDefinitions : []).map(item => {
    const specification = record(item);
    const module = typeof specification.module === 'string' ? specification.module : undefined;
    if (specification.module !== undefined && !module) throw new Error('无效的 Growth 界面模块');
    if (module && (pack.isolation !== 'local' || !declared.children?.some(child => child.declaration.browser?.clientOnly &&
      child.expose?.some(trait => trait.id === 'mokrew.web.module' && trait.key === module)))) throw new Error('未开放此界面模块 ' + module);
    const extensions = strings(specification.extensions, '文件扩展名');
    if (extensions.some(ext => !/^\.[a-z0-9]+$/u.test(ext))) throw new Error('无效的文件扩展名');
    const surface = viewSurface(specification.surface);
    const target = operation(specification.operation);
    if (surface === 'message') {
      if (!module || !tools.some(tool => tool.operation === target) || messageOperations.has(target)
        || extensions.length || specification.placement !== undefined || specification.shortcut !== undefined) {
        throw new Error('会话视图需要唯一的工具操作和界面模块，不能设置额外入口');
      }
      messageOperations.add(target);
    }
    return { id: identifier(specification.id, '视图 ID'), operation: target, label: string(specification.label, '视图名'),
      ...optionalField('surface', surface),
      ...(module !== undefined && { module }), extensions, ...(typeof specification.shortcut === 'string' ? { shortcut: specification.shortcut } : {}),
      ...(typeof specification.placement === 'string' ? { placement: specification.placement } : {}) };
  });
  if (new Set(views.map(view => view.id)).size !== views.length) throw new Error('重复的 Growth 视图 ID');
  if ((declared.isolation === 'process' || raw.toolDefinitions) && JSON.stringify(declared.tools ?? []) !== JSON.stringify(tools.map(tool => tool.name))
    || (declared.isolation === 'process' || raw.viewDefinitions) && JSON.stringify(declared.views ?? []) !== JSON.stringify(views.map(view => view.id))) {
    throw new Error('扩展 Growth 的工具或视图与声明不符 ' + id);
  }
  const actions = strings(raw.actions, 'Growth 动作').map(operation);
  const exports = strings(raw.peerExports, '对等开放操作').map(operation).map(name => {
    if (!tools.some(tool => tool.operation === name && tool.readOnly)) throw new Error('仅可开放声明为只读的工具 ' + name);
    const key = JSON.stringify([id, pack.evidence, name]);
    return { operation: name, capability: 'growth.' + createHash('sha256').update(key).digest('hex') };
  });
  return { pack, directory, file: join(directory, declared.entry), tools, views, exports, declaration: { ...declared, actions } };
}

const worker = fileURLToPath(new URL('./extension-worker.js', import.meta.url));
const packageFile = fileURLToPath(new URL('../package.json', import.meta.url));
class ExtensionProcess {
  private child: ChildProcessWithoutNullStreams | undefined;
  private connected: Promise<void> | undefined;
  private readonly pending = new Map<number, { resolve(value: unknown): void; reject(error: Error): void }>();
  private sequence = 0;
  private readonly lifetime = new AbortController();
  constructor(readonly entry: External, readonly dependencies: Map<string, object>, readonly files: FileEnvironment,
    readonly processes: ProcessEnvironment, readonly environment: Pick<Environment, 'resolveProgram' | 'track'>, readonly version: string) {}
  connection(): Promise<void> {
    try { this.lifetime.signal.throwIfAborted() } catch (error) { return Promise.reject(error) }
    if (this.connected) return this.connected;
    const opening = this.start().catch((error: unknown) => {
      if (this.connected === opening) this.connected = undefined;
      throw error;
    });
    return this.connected = opening;
  }
  private async start(): Promise<void> {
    const { entry } = this;
    const program = await this.environment.resolveProgram('extensionNode', this.lifetime.signal);
    this.lifetime.signal.throwIfAborted();
    if (evidence(this.files, entry.directory) !== entry.declaration.evidence) {
      throw new Error('Growth 装配材料已改变 ' + entry.declaration.id);
    }
    const env: Record<string, string | undefined> = { PATH: process.env.PATH ?? process.env.Path, SystemRoot: process.env.SystemRoot };
    const child = this.child = this.processes.spawn(program.path, ['--permission', '--allow-fs-read=' + worker, '--allow-fs-read=' + packageFile,
      '--allow-fs-read=' + entry.directory, worker, entry.file, join(entry.directory, 'growth.json'),
      JSON.stringify([...this.dependencies.keys()]), this.version], { cwd: entry.directory, env, stdio: 'pipe' });
    const ready = Promise.withResolvers<void>();
    const expected = new Set(entry.declaration.provides.flatMap(contract => contract.operations));
    let untrack: (() => void) | undefined;
    const fail = (error: Error) => {
      ready.reject(error);
      untrack?.();
      if (this.child !== child) return;
      this.child = undefined; this.connected = undefined;
      for (const callback of this.pending.values()) callback.reject(error);
      this.pending.clear();
    };
    child.once('error', fail);
    child.stdin.on('error', fail);
    child.once('exit', () => fail(new Error('Growth 进程已退出 ' + entry.declaration.id)));
    child.stderr.resume();
    const lines = createInterface({ input: child.stdout, crlfDelay: Infinity });
    lines.on('line', line => {
      try {
        const event = decodeJson(line, record);
        if (event.type === 'ready') {
          if (!strings(event.operations, '已激活操作').every(name => expected.delete(name)) || expected.size) {
            fail(new Error('Growth 提供的实际操作与声明不符'));
            child.kill();
          } else {
            untrack ??= this.environment.track('extensionNode', program);
            ready.resolve();
          }
        } else if (event.type === 'startup-error') {
          fail(new Error(String(event.error)));
          child.kill();
        } else if (event.type === 'needed-trait') void this.callNeededTrait(child, event);
        else {
          const callback = this.pending.get(Number(event.id));
          if (!callback) return;
          this.pending.delete(Number(event.id));
          if (event.error) callback.reject(new Error(String(event.error))); else callback.resolve(event.value);
        }
      } catch { fail(new Error('Growth 响应无效')); child.kill() }
    });
    const timer = setTimeout(() => { fail(new Error('Growth 启动超时')); child.kill() }, 5000);
    timer.unref();
    try { await ready.promise } finally { clearTimeout(timer) }
  }
  private async callNeededTrait(child: ChildProcessWithoutNullStreams, request: Record<string, unknown>): Promise<void> {
    try {
      const endpoints = this.dependencies.get(String(request.trait));
      const operation = String(request.operation);
      const call = endpoints && operationAt(endpoints, operation);
      if (!call) throw new Error('Growth 未取得此能力');
      const value = await call(request.value);
      if (child.stdin.writable) child.stdin.write(JSON.stringify({ id: request.id, value }) + '\n');
    } catch (error) {
      if (child.stdin.writable) child.stdin.write(JSON.stringify({ id: request.id, error: errorText(error) }) + '\n');
    }
  }
  async invoke(operation: string, value: unknown, signal?: AbortSignal): Promise<unknown> {
    await this.connection();
    const cancellation = signal ? AbortSignal.any([signal, AbortSignal.timeout(30_000)]) : AbortSignal.timeout(30_000);
    cancellation.throwIfAborted();
    return this.send(operation, value, cancellation);
  }
  private async send(operation: string, value: unknown, signal: AbortSignal): Promise<unknown> {
    const child = this.child;
    if (!child) throw new Error('Growth 进程不可用');
    const id = ++this.sequence;
    const result = Promise.withResolvers<unknown>();
    this.pending.set(id, result);
    const abort = () => { child.kill(); rejectIfAborted(signal, result.reject) };
    signal.addEventListener('abort', abort, { once: true });
    try {
      child.stdin.write(JSON.stringify({ id, operation, value }) + '\n');
      return await result.promise;
    } finally { signal.removeEventListener('abort', abort); this.pending.delete(id) }
  }
  async close(): Promise<void> {
    this.lifetime.abort(new Error('Growth 正在退出'));
    const child = this.child;
    if (!child) return;
    const exit = once(child, 'exit').then(() => undefined, () => undefined);
    try { if (this.connected) await this.send('$release', {}, AbortSignal.timeout(1500)) } catch { /* Child exit handles remaining calls. */ }
    if (child.exitCode === null && child.signalCode === null) child.kill('SIGKILL');
    await exit;
  }
}

export class Extensions {
  private readonly services = new Map<string, External>();
  private readonly errors: string[] = [];
  private readonly withdraw = new Map<string, () => void>();
  private busy = false;
  private closed = false;
  private readonly folders: DevelopmentFolders;
  private readonly withdrawActivation: () => void;

  constructor(private readonly context: ExtensionContext, private readonly tools: Pick<ToolKit, 'publish'>,
    readonly files: FileEnvironment, readonly processes: ProcessEnvironment, readonly environment: Pick<Environment, 'resolveProgram' | 'track'>,
    private readonly network: NetworkEnvironment, private readonly importTrait: Wiring['import']) {
    const { catalogue } = context;
    this.withdrawActivation = tools.publish(activationTools(this, context));
    this.folders = new DevelopmentFolders(files, (folder, signal) => this.inspect(folder, signal),
      () => { for (const notify of context.store.listeners) notify() });
    for (const pack of catalogue.live.values()) {
      if (pack.isolation === 'process' || pack.source !== 'builtin' || 'toolDefinitions' in pack.declaration || 'viewDefinitions' in pack.declaration) {
        const service = external(pack);
        if (pack.isolation === 'process') {
          const connect = this.registerProcess(service);
          if (catalogue.testing(pack)) this.startup.push(async () => {
            context.tree.startById(pack.id);
            await connect();
          });
        }
        this.publish(service);
      }
    }
  }

  private readonly startup: (() => Promise<void>)[] = [];
  async prepare() {
    for (const start of this.startup.splice(0)) await start();
    this.folders.sync(this.context.catalogue.developmentFolders('selected'));
  }
  private registerProcess(entry: External) {
    let worker: ExtensionProcess | undefined;
    this.context.tree.register({
      declaration: entry.declaration, start: (wiring: Wiring) => {
        const dependencies = new Map<string, object>();
        for (const need of entry.declaration.needs) {
          const contract = need.trait;
          const endpoints = need.optional ? wiring.optional(contract, need.provider) : wiring.use(contract, need.provider);
          if (endpoints) dependencies.set(contract.id + '|' + (need.provider ?? ''), endpoints);
        }
        const state = join(this.context.catalogue.directory, 'state', entry.pack.id, entry.pack.evidence);
        for (const need of entry.declaration.environment) {
          const endpoint = wiring.use(need.trait);
          dependencies.set(need.trait.id + '|', scopedEnvironment(need.trait, endpoint, entry.pack.permissions ?? {}, state, this.files));
        }
        const process = worker = new ExtensionProcess(entry, dependencies, this.files, this.processes, this.environment, this.context.version);
        return Object.fromEntries(entry.declaration.provides.flatMap(trait => trait.operations.map(name =>
          [name, (value: unknown, signal?: AbortSignal) => process.invoke(name, value, signal)])));
      },
      healthy: endpoint => Object.keys(endpoint).length > 0,
      release: () => worker?.close(),
    });
    return () => {
      if (!worker) throw new Error('扩展进程尚未启动');
      return worker.connection();
    };
  }
  private publish(entry: External) {
    const id = entry.pack.id;
    const withdraw = this.tools.publish(entry.tools.map(value => ({
      ...tool(value.name, value.description, {}, [], (params, context) => ({
        canRetry: value.readOnly,
        execute: async () => {
          const response = await this.call(entry, value.operation, params, context.signal);
          const card = entry.views.find(view => view.surface === 'message' && view.operation === value.operation);
          return { ok: true, text: typeof response === 'string' ? response : JSON.stringify(response ?? null), value: response,
            ...(card && { summary: { growthView: { id, view: card.id, evidence: entry.pack.evidence } } }) };
        },
      }), value.readOnly),
      parameters: value.parameters,
    })));
    this.withdraw.set(id, withdraw);
    this.services.set(id, entry);
  }
  private async mount(pack: GrowthPackage) {
    const { tree, version } = this.context;
    const entry = external(pack);
    const connect = pack.isolation === 'process' ? this.registerProcess(entry) : undefined;
    if (!connect) tree.register(definition(localMaterial(pack), Object.freeze({ version })));
    try {
      tree.startById(pack.id);
      await connect?.();
      if (this.closed) throw new Error('运行端正在关闭');
      this.publish(entry);
    } catch (error) {
      if (!this.closed) await tree.unmount(pack.id, 'mokrew.extensions');
      throw error;
    }
  }
  private async unmount(id: string) {
    await this.context.tree.unmount(id, 'mokrew.extensions');
    this.withdraw.get(id)?.();
    this.withdraw.delete(id);
    this.services.delete(id);
  }
  close() {
    this.closed = true;
    this.folders.sync([]);
    this.withdrawActivation();
    this.services.clear();
    for (const withdraw of this.withdraw.values()) withdraw();
    this.withdraw.clear();
  }
  display() {
    const { catalogue } = this.context;
    const updates = this.folders.list();
    const ids = catalogue.pending ? [...new Set([...catalogue.live.keys(), ...catalogue.bundled.keys(), ...Object.keys(catalogue.selection)])]
      .filter(id => catalogue.live.get(id) !== catalogue.selected(id)).sort() : [];
    return {
      revision: catalogue.revision,
      ...(ids.length && { restart: { ids,
        key: createHash('sha256').update(JSON.stringify(ids.map(id => [id, catalogue.selected(id)?.evidence]))).digest('hex'),
      } }),
      ...(updates.length ? { updates } : {}),
      errors: [...this.context.catalogue.errors, ...this.errors],
      entries: [...this.services.values()].map(({ pack, declaration: { id, version, actions }, views }) => ({
        id, version, ...optionalField('actions', actions), evidence: pack.evidence, views,
      })),
    };
  }
  peerExports() {
    return [...this.services.values()].flatMap(entry => entry.exports.map(item => ({ ...item, growth: entry.pack.id })));
  }
  async readExport(capability: string, input: unknown, signal?: AbortSignal) {
    const found = this.peerExports().find(item => item.capability === capability);
    if (!found) throw new Error('Growth 未开放此操作或制品已经变化');
    const service = this.services.get(found.growth);
    if (!service) throw new Error('扩展已退出');
    return this.call(service, found.operation, input ?? {}, signal ?? new AbortController().signal);
  }
  list() {
    const { catalogue, tree } = this.context;
    const active = new Map(tree.instances().map(item => [item.id, item.instance]));
    const bonds = tree.facts().filter(item => !item.revoked);
    return {
      revision: catalogue.revision, restart: catalogue.pending, errors: this.display().errors,
      inbox: catalogue.inbox, peerExports: this.peerExports(),
      packages: [...catalogue.packages.values()].map(pack => {
        const { id, declaration } = pack;
        const owns = (key: string) => key === id || key.startsWith(id + '/');
        const live = catalogue.live.get(id) === pack;
        return {
          ...publicPackage(pack), live, running: live && active.has(id), ...optionalField('instanceId', live ? active.get(id) : undefined),
          selected: catalogue.selected(id) === pack,
          locked: catalogue.protected(id),
          needs: declaration.needs, provides: declaration.provides, environment: declaration.environment,
          children: declaration.children?.map(item => item.name) ?? [],
          bonds: live ? bonds.filter(bond => owns(bond.consumer) || owns(bond.provider)).map(bond => ({
            consumer: bond.consumer, provider: bond.provider, trait: bond.trait, operations: bond.authority.operations,
          })) : [],
        };
      }),
    };
  }
  async inspect(args: Record<string, unknown>, signal: AbortSignal) {
    const pack = await this.context.catalogue.inspect(string(args.path, 'Growth 来源'), args.development === true, signal, this.network.request);
    external(pack);
    const { needs, provides, environment } = pack.declaration;
    return { ...publicPackage(pack), needs, provides, environment, ...optionalField('conflict', this.context.catalogue.selected(pack.id)?.evidence) };
  }
  private async scan(args: Record<string, unknown>, signal: AbortSignal) {
    this.errors.length = 0;
    const { catalogue } = this.context;
    const dir = args.path === undefined ? catalogue.inbox : string(args.path, '扫描目录');
    const candidates: Awaited<ReturnType<Extensions['inspect']>>[] = [];
    const sources = new Set<string>();
    if (this.files.existsSync(dir)) for (const item of this.files.readdirSync(dir, { withFileTypes: true })) {
      const path = join(dir, item.name);
      if (item.isDirectory() && this.files.existsSync(join(path, 'growth.json')) || item.isFile() && item.name.endsWith('.growth')) sources.add(path);
    }
    const folders = new Map(catalogue.developmentFolders('all').map(folder => [folder.path, folder.development]));
    for (const path of folders.keys()) sources.add(path);
    for (const path of sources) {
      signal.throwIfAborted();
      try {
        const development = folders.get(path) === true;
        const inspected = await this.inspect({ path, development }, signal);
        if (!catalogue.packages.has(inspected.evidence)) candidates.push(inspected);
      } catch (error) { this.errors.push(path + ' · ' + errorText(error)) }
    }
    return { ...this.list(), candidates };
  }
  private async select(id: string, pack: GrowthPackage | undefined, args: Record<string, unknown>, signal: AbortSignal) {
    const { catalogue } = this.context;
    const selected = catalogue.selected(id);
    if (selected && pack && selected !== pack && args.replace !== selected.evidence) throw new Error('请明确确认替换当前版本 ' + id);
    const plan = catalogue.plan(id, pack);
    const current = catalogue.live.get(id);
    if (plan.restart || current === pack) return catalogue.commit(id, pack, plan);
    if (current) await this.unmount(id);
    let mounted = false;
    try {
      if (pack) { await this.mount(pack); mounted = true }
      signal.throwIfAborted();
      catalogue.commit(id, pack, plan);
    } catch (error) {
      if (!this.closed) {
        if (mounted) await this.unmount(id);
        if (current) await this.mount(current);
      }
      throw error;
    }
  }
  async manage(action: string, args: Record<string, unknown>, signal: AbortSignal) {
    if (this.busy || this.closed) throw new Error('Growth 正在装配或退出');
    this.busy = true;
    const { catalogue, store } = this.context;
    try {
      if (args.revision !== undefined && args.revision !== catalogue.revision) throw new Error('组成已经变化，请刷新后再试');
      if (action === 'scan') return await this.scan(args, signal);
      const evidence = string(args.evidence, 'Growth 摘要');
      const pack = action === 'install' ? await catalogue.inspect(string(args.path, 'Growth 来源'), args.development === true,
        signal, this.network.request, { digest: evidence, trust: args.trust === true, grant: args.grant === true,
          follow: args.follow === true }) : catalogue.packages.get(evidence);
      if (!pack) throw new Error('找不到已核验的 Growth');
      if (action === 'uninstall') catalogue.remove(pack);
      else if (action === 'disable') {
        if (catalogue.selected(pack.id) !== pack) throw new Error('该版本未启用');
        await this.select(pack.id, undefined, args, signal);
      } else if (action !== 'install' || args.enable !== false) {
        external(pack);
        await this.select(pack.id, pack, args, signal);
      }
      return this.list();
    } finally {
      this.busy = false;
      if (!this.closed) {
        this.folders.sync(catalogue.developmentFolders('selected'));
        for (const notify of store.listeners) notify();
      }
    }
  }
  async invoke(args: Record<string, unknown>, signal: AbortSignal) {
    const id = string(args.growth, 'Growth ID');
    const name = string(args.action, 'Growth 动作');
    const service = this.services.get(id);
    if (args.evidence && args.evidence !== service?.pack.evidence) throw new Error('Growth 已切换版本');
    const view = service?.views.find(item => item.id === name);
    const operation = view?.operation ?? service?.declaration.actions?.find(item => item === name);
    if (!service || !operation) throw new Error('Growth 动作不可用 ' + id + '/' + name);
    return this.call(service, operation, args.input ?? {}, signal);
  }
  private call(entry: External, operation: string, input: unknown, signal: AbortSignal): Promise<unknown> {
    if (this.services.get(entry.declaration.id) !== entry) throw new Error('扩展已退出');
    const contract = entry.declaration.provides.find(trait => trait.operations.includes(operation));
    if (!contract) throw new Error('Growth 动作不可用 ' + operation);
    const target = this.importTrait(contract, entry.declaration.id);
    const invoke = operationAt(target, operation);
    if (!invoke) throw new Error('Growth 动作不可用 ' + operation);
    return Promise.resolve(invoke.call(target, input, signal));
  }
}

export const extensionOperations = {
  'growth.invoke': (owner, args, signal) => owner.invoke(args, signal),
  'growth.list': owner => owner.list(),
  'growth.inspect': (owner, args, signal) => owner.inspect(args, signal),
  'growth.scan': (owner, args, signal) => owner.manage('scan', args, signal),
  'growth.install': (owner, args, signal) => owner.manage('install', args, signal),
  'growth.enable': (owner, args, signal) => owner.manage('enable', args, signal),
  'growth.disable': (owner, args, signal) => owner.manage('disable', args, signal),
  'growth.uninstall': (owner, args, signal) => owner.manage('uninstall', args, signal),
} satisfies Operations<Extensions>;
