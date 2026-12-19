import { join, relative } from 'node:path';
import { createInterface } from 'node:readline';
import { fileURLToPath } from 'node:url';
import { once } from 'node:events';
import type { ChildProcessWithoutNullStreams } from 'node:child_process';
import type { Declaration, Trait, Tree, Wiring } from '@mokrew/growth';
import { componentDeclaration, packageEvidence } from '@mokrew/growth/manifest';
import type { PackageIdentity } from '@mokrew/growth/manifest';
import type { FileEnvironment, ProcessEnvironment } from '@mokrew/contracts/environment';
import type { Environment } from '@mokrew/growth.environment/environment';
import type { Operations } from '@mokrew/contracts/operations';
import { createHash } from 'node:crypto';
import { errorText, record, string, strings } from '@mokrew/contracts/schema';
import { inside, tool } from '@mokrew/contracts/tool';
import type { ToolKit } from '@mokrew/growth.tools/toolkit';

type Command = (input: unknown, signal?: AbortSignal) => Promise<unknown>;
type Interface = Record<string, Command>;
type Facade = Record<string, (input: unknown) => unknown>;
type ExternalTool = { name: string; operation: string; description: string; parameters: Record<string, unknown>; readOnly: boolean };
type ExternalView = { id: string; operation: string; label: string };
type External = { declaration: Declaration; directory: string; file: string; tools: ExternalTool[]; views: ExternalView[] };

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
function definitions(parent: string, files: FileEnvironment): External[] {
  if (!files.existsSync(parent)) return [];
  return files.readdirSync(parent, { withFileTypes: true }).flatMap(entry => {
    if (!entry.isDirectory()) return [];
    const file = join(parent, entry.name, 'growth.json');
    if (!files.existsSync(file)) return [];
    const directory = files.realpathSync(join(parent, entry.name));
    const raw = record(JSON.parse(files.readFileSync(file, 'utf8')));
    const id = identifier(raw.id, 'Growth ID');
    if (!id.startsWith('ext.') || id !== entry.name) throw new Error('Growth ID 与启用目录不一致 ' + entry.name);
    const identity = JSON.parse(files.readFileSync(join(directory, 'package.json'), 'utf8')) as PackageIdentity;
    const declared = componentDeclaration(identity, raw as unknown as Declaration);
    if (identity.name !== id || declared.isolation !== 'process' || declared.environment.length || declared.imports?.length
      || [...declared.provides, ...declared.needs.map(need => need.trait)].some(contract => !contract.id.startsWith('ext.') || contract.interaction !== 'call')) {
      throw new Error('扩展 Growth 必须声明扩展 Trait 和进程隔离 ' + id);
    }
    const code = files.realpathSync(join(directory, declared.entry));
    if (!inside(directory, code) || !files.statSync(code).isFile()) throw new Error('Growth 入口无效 ' + id);
    const names = new Set(declared.provides.flatMap(contract => contract.operations));
    function operation(value: unknown) {
      const name = identifier(value, '公开操作');
      if (!names.has(name)) throw new Error(id + ' 引用了未声明的操作 ' + name);
      return name;
    }
    const tools = (Array.isArray(raw.toolDefinitions) ? raw.toolDefinitions : []).map(item => {
      const specification = record(item);
      const name = id.replace(/[.-]/g, '_') + '_' + identifier(specification.name, '工具名').replace(/[.-]/g, '_');
      if (name.length > 64) throw new Error('扩展工具名过长 ' + name);
      const parameters = record(specification.parameters ?? { type: 'object', properties: {} });
      return { name, operation: operation(specification.operation), description: string(specification.description, '工具说明'),
        readOnly: specification.readOnly === true, parameters };
    });
    const views = (Array.isArray(raw.viewDefinitions) ? raw.viewDefinitions : []).map(item => {
      const specification = record(item);
      return { id: identifier(specification.id, '视图 ID'), operation: operation(specification.operation), label: string(specification.label, '视图名') };
    });
    if (JSON.stringify(declared.tools ?? []) !== JSON.stringify(tools.map(tool => tool.name))
      || JSON.stringify(declared.views ?? []) !== JSON.stringify(views.map(view => view.id))) {
      throw new Error('扩展 Growth 的工具或视图与声明不符 ' + id);
    }
    const actions = strings(raw.actions, 'Growth 动作').map(operation);
    return [{
      directory, file: code, tools, views,
      declaration: {
        id, entry: declared.entry, version: declared.version, provides: declared.provides, isolation: 'process', evidence: evidence(files, directory),
        dependencies: declared.dependencies, optionalDependencies: declared.optionalDependencies,
        needs: declared.needs, environment: [], tools: declared.tools, views: declared.views, actions,
      },
    }];
  });
}

const worker = fileURLToPath(new URL('./extension-worker.js', import.meta.url));
const packageFile = fileURLToPath(new URL('../package.json', import.meta.url));
class ExtensionProcess {
  private child?: ChildProcessWithoutNullStreams;
  private connected?: Promise<void>;
  private readonly pending = new Map<number, { resolve(value: unknown): void; reject(error: Error): void }>();
  private sequence = 0;
  private readonly lifetime = new AbortController();
  constructor(readonly entry: External, readonly dependencies: Map<string, Facade>, readonly files: FileEnvironment,
    readonly processes: ProcessEnvironment, readonly environment: Pick<Environment, 'resolveProgram' | 'track'>) {}
  private connection(): Promise<void> {
    if (this.lifetime.signal.aborted) return Promise.reject(this.lifetime.signal.reason);
    if (this.connected) return this.connected;
    const opening = this.start().catch(error => {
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
      JSON.stringify([...this.dependencies.keys()])], { cwd: entry.directory, env, stdio: 'pipe' });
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
        const event = record(JSON.parse(line));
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
      const call = endpoints && Object.hasOwn(endpoints, operation) ? endpoints[operation] : undefined;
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
    const abort = () => { child.kill(); result.reject(signal.reason) };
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
    const exit = once(child, 'exit').catch(() => undefined);
    try { if (this.connected) await this.send('$release', {}, AbortSignal.timeout(1500)) } catch { /* Child exit handles remaining calls. */ }
    if (child.exitCode === null && child.signalCode === null) child.kill('SIGKILL');
    await exit;
  }
}

export class Extensions {
  private readonly services = new Map<string, External>();
  private readonly errors: string[] = [];
  private withdraw?: () => void;
  constructor(tree: Pick<Tree, 'register'>, tools: Pick<ToolKit, 'publish'>, directory: string,
    readonly files: FileEnvironment, readonly processes: ProcessEnvironment, readonly environment: Pick<Environment, 'resolveProgram' | 'track'>,
    private readonly importTrait: Wiring['import']) {
    let external: External[];
    try { external = definitions(directory, files) }
    catch (error) { this.errors.push(errorText(error)); return }
    for (const entry of external) {
      let worker: ExtensionProcess;
      tree.register({
        declaration: entry.declaration, start: (wiring: Wiring) => {
          const dependencies = new Map<string, Facade>();
          for (const need of entry.declaration.needs) {
            const contract = need.trait as Trait<Interface>;
            const endpoints = need.optional ? wiring.optional(contract, need.provider) : wiring.use(contract, need.provider);
            if (endpoints) dependencies.set(contract.id + '|' + (need.provider ?? ''), endpoints);
          }
          worker = new ExtensionProcess(entry, dependencies, files, processes, environment);
          return Object.fromEntries(entry.declaration.provides.flatMap(trait => trait.operations.map(name =>
            [name, (value: unknown, signal?: AbortSignal) => worker.invoke(name, value, signal)])));
        },
        healthy: endpoint => Object.keys(endpoint).length > 0,
        release: () => worker.close(),
      });
      this.services.set(entry.declaration.id, entry);
    }
    this.withdraw = tools.publish([...this.services.values()].flatMap(entry => entry.tools.map(value => ({
      ...tool(value.name, value.description, {}, [], (params, context) => ({
        canRetry: value.readOnly,
        execute: async () => {
          const response = await this.call(entry, value.operation, params, context.signal);
          return { ok: true, text: typeof response === 'string' ? response : JSON.stringify(response ?? null), value: response };
        },
      }), value.readOnly),
      parameters: value.parameters,
    }))));
  }
  close() {
    this.services.clear();
    this.withdraw?.();
    this.withdraw = undefined;
  }
  display() {
    return {
      errors: [...this.errors],
      entries: [...this.services.values()].map(({ declaration: { id, version, actions }, views }) => ({
        id, version, actions, views: views.map(({ id, label }) => ({ id, label })),
      })),
    };
  }
  async invoke(args: Record<string, unknown>, signal: AbortSignal) {
    const id = string(args.growth, 'Growth ID');
    const name = string(args.action, 'Growth 动作');
    const service = this.services.get(id);
    const view = service?.views.find(item => item.id === name);
    const operation = view?.operation ?? service?.declaration.actions?.find(item => item === name);
    if (!service || !operation) throw new Error('Growth 动作不可用 ' + id + '/' + name);
    return this.call(service, operation, args.input ?? {}, signal);
  }
  private call(entry: External, operation: string, input: unknown, signal: AbortSignal): Promise<unknown> {
    if (this.services.get(entry.declaration.id) !== entry) throw new Error('扩展已退出');
    const contract = entry.declaration.provides.find(trait => trait.operations.includes(operation)) as Trait<Interface> | undefined;
    if (!contract) throw new Error('Growth 动作不可用 ' + operation);
    return this.importTrait(contract, entry.declaration.id)[operation]!(input, signal);
  }
}

export const extensionOperations = {
  'growth.invoke': (owner, args, signal) => owner.invoke(args, signal),
} satisfies Operations<Extensions>;
