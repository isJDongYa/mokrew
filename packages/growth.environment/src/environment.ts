import type { Workspaces } from '@mokrew/contracts/catalog';
import type { ProgramEnvironment } from '@mokrew/contracts/environment-traits';
import type { Operations } from '@mokrew/contracts/operations';
import { programKinds, programSupports } from '@mokrew/contracts/programs';
import type { EnvironmentCandidate, EnvironmentGroup, EnvironmentPreferences, EnvironmentReport,
  EnvironmentRole, ProgramKind } from '@mokrew/contracts/programs';
import { optionalString, string } from '@mokrew/contracts/schema';
import type { Store } from '@mokrew/storage';

type Inventory = { expires: number; candidates: Promise<EnvironmentCandidate[]> };
const blank = (): EnvironmentPreferences => ({ revision: 0, registrations: [], defaults: {}, workspaces: {} });
const kindOf = (role: EnvironmentRole): ProgramKind => role === 'extensionNode' ? 'node' : role;
const programName = { node: 'Node.js', shell: 'Shell', chrome: 'Chrome', qpdf: 'QPDF', mutool:'MuPDF mutool', verapdf:'veraPDF' };
const keyOf = (path: string) => process.platform === 'win32' ? path.toLowerCase() : path;

export class Environment {
  private readonly inventory = new Map<ProgramKind, Inventory>();
  private readonly uses = new Set<{ kind: ProgramKind; path: string; workspaceId?: string }>();
  private readonly listeners = new Set<() => void>();
  private readonly lifetime = new AbortController();
  private generation = 0;

  constructor(private readonly store: Store, private readonly workspace: Workspaces['workspace'], private readonly programs: ProgramEnvironment) {
    const prefs = store.read().environment;
    if (prefs && !prefs.registrations) store.write(next => {
      const previous = next.environment!;
      const defaults = previous.defaults as typeof previous.defaults & { extensionNode?: string };
      const registrations: EnvironmentPreferences['registrations'] = [];
      const add = (kind: ProgramKind, path?: string) => {
        if (path && !registrations.some(item => item.kind === kind && keyOf(item.path) === keyOf(path))) registrations.push({ kind, path });
      };
      add('node', defaults.extensionNode);
      defaults.node ??= defaults.extensionNode;
      delete defaults.extensionNode;
      for (const scope of [defaults, ...Object.values(previous.workspaces)]) {
        for (const kind of programKinds) add(kind, scope[kind]);
      }
      previous.registrations = registrations;
      previous.revision += 1;
    });
  }

  snapshot() { return { revision: this.store.read().environment?.revision ?? 0, generation: this.generation } }
  subscribe(listener: () => void): () => void {
    this.listeners.add(listener);
    return () => { this.listeners.delete(listener) };
  }
  private publish(): void {
    this.generation += 1;
    for (const listener of this.listeners) {
      try { listener() } catch { this.listeners.delete(listener) }
    }
  }
  close(): void {
    this.lifetime.abort(new Error('环境管理已退出'));
    this.listeners.clear();
    this.inventory.clear();
    this.uses.clear();
  }

  private candidates(prefs: EnvironmentPreferences, kind: ProgramKind): Promise<EnvironmentCandidate[]> {
    const cached = this.inventory.get(kind);
    if (cached && cached.expires > Date.now()) return cached.candidates;
    const entries = new Map(this.programs.programCandidates(kind).map(item => [keyOf(item.path), { ...item, registered: false }]));
    for (const item of prefs.registrations) {
      if (item.kind !== kind) continue;
      entries.set(keyOf(item.path), { path: item.path, source: 'manual', registered: true });
    }
    const defaults = [prefs.defaults, ...Object.values(prefs.workspaces)];
    for (const scope of defaults) {
      const path = scope[kind];
      if (path && !entries.has(keyOf(path))) entries.set(keyOf(path), { path, source: 'manual', registered: false });
    }
    const candidates = Promise.all([...entries.values()].map(async ({ path, source, registered }) => ({
      ...await this.programs.inspectProgram(kind, path, this.lifetime.signal), source, registered,
    })));
    const current = { expires: Date.now() + 30_000, candidates };
    this.inventory.set(kind, current);
    void candidates.catch(() => { if (this.inventory.get(kind) === current) this.inventory.delete(kind) });
    return candidates;
  }
  private async resolve(prefs: EnvironmentPreferences, role: EnvironmentRole, workspaceId: string | undefined, signal: AbortSignal) {
    const kind = kindOf(role);
    const compatible = (await this.candidates(prefs, kind)).filter(program => programSupports(role, program));
    signal.throwIfAborted();
    const find = (path?: string) => path && compatible.find(program => keyOf(program.path) === keyOf(path));
    return (workspaceId ? find(prefs.workspaces[workspaceId]?.[kind]) : undefined) || find(prefs.defaults[kind]) || compatible[0];
  }
  async resolveProgram(role: 'extensionNode' | 'chrome' | 'qpdf' | 'mutool' | 'verapdf', signal: AbortSignal): Promise<EnvironmentCandidate> {
    const choice = await this.resolve(this.store.read().environment ?? blank(), role, undefined, signal);
    if (choice) return choice;
    if (role === 'extensionNode') throw new Error('扩展需要支持进程权限隔离的 Node.js 26 或更高版本，请在管理中心的环境页检查可用程序');
    if (role === 'qpdf') throw new Error('快速 Web 查看需要 QPDF 12.4.2 或更高版本，可在管理中心的环境页检查可用程序');
    if (role === 'mutool') throw new Error('叠印模拟需要 MuPDF mutool 1.26.1 或更高版本，可在管理中心的环境页检查可用程序');
    if (role === 'verapdf') throw new Error('PDF/A 副本验证需要 veraPDF 1.30.4 或更高版本，可在管理中心的环境页检查可用程序');
    throw new Error('未找到可用的 Chrome，请在管理中心的环境页检查可用程序');
  }
  async prepareShell(workspaceId: string | undefined, command: string | undefined, signal: AbortSignal) {
    const prefs = this.store.read().environment ?? blank();
    const [shell, node] = await Promise.all([this.resolve(prefs, 'shell', workspaceId, signal),
      this.resolve(prefs, 'node', workspaceId, signal)]);
    if (!shell) throw new Error('未找到可用的 Shell，请在管理中心的环境页检查可用程序');
    const forCommand = (source: string) => this.programs.shellLaunch(shell, node, source);
    return { launch: this.programs.shellLaunch(shell, node, command), shell, node, forCommand };
  }

  track(role: EnvironmentRole, program: EnvironmentCandidate, workspaceId?: string): () => void {
    const use = { kind: kindOf(role), path: program.path, workspaceId };
    this.uses.add(use);
    this.publish();
    return () => { if (this.uses.delete(use)) this.publish() };
  }
  private scope(args: Record<string, unknown>): string | undefined {
    const reference = optionalString(args.workspace, '工作区');
    return reference ? this.workspace(reference).id : undefined;
  }
  async report(workspaceId: string | undefined, signal: AbortSignal): Promise<EnvironmentReport> {
    const prefs = this.store.read().environment ?? blank();
    const generation = this.generation;
    const groups = await Promise.all(programKinds.map(async kind => {
      const entries = await this.candidates(prefs, kind);
      const override = workspaceId ? prefs.workspaces[workspaceId]?.[kind] : undefined;
      const fallback = prefs.defaults[kind];
      const preference: EnvironmentGroup['preference'] = override ? { path: override, scope: 'workspace' }
        : fallback ? { path: fallback, scope: 'runtime' } : undefined;
      const active = new Map<string, number>();
      for (const use of this.uses) {
        if (use.kind !== kind || (workspaceId && use.workspaceId !== workspaceId)) continue;
        const key = keyOf(use.path);
        active.set(key, (active.get(key) ?? 0) + 1);
      }
      return { kind, preference, programs: entries.map(program => ({ ...program, active: active.get(keyOf(program.path)) ?? 0 })) };
    }));
    signal.throwIfAborted();
    return { host: this.programs.programHost(), workspaceId, revision: prefs.revision, generation, groups };
  }
  async list(args: Record<string, unknown>, signal: AbortSignal, refresh = false): Promise<EnvironmentReport> {
    const workspace = this.scope(args);
    if (refresh) { this.inventory.clear(); this.publish() }
    return this.report(workspace, signal);
  }
  async change(action: 'register' | 'default' | 'remove', args: Record<string, unknown>, signal: AbortSignal): Promise<EnvironmentReport> {
    const kind = programKinds.find(item => item === args.kind);
    if (!kind) throw new Error('程序类型无效');
    const workspace = this.scope(args);
    if (action === 'default' && workspace && (kind === 'chrome' || kind === 'qpdf' || kind === 'mutool' || kind === 'verapdf')) throw new Error(programName[kind] + ' 的默认程序由整个运行端配置');
    const current = this.store.read().environment ?? blank();
    const stale = () => new Error('环境清单已更新，请刷新后重试');
    if (args.revision !== undefined && args.revision !== current.revision) throw stale();
    let path: string | undefined;
    if (action === 'register') {
      const candidate = await this.programs.inspectProgram(kind, string(args.path, '程序路径'), signal);
      if (candidate.problem) throw new Error('该路径不可用或无法识别为 ' + programName[kind]);
      path = candidate.path;
    } else if (action === 'remove' || args.path !== null) {
      path = string(args.path, '程序路径');
      if (action === 'default') {
        const candidate = (await this.candidates(current, kind)).find(item => keyOf(item.path) === keyOf(path!) && !item.problem);
        if (!candidate) throw new Error('请从清单选择有效的 ' + programName[kind] + ' 程序');
        path = candidate.path;
      }
    }
    signal.throwIfAborted();
    if (this.snapshot().revision !== current.revision) throw stale();
    const matches = (value?: string) => value !== undefined && path !== undefined && keyOf(value) === keyOf(path);
    const index = current.registrations.findIndex(item => item.kind === kind && matches(item.path));
    const previous = workspace ? current.workspaces[workspace]?.[kind] : current.defaults[kind];
    if (action === 'register' ? index < 0 : action === 'remove' ? index >= 0 : previous !== path) {
      this.inventory.delete(kind);
      this.store.write(next => {
        if (workspace && !next.workspaces.some(item => item.id === workspace)) throw new Error('工作区已移除');
        const prefs = next.environment ??= blank();
        if (action === 'register') prefs.registrations.push({ kind, path: path! });
        else if (action === 'remove') {
          prefs.registrations.splice(index, 1);
          for (const scope of [prefs.defaults, ...Object.values(prefs.workspaces)]) if (matches(scope[kind])) delete scope[kind];
        } else {
          const scope = workspace ? prefs.workspaces[workspace] ??= {} : prefs.defaults;
          if (path) scope[kind] = path;
          else delete scope[kind];
          if (workspace && !Object.keys(scope).length) delete prefs.workspaces[workspace];
        }
        prefs.revision += 1;
      });
    }
    return this.report(workspace, signal);
  }
}

export const environmentOperations = {
  'environment.list': (owner, args, signal) => owner.list(args, signal),
  'environment.refresh': (owner, args, signal) => owner.list(args, signal, true),
  'environment.register': (owner, args, signal) => owner.change('register', args, signal),
  'environment.default': (owner, args, signal) => owner.change('default', args, signal),
  'environment.remove': (owner, args, signal) => owner.change('remove', args, signal),
} satisfies Operations<Environment>;
