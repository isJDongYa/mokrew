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
import type { Workspaces } from '@mokrew/contracts/catalog';
import type { ProgramEnvironment } from '@mokrew/contracts/environment-traits';
import type { Operations } from '@mokrew/contracts/operations';
import { programKinds, programSupports } from '@mokrew/contracts/programs';
import type { EnvironmentCandidate, EnvironmentGroup, EnvironmentPreferences, EnvironmentReport,
  EnvironmentRole, ProgramKind, ProgramLocation } from '@mokrew/contracts/programs';
import { optionalString, string } from '@mokrew/contracts/schema';
import type { Store } from '@mokrew/storage';

type Candidate = ProgramLocation & { registered: boolean; inspection?: Promise<EnvironmentCandidate> };
type Inventory = { expires: number; candidates: Map<string, Candidate> };
const blank = (): EnvironmentPreferences => ({ revision: 0, registrations: [], defaults: {}, workspaces: {} });
const kindOf = (role: EnvironmentRole): ProgramKind => role === 'extensionNode' ? 'node' : role;
const programName = { node: 'Node.js', shell: 'Shell', chrome: 'Chrome', verapdf:'veraPDF' };
const keyOf = (path: string) => process.platform === 'win32' ? path.toLowerCase() : path;

export class Environment {
  private readonly inventory = new Map<ProgramKind, Inventory>();
  private readonly uses = new Set<{ kind: ProgramKind; path: string; workspaceId?: string }>();
  private readonly listeners = new Set<() => void>();
  private readonly lifetime = new AbortController();
  private generation = 0;

  constructor(private readonly store: Store, private readonly workspace: Workspaces['workspace'], private readonly programs: ProgramEnvironment) {}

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

  private candidates(prefs: EnvironmentPreferences, kind: ProgramKind): Map<string, Candidate> {
    const cached = this.inventory.get(kind);
    if (cached && cached.expires > Date.now()) return cached.candidates;
    const entries = new Map<string, Candidate>(this.programs.programCandidates(kind).map(item => [keyOf(item.path), { ...item, registered: false }]));
    for (const item of prefs.registrations) {
      if (item.kind !== kind) continue;
      entries.set(keyOf(item.path), { path: item.path, source: 'manual', registered: true });
    }
    const defaults = [prefs.defaults, ...Object.values(prefs.workspaces)];
    for (const scope of defaults) {
      const path = scope[kind];
      if (path && !entries.has(keyOf(path))) entries.set(keyOf(path), { path, source: 'manual', registered: false });
    }
    this.inventory.set(kind, { expires: Date.now() + 30_000, candidates: entries });
    return entries;
  }
  private inspect(kind: ProgramKind, candidate: Candidate): Promise<EnvironmentCandidate> {
    if (candidate.inspection) return candidate.inspection;
    const { path, source, registered } = candidate;
    const inspection = this.programs.inspectProgram(kind, path, this.lifetime.signal)
      .then(probe => ({ ...probe, source, registered }));
    candidate.inspection = inspection;
    void inspection.catch(() => { delete candidate.inspection });
    return inspection;
  }
  private async resolve(prefs: EnvironmentPreferences, role: EnvironmentRole, workspaceId: string | undefined, signal: AbortSignal) {
    const kind = kindOf(role);
    const entries = this.candidates(prefs, kind);
    // A working CMD should not wait for PowerShell to start. Only the environment
    // report needs every candidate, and it shares probes with concurrent requests.
    const order = new Set<Candidate>();
    const prefer = (path?: string) => {
      const entry = path && entries.get(keyOf(path));
      if (entry) order.add(entry);
    };
    if (workspaceId) prefer(prefs.workspaces[workspaceId]?.[kind]);
    prefer(prefs.defaults[kind]);
    for (const entry of entries.values()) order.add(entry);
    signal.throwIfAborted();
    for (const entry of order) {
      const program = await this.inspect(kind, entry);
      signal.throwIfAborted();
      if (programSupports(role, program)) return program;
    }
    return undefined;
  }
  async resolveProgram(role: 'extensionNode' | 'chrome' | 'verapdf', signal: AbortSignal): Promise<EnvironmentCandidate> {
    const choice = await this.resolve(this.store.read().environment ?? blank(), role, undefined, signal);
    if (choice) return choice;
    if (role === 'extensionNode') throw new Error('扩展需要支持进程权限隔离的 Node.js 26 或更高版本，请在管理中心的环境页检查可用程序');
    if (role === 'verapdf') throw new Error('PDF/A 副本验证需要 veraPDF 1.30.4 或更高版本，可在管理中心的环境页检查可用程序');
    throw new Error('未找到可用的 Chrome，请在管理中心的环境页检查可用程序');
  }
  async shellPath(workspaceId: string | undefined, signal: AbortSignal): Promise<string | undefined> {
    // Node only affects PATH at launch. Listing tools needs just a recognised shell.
    const shell = await this.resolve(this.store.read().environment ?? blank(), 'shell', workspaceId, signal);
    return shell?.shell ? shell.path : undefined;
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
    const use = { kind: kindOf(role), path: program.path, ...(workspaceId !== undefined && { workspaceId }) };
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
      const entries = await Promise.all([...this.candidates(prefs, kind).values()].map(entry => this.inspect(kind, entry)));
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
      return { kind, ...(preference !== undefined && { preference }), programs: entries.map(program => ({ ...program, active: active.get(keyOf(program.path)) ?? 0 })) };
    }));
    signal.throwIfAborted();
    return { host: this.programs.programHost(), ...(workspaceId !== undefined && { workspaceId }), revision: prefs.revision, generation, groups };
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
    if (action === 'default' && workspace && (kind === 'chrome' || kind === 'verapdf')) throw new Error(programName[kind] + ' 的默认程序由整个运行端配置');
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
        const candidate = this.candidates(current, kind).get(keyOf(path));
        const program = candidate && await this.inspect(kind, candidate);
        if (!program || program.problem) throw new Error('请从清单选择有效的 ' + programName[kind] + ' 程序');
        path = program.path;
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
        if (action === 'register') {
          if (!path) throw new Error('缺少程序路径');
          prefs.registrations.push({ kind, path });
        }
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
