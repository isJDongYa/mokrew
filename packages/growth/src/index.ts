import { randomUUID } from 'node:crypto';
import { stageEndpoint } from '@mokrew/bond';
import type { StagedBond } from '@mokrew/bond';
import type { Seed } from '@mokrew/seed';
import type { Soil } from '@mokrew/soil';
import { allowsImport, compatible, declarationCheck, digest } from '@mokrew/trait';
import type { Component, Declaration, Need, ReceiptIssuer, Selection, Trait } from '@mokrew/trait';

export { trait } from '@mokrew/trait';
export type { Declaration, Need, Trait } from '@mokrew/trait';
export type { Seed } from '@mokrew/seed';

export interface Wiring {
  readonly declaration: Declaration;
  use<T extends object>(contract: Trait<T>, provider?: string): T;
  optional<T extends object>(contract: Trait<T>, provider?: string): T | undefined;
  import<T extends object>(contract: Trait<T>, provider: string): T;
  load(id: string): boolean;
}
export interface Growth<T extends object> {
  readonly declaration: Declaration;
  start(wiring: Wiring): T;
  healthy?(instance: T): boolean;
  quiesce?(instance: T): void;
  validateProvider?(instance: T, contract: Trait, candidate: object): Promise<() => void>;
  release?(instance: T): void | Promise<void>;
}
interface Link { value: object; bond: StagedBond<object> }
interface Mounted { component: Component; value: object; links: Map<string, Link> }
interface TreeOptions {
  seed: Seed;
  issuer: ReceiptIssuer;
  root?: string;
  soil: Soil;
  choices?: Readonly<Record<string, string>>;
}

export class Tree {
  readonly seed: Seed;
  private readonly issuer: ReceiptIssuer;
  private readonly definitions = new Map<string, Growth<object>>();
  private readonly running = new Map<string, Mounted>();
  private readonly starting = new Set<string>();
  private readonly releasing = new Set<string>();
  private readonly disposals = new Set<Promise<unknown>>();
  private readonly releaseErrors: unknown[] = [];
  private closing = false;
  private closeTask?: Promise<void>;

  constructor(private readonly options: TreeOptions) {
    this.issuer = options.issuer;
    this.seed = options.seed;
  }
  register<T extends object>(definition: Growth<T>): Growth<T> {
    const id = definition.declaration.id;
    declarationCheck(definition.declaration);
    if (this.closing || this.definitions.has(id)) throw new Error('Growth 重复或 Tree 正在退出 ' + id);
    this.definitions.set(id, definition as Growth<object>);
    return definition;
  }
  declarations(): Declaration[] { return [...this.definitions.values()].map(growth => structuredClone(growth.declaration)) }
  instances(): Component[] { return [...this.running.values()].map(item => ({ ...item.component })) }
  startById<T extends object>(id: string): T {
    const selected = this.definitions.get(id);
    if (!selected) throw new Error('找不到已装配的 Growth ' + id);
    return this.start(selected) as T;
  }
  private provider(need: Need, choice?: string) {
    const configured = need.provider ?? choice ?? this.options.choices?.[need.trait.id];
    const candidates = [...this.definitions.values()].flatMap(growth => {
      const { declaration } = growth;
      const component: Component = { id: declaration.id, kind: 'growth', isolation: declaration.isolation ?? 'local',
        evidence: declaration.evidence ?? '', instance: '', boot: '' };
      return declaration.provides.filter(expression => compatible(need, expression, component)).map(trait => ({ growth, trait }));
    });
    const eligible = configured ? candidates.filter(entry => entry.growth.declaration.id === configured) : candidates;
    if (!eligible.length && need.optional && !configured) return undefined;
    if (eligible.length !== 1) throw new Error((eligible.length ? 'Trait 提供方有歧义 ' : '缺少 Trait 提供方 ') + need.trait.id);
    return { ...eligible[0]!, candidates: candidates.map(item => item.growth.declaration.id), configured };
  }
  private connect(consumer: Component, need: Need, choice?: string): Link | undefined {
    const selected = this.provider(need, choice);
    if (!selected) return undefined;
    const value = this.start(selected.growth);
    const requirement = { consumer, need };
    const expression = { provider: this.running.get(selected.growth.declaration.id)!.component, trait: selected.trait };
    const receipt = this.issuer.issue(requirement, expression);
    const selection: Selection = { id: randomUUID(), candidates: selected.candidates, provider: expression.provider.id,
      reason: selected.configured ? 'configured' : 'sole-candidate', receipt: receipt.id };
    const bond = stageEndpoint<object>(this.seed, value, requirement, expression, receipt, selection, 'intra-tree');
    return { bond, value: bond.activate() };
  }

  start<T extends object>(definition: Growth<T>): T {
    if (this.closing) throw new Error('Tree 正在退出');
    const declaration = definition.declaration;
    if (this.definitions.get(declaration.id) !== definition) throw new Error('Growth 未登记 ' + declaration.id);
    if (this.releasing.has(declaration.id)) throw new Error('Growth 正在回收 ' + declaration.id);
    const active = this.running.get(declaration.id);
    if (active) return active.value as T;
    if (this.starting.has(declaration.id)) throw new Error('Growth 依赖形成循环 ' + declaration.id);
    const existing = this.starting.size ? undefined : new Set(this.running.keys());
    const environment = existing ? this.options.soil.checkpoint() : undefined;
    const component = this.seed.enroll(declaration, 'growth');
    this.starting.add(declaration.id);
    try {
      for (const id of declaration.dependencies) {
        const dependency = this.definitions.get(id);
        if (!dependency) throw new Error(declaration.id + ' 缺少必需 Growth ' + id);
        this.start(dependency);
      }
      const endpoints = new Map<string, object>();
      const links = new Map<string, Link>();
      const prepare = <V extends object>(need: Need, environment: boolean): V | undefined => {
        const id = digest(need);
        if (!environment) {
          const link = links.get(id) ?? this.connect(component, need);
          if (link) links.set(id, link);
          return link?.value as V | undefined;
        }
        if (endpoints.has(id)) return endpoints.get(id) as V;
        const endpoint = this.options.soil.bind<V>(this.seed, this.issuer, { consumer: component, need }, need.optional);
        if (endpoint) endpoints.set(id, endpoint);
        return endpoint;
      };
      for (const need of declaration.environment) if (!need.optional) prepare(need, true);
      for (const need of declaration.needs) if (!need.optional) prepare(need, false);
      const endpoint = <V extends object>(contract: Trait<V>, id?: string): V | undefined => {
        const wanted = digest(contract);
        const match = (need: Need) => digest(need.trait) === wanted && need.provider === id;
        const business = declaration.needs.find(match);
        const environment = declaration.environment.find(match);
        if (!business && !environment) throw new Error('未声明 Trait ' + contract.id);
        return prepare<V>(business ?? environment!, Boolean(environment));
      };
      const value = definition.start({
        declaration: structuredClone(declaration),
        use: (contract, id) => {
          const entry = endpoint(contract, id);
          if (!entry) throw new Error('未建立 Trait ' + contract.id);
          return entry;
        },
        optional: endpoint,
        import: (contract, id) => {
          const target = this.definitions.get(id)?.declaration;
          const need = { trait: contract, provider: id };
          if (!target || !allowsImport(declaration, need, {
            id, isolation: target.isolation ?? 'local', kind: 'growth', instance: '', boot: '', evidence: target.evidence ?? '',
          })) throw new Error('提供方超出 Growth 的 Trait 导入范围 ' + id);
          return prepare(need, false)!;
        },
        load: id => {
          if (!declaration.optionalDependencies.includes(id)) throw new Error('未声明可选 Growth ' + id);
          const candidate = this.definitions.get(id);
          if (!candidate) return false;
          this.start(candidate);
          return true;
        },
      });
      this.running.set(declaration.id, { component, value, links });
      if (definition.healthy && !definition.healthy(value)) throw new Error('Growth 健康检查失败 ' + declaration.id);
      return value;
    } catch (error) {
      if (!this.running.has(declaration.id)) {
        try { this.seed.revoke(declaration.id) }
        catch (failure) { this.releaseErrors.push(failure) }
        finally { this.seed.forget(component) }
      }
      if (existing) this.rollback(existing, environment!);
      throw error;
    } finally { this.starting.delete(declaration.id) }
  }

  async replace(consumer: string, contract: Trait, provider: string): Promise<void> {
    if (this.closing) throw new Error('Tree 正在退出');
    const active = this.running.get(consumer);
    const definition = this.definitions.get(consumer);
    const declaration = definition?.declaration;
    const need = declaration?.needs.find(item => digest(item.trait) === digest(contract));
    if (!active || !need || need.provider && need.provider !== provider) throw new Error('提供方超出已声明的选择范围');
    const key = digest(need);
    const previous = active.links.get(key);
    if (previous?.bond.record.provider === provider) return;
    const existing = new Set(this.running.keys());
    const environment = this.options.soil.checkpoint();
    let next: Link;
    try { next = this.connect(active.component, need, provider)! }
    catch (error) {
      this.rollback(existing, environment);
      await Promise.all(this.disposals);
      throw error;
    }
    try {
      const validate = definition?.validateProvider;
      if (validate) {
        const check = await validate(active.value, contract, next.value);
        if (this.closing || this.running.get(consumer) !== active || active.links.get(key) !== previous) {
          throw new Error('绑定在验证候选 Growth 时已改变');
        }
        check();
      }
    } catch (error) {
      next.bond.close();
      if (!existing.has(provider)) await this.releaseUnused(provider);
      throw error;
    }
    active.links.set(key, next);
    if (!previous) return;
    previous.bond.close();
    await this.releaseUnused(previous.bond.record.provider);
  }
  private async releaseUnused(id: string): Promise<void> {
    if (id === this.options.root || this.releasing.has(id)
      || this.seed.facts().some(fact => fact.provider === id && !fact.revoked)
      || [...this.running.keys()].some(other => this.definitions.get(other)?.declaration.dependencies.includes(id))) return;
    const obsolete = this.running.get(id);
    if (!obsolete) return;
    this.releasing.add(id);
    const task = this.releaseGrowths([[id, obsolete]]);
    this.disposals.add(task);
    try {
      const errors = await task;
      if (errors.length) throw new AggregateError(errors, 'Growth 释放失败 ' + id);
    } finally { this.disposals.delete(task) }
  }

  stagePeer<T extends object>(consumer: Declaration, provider: Declaration, contract: Trait<T>, value: T,
    peer: { id: string; transcript: string; remote: string }, lease: number): StagedBond<T> {
    declarationCheck(consumer);
    declarationCheck(provider);
    const using = this.seed.enroll(consumer, 'growth');
    let offering: Component | undefined;
    try {
      offering = this.seed.enroll(provider, 'growth');
      const demand = { consumer: using, need: consumer.needs[0]! };
      const expression = { provider: offering, trait: provider.provides[0]! };
      const receipt = this.issuer.issue(demand, expression);
      const selection: Selection = { id: randomUUID(), candidates: [provider.id], provider: provider.id, reason: 'peer-agreement', receipt: receipt.id };
      const pending = stageEndpoint<T>(this.seed, value, demand, expression, receipt, selection, 'peer', { lease, peer });
      const forget = () => { this.seed.forget(using); this.seed.forget(expression.provider) };
      const stop = this.seed.observe(pending.record.transaction, fact => { if (fact.revoked) { stop(); forget() } });
      return {
        record: pending.record,
        activate: () => pending.activate(),
        close: () => {
          try { pending.close() }
          finally { stop(); forget() }
        },
      };
    } catch (error) {
      this.seed.forget(using);
      if (offering) this.seed.forget(offering);
      throw error;
    }
  }

  close(): Promise<void> {
    if (this.closeTask) return this.closeTask;
    this.closing = true;
    const errors: unknown[] = [];
    for (const [id, entry] of this.running) {
      try { this.definitions.get(id)?.quiesce?.(entry.value) }
      catch (error) { errors.push(error) }
    }
    return this.closeTask = this.release(errors);
  }
  private releaseOrder(active: [string, Mounted][]): [string, Mounted][] {
    const mounted = new Map(active);
    const consumers = new Map<string, Set<string>>();
    const relate = (provider: string, consumer: string) => {
      if (!mounted.has(provider) || !mounted.has(consumer)) return;
      const group = consumers.get(provider) ?? new Set<string>();
      group.add(consumer);
      consumers.set(provider, group);
    };
    for (const [id] of active) for (const dependency of this.definitions.get(id)?.declaration.dependencies ?? []) relate(dependency, id);
    const bonds = this.seed.facts().filter(fact => fact.scope === 'intra-tree' && !fact.revoked);
    for (const fact of bonds) if (!fact.requirement.need.optional) relate(fact.provider, fact.consumer);
    const reaches = (from: string, to: string, visited = new Set<string>()): boolean => {
      if (from === to) return true;
      if (visited.has(from)) return false;
      visited.add(from);
      return [...(consumers.get(from) ?? [])].some(next => reaches(next, to, visited));
    };
    for (const fact of bonds) {
      if (fact.requirement.need.optional && !reaches(fact.consumer, fact.provider)) relate(fact.provider, fact.consumer);
    }
    for (const [id] of active) {
      for (const dependency of this.definitions.get(id)?.declaration.optionalDependencies ?? []) {
        if (!reaches(id, dependency)) relate(dependency, id);
      }
    }
    const ordered: [string, Mounted][] = [];
    const visited = new Set<string>();
    const visit = (id: string) => {
      if (visited.has(id)) return;
      visited.add(id);
      for (const consumer of consumers.get(id) ?? []) visit(consumer);
      ordered.push([id, mounted.get(id)!]);
    };
    for (const [id] of [...active].reverse()) visit(id);
    return ordered;
  }
  private rollback(existing: Set<string>, environment: Set<string>): void {
    const inserted = this.releaseOrder([...this.running].filter(([id]) => !existing.has(id)));
    const releaseEnvironment = this.options.soil.prepareRelease(this.seed, environment);
    for (const [id] of inserted) { this.running.delete(id); this.releasing.add(id) }
    const task = this.releaseGrowths(inserted).then(async errors => {
      this.releaseErrors.push(...errors);
      try { await releaseEnvironment() }
      catch (error) { this.releaseErrors.push(error) }
    });
    this.disposals.add(task);
    void task.then(() => this.disposals.delete(task));
  }
  private async releaseGrowths(items: [string, Mounted][]): Promise<unknown[]> {
    const errors: unknown[] = [];
    for (const [id, entry] of items) {
      try { await this.definitions.get(id)?.release?.(entry.value) }
      catch (error) { errors.push(error) }
      try { this.seed.revoke(id) } catch (error) { errors.push(error) }
      this.seed.forget(entry.component);
      this.running.delete(id);
      this.releasing.delete(id);
    }
    return errors;
  }
  private async release(errors: unknown[]): Promise<void> {
    await Promise.all(this.disposals);
    errors.push(...this.releaseErrors, ...await this.releaseGrowths(this.releaseOrder([...this.running])));
    try { await this.options.soil.close(this.seed) } catch (error) { errors.push(error) }
    try { this.seed.close() } catch (error) { errors.push(error) }
    if (errors.length) throw new AggregateError(errors, '一个或多个组件退出失败');
  }
}
