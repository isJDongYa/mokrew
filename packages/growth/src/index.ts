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
import { randomUUID } from 'node:crypto';
import { ActivityScope, type Activities, stageEndpoint } from '@mokrew/bond';
import type { CandidateBond, StagedBond } from '@mokrew/bond';
import type { Seed } from '@mokrew/seed';
import type { Soil } from '@mokrew/soil';
import { traitValue, allowsImport, compatible, composition, declarationCheck, digest, localProvider, visible } from '@mokrew/trait';
import type { Component, Declaration, Need, Placement, ReceiptIssuer, Selection, Trait } from '@mokrew/trait';

export { trait } from '@mokrew/trait';
export type { Declaration, Need, Trait } from '@mokrew/trait';
export type { Seed } from '@mokrew/seed';

export interface Wiring extends Activities {
  readonly declaration: Declaration;
  use<T extends object>(contract: Trait<T>, provider?: string): T;
  available(contract: Trait, provider?: string): boolean;
  keys(contract: Trait): readonly string[];
  select<T extends object>(contract: Trait<T>, key: string): T | undefined;
  optional<T extends object>(contract: Trait<T>, provider?: string): T | undefined;
  import<T extends object>(contract: Trait<T>, provider: string): T;
  load(id: string): boolean;
}
export interface Growth<T extends object> {
  child?(declaration: Declaration, name: string): Growth<object>;
  readonly declaration: Declaration;
  start(wiring: Wiring): T;
  healthy?(instance: T): boolean;
  quiesce?(instance: T): void;
  validateProvider?(instance: T, contract: Trait, candidate: object): Promise<() => void>;
  // Runs after the commit while the outgoing endpoint is still usable for
  // consumer-specific cleanup. Other clients may keep its provider alive.
  providerReplaced?(instance: T, contract: Trait, previous: object, current: object): void;
  release?(instance: T): void | Promise<void>;
}
interface Link { value: object; bond: StagedBond<object>; selectable?: boolean }
interface Mounted {
  activity: ActivityScope;
  component: Component;
  value: object;
  links: Map<string, Link>;
  loaded: Set<string>;
  pinned: boolean;
}
interface TreeOptions {
  seed: Seed;
  issuer: ReceiptIssuer;
  root?: string;
  soil: Soil;
  choices?: Readonly<Record<string, string>>;
  installed?: ReadonlySet<string>;
}

export class Tree {
  readonly seed: Seed;
  private readonly issuer: ReceiptIssuer;
  private readonly positions = new Map<string, Placement>();
  private readonly definitions = new Map<string, Growth<object>>();
  private readonly running = new Map<string, Mounted>();
  private readonly starting = new Map<string, Component>();
  private readonly replacing = new Set<string>();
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
    const plan = composition(definition.declaration);
    const pending = new Map<string, Growth<object>>();
    for (const slot of plan) {
      if (this.closing || this.definitions.has(slot.position)) throw new Error('Growth 重复或 Tree 正在退出 ' + slot.position);
      const child = slot.parent ? pending.get(slot.parent)?.child?.(structuredClone(slot.declaration), slot.name) : definition;
      if (!child || slot.parent && digest(child.declaration) !== digest(slot.declaration)) {
        throw new Error('Growth 组成入口与声明不符 ' + slot.position);
      }
      pending.set(slot.position, child);
    }
    this.seed.register(definition.declaration);
    for (const slot of plan) {
      const child = pending.get(slot.position);
      if (!child) throw new Error('Growth 未登记 ' + slot.position);
      this.positions.set(slot.position, slot);
      this.definitions.set(slot.position, child);
    }
    return definition;
  }
  /** Only the lifecycle owner may detach its published endpoints. Other holders
   * must finish or explicitly switch provider before a definition can leave. */
  async unmount(id: string, owner: string): Promise<void> {
    if (this.closing || id === this.options.root || this.positions.get(id)?.parent || !this.definitions.has(id)) {
      throw new Error('不能移除当前 Growth ' + id);
    }
    const belongs = (key: string) => key === id || key.startsWith(id + '/');
    if ([...this.releasing].some(belongs)) await Promise.all(this.disposals);
    const retiring = [...this.running].filter(([key]) => belongs(key));
    const imports: [Mounted, string, Link][] = [];
    for (const [key, instance] of this.running) {
      if (belongs(key)) continue;
      if ([...instance.loaded].some(belongs)) throw new Error('Growth 仍被依赖 ' + key);
      for (const [name, link] of instance.links) {
        if (!belongs(link.bond.record.provider)) continue;
        if (key !== owner && !link.selectable) {
          throw new Error('Growth 仍被使用 ' + key);
        }
        imports.push([instance, name, link]);
      }
    }
    if ([...this.starting.keys(), ...this.releasing].some(belongs)) throw new Error('Growth 正在切换 ' + id);
    for (const [instance, name, link] of imports) { instance.links.delete(name); link.bond.close() }
    for (const [key, instance] of retiring) {
      this.releasing.add(key);
      try { this.definitions.get(key)?.quiesce?.(instance.value) } catch (error) { this.releaseErrors.push(error) }
    }
    const task = this.releaseGrowths(this.releaseOrder(retiring));
    this.disposals.add(task);
    try {
      this.releaseErrors.push(...await task);
      this.seed.unregister(id);
      for (const key of this.positions.keys()) if (belongs(key)) {
        this.positions.delete(key);
        this.definitions.delete(key);
      }
      await this.options.soil.releaseUnused(this.seed);
    } finally { this.disposals.delete(task) }
  }
  declarations(): Declaration[] {
    return [...this.positions.values()].filter(slot => !slot.parent).map(({ declaration }) => {
      const external = (id: string) => !this.positions.get(id)?.parent;
      const { resources: _resources, ...publicPart } = declaration;
      return structuredClone({ ...publicPart,
        needs: declaration.needs.filter(need => !need.provider || external(need.provider)),
        dependencies: declaration.dependencies.filter(external),
        optionalDependencies: declaration.optionalDependencies.filter(external),
      });
    });
  }
  instances(): Component[] {
    return [...this.running.values()].filter(item => !item.component.parent).map(item => ({ ...item.component }));
  }
  startById(id: string): object {
    const selected = this.definitions.get(id);
    if (!selected || this.positions.get(id)?.parent) throw new Error('找不到已装配的 Growth ' + id);
    return this.start(selected);
  }
  private provider(consumer: Component, need: Need, choice?: string, key?: string) {
    const installed = this.options.installed;
    const preferred = !key && !choice && !need.provider && installed?.has(consumer.id)
      ? this.seed.selected({ consumer, need }) : undefined;
    const restored = preferred && installed?.has(preferred) ? preferred : undefined;
    const configured = need.provider ?? choice ?? restored ?? this.options.choices?.[need.trait.id];
    const source = this.positions.get(consumer.id);
    const candidates = [...this.positions.values()].flatMap(slot => {
      const { declaration, position } = slot;
      if (!visible(source, slot, need.trait)) return [];
      // Process-only providers cannot silently satisfy a native consumer's optional need.
      if (declaration.isolation === 'process' && consumer.isolation !== 'process' && !need.provider
        && !need.isolation && configured !== position) return [];
      const component = { id: position, isolation: declaration.isolation ?? 'local' };
      return declaration.provides.filter(expression => (key === undefined || key === expression.key) && compatible(need, expression, component)).map(trait => ({ position, trait }));
    });
    const eligible = configured ? candidates.filter(entry => entry.position === configured) : candidates;
    if (!eligible.length && need.optional && !configured) return undefined;
    const selected = eligible[0];
    if (!selected || eligible.length !== 1) throw new Error((eligible.length ? 'Trait 提供方有歧义 ' : '缺少 Trait 提供方 ') + need.trait.id);
    const replacement = choice && installed?.has(consumer.id) && installed.has(choice);
    const reason: Selection['reason'] = replacement ? 'replacement' : restored ? 'restored' :
      configured ? 'configured' : 'sole-candidate';
    return { ...selected, candidates: candidates.map(item => item.position), reason };
  }
  private connect(consumer: Component, need: Need, key?: string): Link | undefined {
    const existing = new Set(this.running.keys());
    const environment = this.options.soil.checkpoint();
    try {
      const bond = this.stage(consumer, need, undefined, key);
      return bond ? { bond, value: bond.activate(), selectable: key !== undefined } : undefined;
    } catch (error) {
      this.rollback(existing, environment);
      throw error;
    }
  }
  private stage(consumer: Component, need: Need, choice?: string, key?: string): CandidateBond<object> | undefined {
    const selected = this.provider(consumer, need, choice, key);
    if (!selected) return undefined;
    const value = this.startAt(selected.position);
    const requirement = { consumer, need };
    const expression = { provider: this.mounted(selected.position).component, trait: selected.trait };
    const receipt = this.issuer.issue(requirement, expression);
    const selection: Selection = { id: randomUUID(), candidates: selected.candidates, provider: expression.provider.id,
      reason: selected.reason, receipt: receipt.id };
    return stageEndpoint<object>(this.seed, value, requirement, expression, receipt, selection, 'intra-tree');
  }

  start<T extends object>(definition: Growth<T>): T;
  start(definition: Growth<object>): object {
    const id = definition.declaration.id;
    if (this.definitions.get(id) !== definition || this.positions.get(id)?.parent) throw new Error('Growth 未登记 ' + id);
    const value = this.startAt(id);
    this.mounted(id).pinned = true;
    return value;
  }
  private mounted(position: string): Mounted {
    const active = this.running.get(position);
    if (!active) throw new Error('Growth 未启动 ' + position);
    return active;
  }
  private startAt(position: string): object {
    if (this.closing) throw new Error('Tree 正在退出');
    const definition = this.definitions.get(position);
    const declaration = this.positions.get(position)?.declaration;
    if (!definition || !declaration) throw new Error('Growth 未登记 ' + position);
    if (this.releasing.has(position)) throw new Error('Growth 正在回收 ' + position);
    const active = this.running.get(position);
    if (active) return active.value;
    if (this.starting.has(position)) throw new Error('Growth 依赖形成循环 ' + position);
    const existing = new Set(this.running.keys());
    const environment = this.options.soil.checkpoint();
    const component = this.seed.enroll(declaration, 'growth', position);
    const activity = new ActivityScope();
    this.starting.set(position, component);
    try {
      const loaded = new Set(declaration.dependencies);
      for (const id of loaded) {
        const dependency = this.definitions.get(id);
        if (!dependency) throw new Error(position + ' 缺少必需 Growth ' + id);
        this.startAt(id);
      }
      const check = () => {
        if (this.closing || this.releasing.has(position)
          || this.starting.get(position) !== component && this.running.get(position)?.component !== component) throw new Error('Growth 已退出');
      };
      const endpoints = new Map<string, object>();
      const links = new Map<string, Link>();
      const prepare = (need: Need, environment: boolean): object | undefined => {
        // Release hooks may use an existing bond to close their own sessions.
        // They may not open a new one once shutdown has begun.
        const id = digest(need);
        if (!environment) {
          const active = links.get(id);
          if (active) return active.value;
          check();
          const link = this.connect(component, need);
          if (link) links.set(id, link);
          return link?.value;
        }
        if (endpoints.has(id)) return endpoints.get(id);
        check();
        const endpoint = this.options.soil.bind(this.seed, this.issuer, { consumer: component, need }, need.optional);
        if (endpoint) endpoints.set(id, endpoint);
        return endpoint;
      };
      for (const need of declaration.environment) if (!need.optional) prepare(need, true);
      for (const need of declaration.needs) if (!need.optional) prepare(need, false);
      const endpoint = <V extends object>(contract: Trait<V>, id?: string): V | undefined => {
        const wanted = digest(contract);
        if (id) id = localProvider(position, id);
        const match = (need: Need) => digest(need.trait) === wanted && need.provider === id;
        const business = declaration.needs.find(match);
        const environment = declaration.environment.find(match);
        const need = business ?? environment;
        if (!need) throw new Error('未声明 Trait ' + contract.id);
        const value = prepare(need, Boolean(environment));
        return value && traitValue(value, contract);
      };
      const value = definition.start({
        declaration: structuredClone(declaration), shared: activity.shared, hold: activity.hold,
        use: (contract, id) => {
          const entry = endpoint(contract, id);
          if (!entry) throw new Error('未建立 Trait ' + contract.id);
          return entry;
        },
        optional: endpoint,
        available: (contract, id) => {
          check();
          if (id) id = localProvider(position, id);
          const need = declaration.needs.find(item => item.provider === id && digest(item.trait) === digest(contract));
          if (!need) throw new Error('未声明 Trait ' + contract.id);
          return Boolean(this.provider(component, need));
        },
        keys: contract => {
          check();
          const need = declaration.needs.find(item => item.optional && !item.provider && digest(item.trait) === digest(contract));
          if (!need) throw new Error('未声明的按键选配 ' + contract.id);
          const keys = new Set<string>();
          for (const slot of this.positions.values()) for (const expression of slot.declaration.provides) {
            if (expression.id === contract.id && expression.key && this.provider(component, need, undefined, expression.key)) {
              keys.add(expression.key);
            }
          }
          return [...keys].sort();
        },
        select: <V extends object>(contract: Trait<V>, key: string) => {
          const need = declaration.needs.find(item => item.optional && !item.provider && digest(item.trait) === digest(contract));
          if (!need || !/^[a-z][a-z0-9-]{0,63}$/u.test(key)) throw new Error('未声明的按键选配 ' + contract.id);
          const id = digest([need, key]);
          const current = links.get(id);
          if (current) return traitValue(current.value, contract);
          check();
          const link = this.connect(component, need, key);
          if (link) links.set(id, link);
          return link && traitValue(link.value, contract);
        },
        import: <V extends object>(contract: Trait<V>, id: string) => {
          id = localProvider(position, id);
          const target = this.positions.get(id)?.declaration;
          const need = { trait: contract, provider: id };
          if (!target || !allowsImport(declaration, need, {
            id, isolation: target.isolation ?? 'local',
          })) throw new Error('提供方超出 Growth 的 Trait 导入范围 ' + id);
          const endpoint = prepare(need, false);
          if (!endpoint) throw new Error('缺少 Trait 提供方 ' + contract.id);
          return traitValue(endpoint, contract);
        },
        load: id => {
          check();
          id = localProvider(position, id);
          if (!declaration.optionalDependencies.includes(id)) throw new Error('未声明可选 Growth ' + id);
          const candidate = this.definitions.get(id);
          if (!candidate) return false;
          this.startAt(id);
          loaded.add(id);
          return true;
        },
      });
      this.running.set(position, { component, value, links, loaded, activity, pinned: false });
      if (definition.healthy && !definition.healthy(value)) throw new Error('Growth 健康检查失败 ' + position);
      return value;
    } catch (error) {
      if (!this.running.has(position)) {
        const task = activity.close();
        this.disposals.add(task);
        void task.finally(() => this.disposals.delete(task));
        try { this.seed.revoke(component) }
        catch (failure) { this.releaseErrors.push(failure) }
        finally { this.seed.forget(component) }
      }
      this.rollback(existing, environment);
      throw error;
    } finally { this.starting.delete(position) }
  }

  async replace(consumer: string, contract: Trait, provider: string): Promise<void> {
    if (this.closing) throw new Error('Tree 正在退出');
    const active = this.running.get(consumer);
    const definition = this.definitions.get(consumer);
    const slot = this.positions.get(consumer);
    if (slot?.parent) throw new Error('禁止从外部更替内部联结');
    const declaration = slot?.declaration;
    const need = declaration?.needs.find(item => digest(item.trait) === digest(contract));
    if (!active || !definition || !need || need.provider && need.provider !== provider) throw new Error('提供方超出已声明的选择范围');
    const key = digest(need);
    const previous = active.links.get(key);
    if (previous?.bond.record.provider === provider) return;
    const change = digest([active.component.instance, key, provider]);
    if (this.replacing.has(change)) throw new Error('正在验证相同的候选 Growth');
    this.replacing.add(change);
    try { await this.replaceLink(active, need, key, provider, previous, definition) }
    finally { this.replacing.delete(change) }
  }
  private async replaceLink(active: Mounted, need: Need, key: string, provider: string,
    previous: Link | undefined, definition: Growth<object>): Promise<void> {
    const consumer = active.component.id;
    const contract = need.trait;
    const existing = new Set(this.running.keys());
    const environment = this.options.soil.checkpoint();
    let candidate: CandidateBond<object>;
    let nextValue: object;
    try {
      const staged = this.stage(active.component, need, provider);
      if (!staged) throw new Error('缺少 Trait 提供方 ' + contract.id);
      candidate = staged;
    }
    catch (error) {
      this.rollback(existing, environment);
      await Promise.all(this.disposals);
      throw error;
    }
    try {
      const validate = definition.validateProvider;
      const check = validate && await candidate.validate(value => validate(active.value, contract, value));
      if (this.closing || this.running.get(consumer) !== active || active.links.get(key) !== previous) {
        throw new Error('绑定在验证候选 Growth 时已改变');
      }
      check?.();
      nextValue = candidate.activate();
      active.links.set(key, { bond: candidate, value: nextValue });
    } catch (error) {
      candidate.close();
      await this.releaseUnused(provider);
      throw error;
    }
    if (!previous) return;
    try { definition.providerReplaced?.(active.value, contract, previous.value, nextValue) }
    catch (error) { this.releaseErrors.push(error) }
    finally { previous.bond.close() }
    await this.releaseUnused(previous.bond.record.provider);
  }
  private async releaseUnused(id: string): Promise<void> {
    const obsolete = this.running.get(id);
    if (!obsolete || obsolete.pinned || id === this.options.root || this.releasing.has(id)
      || this.seed.facts().some(fact => fact.provider === id && !fact.revoked)
      || [...this.running.values()].some(item => item.loaded.has(id))) return;
    const dependencies = new Set([...obsolete.loaded, ...[...obsolete.links.values()].map(link => link.bond.record.provider)]);
    this.releasing.add(id);
    const task = this.releaseGrowths([[id, obsolete]]);
    this.disposals.add(task);
    try {
      const errors = await task;
      for (const dependency of dependencies) await this.releaseUnused(dependency);
      await this.options.soil.releaseUnused(this.seed);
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
      const need = consumer.needs[0], trait = provider.provides[0];
      if (!need || !trait) throw new Error('对等连接缺少 Trait 声明');
      if (digest(need.trait) !== digest(contract)) throw new Error('对等连接与请求的 Trait 不符');
      const demand = { consumer: using, need: { ...need, trait: contract } };
      const expression = { provider: offering, trait };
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
    for (const [id, item] of active) for (const dependency of item.loaded) relate(dependency, id);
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
    const ordered: [string, Mounted][] = [];
    const visited = new Set<string>();
    const visit = (id: string) => {
      if (visited.has(id)) return;
      visited.add(id);
      for (const consumer of consumers.get(id) ?? []) visit(consumer);
      const item = mounted.get(id);
      if (item) ordered.push([id, item]);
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
      await entry.activity.close();
      try { await this.definitions.get(id)?.release?.(entry.value) }
      catch (error) { errors.push(error) }
      try { this.seed.revoke(entry.component) } catch (error) { errors.push(error) }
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
