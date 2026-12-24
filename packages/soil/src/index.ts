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
import { ActivityScope, type Activities, bindEndpoint } from '@mokrew/bond';
import type { Seed } from '@mokrew/seed';
import { traitValue, compatible, declarationCheck, digest } from '@mokrew/trait';
import type { Component, Declaration, ReceiptIssuer, Requirement, Selection, Trait } from '@mokrew/trait';

export interface SandContext extends Activities {
  use<T extends object>(trait: Trait<T>): T;
}
export interface Sand<T extends object = object> {
  readonly declaration: Declaration;
  open(context: SandContext): T;
  close?(value: T): void | Promise<void>;
}
interface Active {
  activity: ActivityScope;
  sand: Sand;
  instance: Component;
  value: object;
}

export class Soil {
  private readonly definitions = new Map<string, Sand>();
  private readonly mounted = new Map<string, Active>();
  private readonly pending = new Set<string>();
  private readonly releasing = new Set<string>();

  constructor(sands: readonly Sand[], private readonly choices: Readonly<Record<string, string>> = {}) {
    for (const sand of sands) {
      declarationCheck(sand.declaration);
      if (this.definitions.has(sand.declaration.id)) throw new Error('重复的 Sand ' + sand.declaration.id);
      this.definitions.set(sand.declaration.id, sand);
    }
  }
  declarations(): Declaration[] { return [...this.definitions.values()].map(entry => entry.declaration) }
  checkpoint(): Set<string> { return new Set(this.mounted.keys()) }

  bind<T extends object>(seed: Seed, issuer: ReceiptIssuer, requirement: Requirement<T>, optional = false): T | undefined {
    const { need } = requirement;
    const configured = need.provider ?? this.choices[need.trait.id];
    const candidates = [...this.definitions.values()].flatMap(sand => {
      const declaration = sand.declaration;
      const component: Component = { id: declaration.id, definition: declaration.id, kind: 'sand', evidence: '', instance: '', boot: '',
        isolation: declaration.isolation ?? 'local' };
      return declaration.provides.filter(expression => compatible(need, expression, component)).map(trait => ({ sand, trait }));
    });
    const matches = configured ? candidates.filter(entry => entry.sand.declaration.id === configured) : candidates;
    if (optional && !configured && !matches.length) return undefined;
    const picked = matches[0];
    if (!picked || matches.length !== 1) throw new Error((matches.length ? '环境 Trait 提供方有歧义 ' : '找不到环境 Trait 提供方 ') + need.trait.id);
    const opened = this.open(seed, issuer, picked.sand);
    const expression = { provider: opened.instance, trait: picked.trait };
    const receipt = issuer.issue(requirement, expression);
    const selection: Selection = { id: randomUUID(), candidates: candidates.map(item => item.sand.declaration.id), provider: opened.instance.id,
      reason: configured ? 'configured' : 'sole-candidate', receipt: receipt.id };
    return bindEndpoint<T>(seed, opened.value, requirement, expression, receipt, selection, 'environment');
  }
  private open(seed: Seed, issuer: ReceiptIssuer, sand: Sand): Active {
    const id = sand.declaration.id;
    if (this.releasing.has(id)) throw new Error('Sand 正在回收 ' + id);
    const cached = this.mounted.get(id);
    if (cached) return cached;
    if (this.pending.has(id)) throw new Error('Sand 依赖形成循环 ' + id);
    const component = seed.enroll(sand.declaration, 'sand');
    const activity = new ActivityScope();
    this.pending.add(id);
    try {
      const bound = new Map<string, object>();
      const use = <T extends object>(contract: Trait<T>): T => {
        const need = sand.declaration.environment.find(item => digest(item.trait) === digest(contract));
        if (!need) throw new Error('Sand 未声明环境 Trait ' + contract.id);
        const endpoint = bound.get(contract.id) ?? this.bind(seed, issuer, { consumer: component, need });
        if (!endpoint) throw new Error('Sand 无法取得环境 Trait ' + contract.id);
        bound.set(contract.id, endpoint);
        return traitValue(endpoint, contract);
      };
      for (const { trait, optional } of sand.declaration.environment) if (!optional) use(trait);
      const opened = { sand, instance: component, activity, value: sand.open({ use, shared: activity.shared, hold: activity.hold }) };
      this.mounted.set(id, opened);
      return opened;
    } catch (error) {
      void activity.close();
      try { seed.revoke(component) }
      finally { seed.forget(component) }
      throw error;
    } finally { this.pending.delete(id) }
  }
  prepareRelease(seed: Seed, keep = new Set<string>()): () => Promise<void> {
    const items = [...this.mounted].reverse().filter(([id]) => !keep.has(id) && !this.releasing.has(id));
    for (const [id] of items) this.releasing.add(id);
    return () => this.release(seed, items);
  }
  async releaseUnused(seed: Seed): Promise<void> {
    const facts = seed.facts().filter(fact => fact.scope === 'environment' && !fact.revoked);
    const keep = new Set<string>();
    const retain = (id: string) => {
      if (keep.has(id)) return;
      keep.add(id);
      for (const fact of facts) if (fact.consumer === id) retain(fact.provider);
    };
    for (const fact of facts) if (fact.requirement.consumer.kind === 'growth') retain(fact.provider);
    await this.prepareRelease(seed, keep)();
  }
  close(seed: Seed): Promise<void> { return this.prepareRelease(seed)() }
  private async release(seed: Seed, items: [string, Active][]): Promise<void> {
    const errors: unknown[] = [];
    for (const [id, entry] of items) {
      await entry.activity.close();
      try { await entry.sand.close?.(entry.value) }
      catch (error) { errors.push(error) }
      try { seed.revoke(entry.instance) } catch (error) { errors.push(error) }
      seed.forget(entry.instance);
      this.mounted.delete(id);
      this.releasing.delete(id);
    }
    if (errors.length) throw new AggregateError(errors, 'Sand 释放失败');
  }
}
