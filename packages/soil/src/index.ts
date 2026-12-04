import { randomUUID } from 'node:crypto';
import { bindEndpoint } from '@mokrew/bond';
import type { Seed } from '@mokrew/seed';
import { compatible, declarationCheck, digest } from '@mokrew/trait';
import type { Component, Declaration, Need, ReceiptIssuer, Requirement, Selection, Trait } from '@mokrew/trait';

interface SandContext {
  use<T extends object>(trait: Trait<T>): T;
}
export interface Sand<T extends object = object> {
  readonly declaration: Declaration;
  open(context: SandContext): T;
  close?(value: T): void | Promise<void>;
}
interface Active {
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

  bind<T extends object>(seed: Seed, issuer: ReceiptIssuer, requirement: Requirement, optional = false): T | undefined {
    const { need } = requirement;
    const configured = need.provider ?? this.choices[need.trait.id];
    const candidates = [...this.definitions.values()].flatMap(sand => {
      const declaration = sand.declaration;
      const component: Component = { id: declaration.id, kind: 'sand', evidence: '', instance: '', boot: '',
        isolation: declaration.isolation ?? 'local' };
      return declaration.provides.filter(expression => compatible(need, expression, component)).map(trait => ({ sand, trait }));
    });
    const matches = configured ? candidates.filter(entry => entry.sand.declaration.id === configured) : candidates;
    if (optional && !configured && !matches.length) return undefined;
    if (matches.length !== 1) throw new Error((matches.length ? '环境 Trait 提供方有歧义 ' : '找不到环境 Trait 提供方 ') + need.trait.id);
    const picked = matches[0]!;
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
    this.pending.add(id);
    try {
      const bound = new Map<string, object>();
      const use = <T extends object>(contract: Trait<T>): T => {
        const need = sand.declaration.environment.find(item => digest(item.trait) === digest(contract));
        if (!need) throw new Error('Sand 未声明环境 Trait ' + contract.id);
        const endpoint = (bound.get(contract.id) as T | undefined) ?? this.bind<T>(seed, issuer, { consumer: component, need });
        if (!endpoint) throw new Error('Sand 无法取得环境 Trait ' + contract.id);
        bound.set(contract.id, endpoint);
        return endpoint;
      };
      for (const { trait, optional } of sand.declaration.environment) if (!optional) use(trait);
      const opened = { sand, instance: component, value: sand.open({ use }) };
      this.mounted.set(id, opened);
      return opened;
    } catch (error) {
      try { seed.revoke(component.id) }
      finally { seed.forget(component) }
      throw error;
    } finally { this.pending.delete(id) }
  }
  prepareRelease(seed: Seed, keep = new Set<string>()): () => Promise<void> {
    const items = [...this.mounted].reverse().filter(([id]) => !keep.has(id) && !this.releasing.has(id));
    for (const [id] of items) this.releasing.add(id);
    return () => this.release(seed, items);
  }
  close(seed: Seed): Promise<void> { return this.prepareRelease(seed)() }
  private async release(seed: Seed, items: [string, Active][]): Promise<void> {
    const errors: unknown[] = [];
    for (const [id, entry] of items) {
      try { await entry.sand.close?.(entry.value) }
      catch (error) { errors.push(error) }
      try { seed.revoke(id) } catch (error) { errors.push(error) }
      seed.forget(entry.instance);
      this.mounted.delete(id);
      this.releasing.delete(id);
    }
    if (errors.length) throw new AggregateError(errors, 'Sand 释放失败');
  }
}
