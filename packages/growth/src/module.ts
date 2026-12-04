import type { Store } from '@mokrew/storage';
import type { Declaration, Trait } from '@mokrew/trait';
import type { Growth, Tree, Wiring } from './index.js';

export interface GrowthContext {
  readonly store: Store;
  readonly tree: Tree;
  readonly version: string;
}
export interface RootContext extends GrowthContext {
  readonly installed: readonly GrowthMaterial[];
}
interface GrowthModule {
  start(wiring: Wiring, context: GrowthContext): object;
  healthy?(instance: object): boolean;
  quiesce?(instance: object): void;
  validateProvider?(instance: object, contract: Trait, candidate: object): Promise<() => void>;
  release?(instance: object): void | Promise<void>;
}
export interface GrowthMaterial {
  readonly declaration: Declaration;
  load(): GrowthModule;
}

export function definition(material: GrowthMaterial, context: GrowthContext | RootContext): Growth<object> {
  let implementation: GrowthModule | undefined;
  return {
    declaration: material.declaration,
    start(wiring) {
      implementation = material.load();
      if (typeof implementation.start !== 'function') throw new Error('Growth 缺少启动入口 ' + material.declaration.id);
      const owner = implementation.start(wiring, context);
      if (!owner || typeof owner !== 'object') throw new Error('Growth 启动未返回端点 ' + material.declaration.id);
      return owner;
    },
    healthy: owner => implementation?.healthy?.(owner) ?? true,
    quiesce: owner => implementation?.quiesce?.(owner),
    validateProvider: async (owner, contract, candidate) =>
      await implementation?.validateProvider?.(owner, contract, candidate) ?? (() => {}),
    release: owner => implementation?.release?.(owner),
  };
}
