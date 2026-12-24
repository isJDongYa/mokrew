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
import type { GrowthCatalogue } from './catalogue.js';
import type { Store } from '@mokrew/storage';
import type { Declaration, Trait } from '@mokrew/trait';
import type { Growth, Tree, Wiring } from './index.js';

export interface GrowthContext { readonly version: string }
export interface StorageContext extends GrowthContext { readonly store: Store; readonly skillRoots?: () => string[]; readonly projectedDocuments?: string }
export interface EntryContext extends StorageContext {
  readonly tree: Pick<Tree, 'declarations' | 'instances'> & {
    readonly seed: Pick<Tree['seed'], 'tree' | 'incarnation' | 'identity'>;
  };
}
export interface ExtensionContext extends StorageContext {
  readonly catalogue: GrowthCatalogue;
  readonly tree: Pick<Tree, 'register' | 'unmount' | 'startById' | 'instances'> & { facts: Tree['seed']['facts'] };
}
export interface PeerContext extends StorageContext {
  readonly tree: Pick<Tree, 'stagePeer'> & { readonly seed: Pick<Tree['seed'], 'tree' | 'incarnation'> };
}
export interface RootContext extends GrowthContext { install(): void }
export interface ResourceContext extends GrowthContext { readResource(file: string): Uint8Array }
export type Access = 'storage' | 'inspect' | 'extensions' | 'peers';

export function contextFor(version: string, access: readonly Access[], tree: Tree, store: Store, catalogue?: GrowthCatalogue): GrowthContext {
  const identity = { tree: tree.seed.tree, incarnation: tree.seed.incarnation };
  const methods = {
    ...(access.includes('inspect') && {
      declarations: tree.declarations.bind(tree), instances: tree.instances.bind(tree),
      seed: Object.freeze({ ...identity, identity: tree.seed.identity.bind(tree.seed) }),
    }),
    ...(access.includes('extensions') && { register: tree.register.bind(tree), unmount: tree.unmount.bind(tree),
      startById: tree.startById.bind(tree), instances: tree.instances.bind(tree), facts: tree.seed.facts.bind(tree.seed) }),
    ...(access.includes('peers') && { stagePeer: tree.stagePeer.bind(tree), seed: Object.freeze(identity) }),
  };
  return Object.freeze({ version, ...(access.includes('storage') && { store, skillRoots: () => catalogue?.skillRoots() ?? [], projectedDocuments: catalogue?.projectedDocuments }),
    ...(access.includes('extensions') && { catalogue }),
    ...(Object.keys(methods).length && { tree: Object.freeze(methods) }) });
}

export interface GrowthModule {
  start(wiring: Wiring, context: GrowthContext): object;
  healthy?(instance: object): boolean;
  quiesce?(instance: object): void;
  validateProvider?(instance: object, contract: Trait, candidate: object): Promise<() => void>;
  providerReplaced?: Growth<object>['providerReplaced'];
  release?(instance: object): void | Promise<void>;
}
export function isGrowthModule(value: unknown): value is GrowthModule {
  if (!value || typeof value !== 'object' || !('start' in value) || typeof value.start !== 'function') return false;
  return (!('healthy' in value) || value.healthy === undefined || typeof value.healthy === 'function')
    && (!('quiesce' in value) || value.quiesce === undefined || typeof value.quiesce === 'function')
    && (!('validateProvider' in value) || value.validateProvider === undefined || typeof value.validateProvider === 'function')
    && (!('providerReplaced' in value) || value.providerReplaced === undefined || typeof value.providerReplaced === 'function')
    && (!('release' in value) || value.release === undefined || typeof value.release === 'function');
}

export interface GrowthMaterial {
  readonly declaration: Declaration;
  load(entry: string): GrowthModule;
  readResource?(file: string): Uint8Array;
  readScript?(entry: string, file: string): Uint8Array | undefined;
}

export function definition(material: GrowthMaterial, context: GrowthContext): Growth<object> {
  return moduleAt(material, material.declaration, context);
}

function moduleAt(material: GrowthMaterial, declaration: Declaration, context: GrowthContext): Growth<object> {
  const files = new Set(declaration.resources ?? []);
  const local = files.size ? Object.freeze({ ...context, readResource(file: string) {
    if (!files.has(file) || !material.readResource) throw new Error('未授权的组件材料');
    return material.readResource(file);
  } }) : context;
  let implementation: GrowthModule | undefined;
  return {
    declaration,
    child: child => moduleAt(material, child, Object.freeze({ version: context.version })),
    start(wiring) {
      // A browser module is never evaluated in the host process. Its only server endpoint
      // reads the statically resolved, verified graph for this specific placement.
      if (declaration.browser?.clientOnly) {
        const readScript = material.readScript?.bind(material);
        if (!readScript) throw new Error('浏览器脚本未安装 ' + declaration.id);
        return { script: (file: string) => readScript(declaration.entry, file) };
      }
      implementation = material.load(declaration.entry);
      if (typeof implementation.start !== 'function') throw new Error('Growth 缺少启动入口 ' + declaration.id);
      const owner = implementation.start(wiring, local);
      if (!owner || typeof owner !== 'object') throw new Error('Growth 启动未返回端点 ' + declaration.id);
      return owner;
    },
    healthy: owner => implementation?.healthy?.(owner) ?? true,
    quiesce: owner => implementation?.quiesce?.(owner),
    validateProvider: async (owner, contract, candidate) =>
      await implementation?.validateProvider?.(owner, contract, candidate) ?? (() => {}),
    providerReplaced: (owner, contract, previous, current) =>
      implementation?.providerReplaced?.(owner, contract, previous, current),
    release: owner => implementation?.release?.(owner),
  };
}
