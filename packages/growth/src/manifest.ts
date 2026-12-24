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
import { composition, digest } from '@mokrew/trait';
import type { Declaration } from '@mokrew/trait';

export function list<T extends readonly unknown[]>(value: T | null | undefined): value is T;
export function list(value: unknown): value is unknown[];
export function list(value: unknown): value is unknown[] {
  return Array.isArray(value);
}

type Exports = string | Readonly<Record<string, string | { default?: string }>>;
export type PackageIdentity = {
  license?: string;
  name: string;
  version: string;
  exports?: Exports;
  dependencies?: Record<string, string>;
  mokrew?: { document?: { format: string; selector: string } };
};

function object(value: unknown): value is Record<string, unknown> {
  return !!value && typeof value === 'object' && !Array.isArray(value);
}

export function isPackageIdentity(value: unknown): value is PackageIdentity {
  if (!object(value) || typeof value.name !== 'string' || typeof value.version !== 'string') return false;
  const { license, dependencies, mokrew, exports } = value;
  return (license === undefined || typeof license === 'string')
    && (dependencies === undefined || object(dependencies) && Object.values(dependencies).every(item => typeof item === 'string'))
    && (mokrew === undefined || object(mokrew) && (mokrew.document === undefined || object(mokrew.document)
      && typeof mokrew.document.format === 'string' && typeof mokrew.document.selector === 'string'))
    && (exports === undefined || typeof exports === 'string' || object(exports) && Object.values(exports).every(item =>
      typeof item === 'string' || object(item) && (item.default === undefined || typeof item.default === 'string')));
}

export function componentDeclaration(metadata: PackageIdentity, declaration: Declaration): Declaration {
  const exported = typeof metadata.exports === 'string' ? metadata.exports : metadata.exports?.['.'];
  const entry = typeof exported === 'string' ? exported : exported?.default;
  if (!metadata.name || metadata.version !== declaration.version || entry !== declaration.entry
    || !/^\.\/[a-z\d_.-]+(?:\/[a-z\d_.-]+)*\.m?js$/iu.test(declaration.entry)
    || declaration.entry.split('/').slice(1).some(part => part === '.' || part === '..')) {
    throw new Error('组件包身份、版本或公开入口与声明不符 ' + declaration.id);
  }
  composition(declaration);
  return declaration;
}

export function packageEvidence(files: Iterable<readonly [string, string], void, void>): string {
  return digest([...files].sort(([first], [second]) => first.localeCompare(second)));
}

/** The package export is the public entry. Private entries must have their own module directory. */
export function componentEntries(declaration: Declaration, kind: string, files: readonly string[]) {
  const plan = composition(declaration);
  if (kind !== 'growth' && plan.length > 1) throw new Error('只有 Growth 能声明子项');
  const entries = new Set<string>();
  const resources = new Set<string>();
  const owners = new Map<string, string>();
  for (const slot of plan) {
    const { entry, resources: assets = [] } = slot.declaration;
    if (!/^\.\/dist\/(?:[a-z\d_-]+\/)*[a-z\d_.-]+\.js$/iu.test(entry)
      || slot.parent && !/^\.\/dist\/(?:[a-z\d_-]+\/)+index\.js$/iu.test(entry)
      || !files.includes(entry.slice(2))) throw new Error('组件入口未锁定 ' + slot.position);
    const ui = slot.declaration.browser;
    if (slot.parent && ui || ui?.clientOnly) {
      const { provides, needs, environment, dependencies, optionalDependencies } = slot.declaration;
      const capability = provides[0];
      if (!slot.parent || !ui?.clientOnly || !entry.startsWith('./dist/ui/') || ui.entries?.length !== 1
        || ui.entries[0] !== entry.slice(2) || ui.assets?.length !== 0 || assets.length
        || provides.length !== 1 || capability?.id !== 'mokrew.web.module' || capability.version !== 1
        || capability.interaction !== 'call' || capability.operations.length !== 1 || capability.operations[0] !== 'script'
        || !/^[a-z][a-z0-9-]{0,63}$/u.test(capability.key ?? '') || needs.length || environment.length
        || dependencies.length || optionalDependencies.length) {
        throw new Error('浏览器子项仅能发布所声明的客户端模块 ' + slot.position);
      }
    }
    const identity = slot.declaration.id + '@' + slot.declaration.version;
    if (owners.has(entry) && owners.get(entry) !== identity) throw new Error('组件入口归属冲突 ' + entry);
    entries.add(entry);
    owners.set(entry, identity);
    if (!list(assets) || new Set(assets).size !== assets.length) throw new Error('组件材料声明无效');
    for (const file of assets) {
      if (!/^assets\/(?:[a-z\d_-]+\/)*[a-z\d_.-]+$/iu.test(file) || !files.includes(file)) {
        throw new Error('组件材料未锁定 ' + file);
      }
      resources.add(file);
    }
  }
  return { plan, entries, resources };
}
