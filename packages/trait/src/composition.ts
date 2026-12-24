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
import { list } from './validation.js';
import { compatible, declarationCheck } from './index.js';
import type { Declaration, Trait } from './index.js';

interface Boundary {
  readonly position: string;
  readonly parent: string;
  readonly expose: readonly Trait[];
}

export interface Placement {
  readonly position: string;
  readonly parent?: string;
  readonly name: string;
  readonly declaration: Declaration;
  readonly boundaries: readonly Boundary[];
}

const local = /^[a-z][a-z0-9_-]*$/u;

export function localProvider(position: string, provider: string): string {
  if (!provider.startsWith('./')) return provider;
  const name = provider.slice(2);
  if (!local.test(name)) throw new Error('无效的局部 Growth 名称');
  return position + '/' + name;
}

function covers(published: readonly Trait[], requested: Trait): boolean {
  return published.some(trait => compatible({ trait: requested }, trait, { id: '', isolation: 'local' }));
}

/** Look up actual ownership edges. Neither dotted identifiers nor path prefixes confer access. */
export function visible(consumer: Placement | undefined, provider: Placement, demand: Trait): boolean {
  for (let i = provider.boundaries.length - 1; i >= 0; i--) {
    const edge = provider.boundaries[i];
    if (!edge) return false;
    if (consumer && (consumer.position === edge.parent || consumer.position === edge.position
      || consumer.boundaries.some(item => item.position === edge.position))) return true;
    if (!covers(edge.expose, demand)) return false;
  }
  return true;
}

export function composition(root: Declaration, limits = { depth: 32, count: 4096 }): Placement[] {
  const result: Placement[] = [];
  const visiting = new Set<Declaration>();
  const entries = new Map<string, string>();
  function visit(source: Declaration, name: string, boundaries: Boundary[]): readonly Trait[] {
    if (visiting.has(source)) throw new Error('Growth 组成形成循环 ' + source.id);
    if (boundaries.length > limits.depth || result.length >= limits.count) throw new Error('Growth 组成超出展开预算');
    declarationCheck(source);
    const { children = [], ...own } = source;
    if (!list(children)) throw new Error('Growth 组成声明无效 ' + source.id);
    visiting.add(source);
    const edge = boundaries.at(-1);
    const position = edge?.position ?? source.id;
    const names = new Set<string>();
    for (const child of children) {
      if (!child || !local.test(child.name) || typeof child.name !== 'string' || names.has(child.name)) {
        throw new Error('Growth 局部名称无效或重复 ' + position);
      }
      if (child.declaration?.browser?.clientOnly && (child.when !== 'browser' || child.declaration.children?.length)) {
        throw new Error('客户端模块必须是浏览器交付中的独立叶子 ' + child.name);
      }
      names.add(child.name);
    }
    const resolve = (id: string) => {
      if (id.startsWith('./') && !names.has(id.slice(2))) throw new Error('未声明的局部 Growth ' + position);
      return localProvider(position, id);
    };
    for (const ids of [own.dependencies, own.optionalDependencies]) {
      if (!list(ids) || ids.some(id => !/^(?:[a-z][a-z\d.-]+|\.\/[a-z][a-z\d_-]*)$/u.test(id))
        || new Set(ids).size !== ids.length) throw new Error('Growth 依赖声明无效 ' + position);
    }
    const declaration: Declaration = structuredClone({
      ...own, ...(root.evidence !== undefined && { evidence: root.evidence }),
      needs: own.needs.map(need => need.provider ? { ...need, provider: resolve(need.provider) } : need),
      dependencies: own.dependencies.map(resolve), optionalDependencies: own.optionalDependencies.map(resolve),
    });
    declarationCheck(declaration);
    const identity = source.id + '@' + source.version;
    const previous = entries.get(identity);
    if (previous && previous !== source.entry) throw new Error('Growth 同一声明指向不同入口 ' + identity);
    entries.set(identity, source.entry);
    result.push({ name, position, ...(edge && { parent: edge.parent }), boundaries, declaration });
    const offered = [...own.provides];
    for (const child of children) {
      const expose = structuredClone(child.expose ?? []);
      declarationCheck({ ...own, provides: expose });
      const next = { position: position + '/' + child.name, parent: position, expose };
      const available = visit(child.declaration, child.name, [...boundaries, next]);
      for (const trait of expose) {
        if (!covers(available, trait)) throw new Error('Growth 开放范围超出实际能力 ' + next.position);
        offered.push(trait);
      }
    }
    visiting.delete(source);
    return offered;
  }
  visit(root, root.id, []);
  return result;
}
