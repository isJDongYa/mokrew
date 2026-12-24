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
import { list, object } from './validation.js';
export { isComponent, isDeclaration, isNeed, isTrait } from './validation.js';
import { createHash, createHmac, randomBytes, randomUUID, timingSafeEqual } from 'node:crypto';

export type BondKind = 'environment' | 'intra-tree' | 'peer';
export type Isolation = 'local' | 'process' | 'peer';
export type Interaction = 'call' | 'stream' | 'mixed';
export interface Trait<T extends object = object> {
  readonly id: string;
  readonly version: number;
  readonly interaction: Interaction;
  readonly operations: readonly string[];
  readonly schema?: string;
  /** Public selection key for providers of the same contract, such as resource collections. */
  readonly key?: string;
  readonly contract?: T;
}
export function trait<T extends object>(id: string, interaction: Interaction, ...operations: (keyof T & string)[]): Trait<T> {
  return Object.freeze({ id, version: 1, interaction, operations: Object.freeze(operations) });
}
export function supportsTrait<T extends object>(value: object, contract: Trait<T>): value is T {
  return contract.operations.every(name => {
    const method: unknown = Reflect.get(value, name);
    return typeof method === 'function';
  });
}

export function traitValue<T extends object>(value: object, contract: Trait<T>): T {
  if (!supportsTrait(value, contract)) throw new Error('Trait 端点与声明不符 ' + contract.id);
  return value;
}

export interface Need<T extends object = object> {
  readonly trait: Trait<T>;
  readonly optional?: boolean;
  readonly provider?: string;
  readonly isolation?: Isolation;
  readonly delegate?: boolean;
}
export interface Child {
  readonly when?: 'browser';
  readonly name: string;
  readonly declaration: Declaration;
  /** Operations which may leave this slot. Its direct owner still needs its own declared Need. */
  readonly expose?: readonly Trait[];
}
export interface Declaration {
  readonly children?: readonly Child[];
  readonly name?: string;
  readonly publisher?: string;
  readonly permissions?: {
    readonly read?: readonly string[];
    readonly write?: readonly string[];
    readonly network?: readonly string[];
    readonly commands?: readonly { file: string; args: readonly string[] }[];
  };
  readonly activation?: readonly ('startup' | 'dynamic')[];
  readonly access?: readonly ('storage' | 'inspect' | 'extensions' | 'peers')[];
  readonly resources?: readonly string[];
  readonly executables?: readonly string[];
  readonly browser?: { readonly clientOnly?: true; readonly entries: readonly string[]; readonly assets: readonly string[] };
  readonly id: string;
  readonly version: string;
  readonly entry: string;
  readonly provides: readonly Trait[];
  readonly needs: readonly Need[];
  readonly environment: readonly Need[];
  readonly dependencies: readonly string[];
  readonly optionalDependencies: readonly string[];
  readonly isolation?: Isolation;
  readonly imports?: readonly { namespace: string; isolation: Isolation }[];
  readonly evidence?: string;
  readonly views?: readonly string[];
  readonly actions?: readonly string[];
  readonly tools?: readonly string[];
}
export interface Component {
  readonly definition: string;
  readonly parent?: string;
  readonly id: string;
  readonly instance: string;
  readonly kind: 'sand' | 'growth';
  readonly isolation: Isolation;
  readonly evidence: string;
  readonly boot: string;
}
export interface Requirement<T extends object = object> {
  readonly consumer: Component;
  readonly need: Need<T>;
}
export interface Expression {
  readonly provider: Component;
  readonly trait: Trait;
}
export interface CompatibilityReceipt {
  readonly id: string;
  readonly verifier: string;
  readonly requires: string;
  readonly expresses: string;
  readonly evidence: readonly string[];
  readonly operations: readonly string[];
  readonly proof: string;
}
export interface Selection {
  readonly id: string;
  readonly candidates: readonly string[];
  readonly provider: string;
  readonly reason: 'configured' | 'sole-candidate' | 'peer-agreement' | 'replacement' | 'restored';
  readonly receipt: string;
}

export function digest(value: unknown): string {
  const serialized = JSON.stringify(value, (_key, entry: unknown) => object(entry)
    ? Object.fromEntries(Object.entries(entry).sort(([a], [b]) => a < b ? -1 : a > b ? 1 : 0)) : entry);
  return createHash('sha256').update(serialized).digest('hex');
}
export function compatible(need: Need, expression: Trait, provider: Pick<Component, 'id' | 'isolation'>): boolean {
  const demand = need.trait;
  return demand.id === expression.id && demand.version === expression.version && demand.interaction === expression.interaction
    && (!demand.key || demand.key === expression.key)
    && (!demand.schema || demand.schema === expression.schema)
    && (!need.provider || need.provider === provider.id) && (!need.isolation || need.isolation === provider.isolation)
    && demand.operations.every(name => expression.operations.includes(name));
}

export function receiptIssuer() {
  const identity = randomUUID();
  const secret = randomBytes(32);
  const sign = (value: Omit<CompatibilityReceipt, 'proof'>) => createHmac('sha256', secret).update(digest(value)).digest('hex');
  return {
    issue(requirement: Requirement, expression: Expression): CompatibilityReceipt {
      if (!compatible(requirement.need, expression.trait, expression.provider)) throw new Error('Trait 契约不兼容 ' + requirement.need.trait.id);
      const body = {
        id: randomUUID(), verifier: identity, requires: digest(requirement), expresses: digest(expression),
        evidence: [requirement.consumer.evidence, expression.provider.evidence], operations: [...requirement.need.trait.operations],
      };
      return { ...body, proof: sign(body) };
    },
    verify(receipt: CompatibilityReceipt): boolean {
      const { proof, ...value } = receipt;
      return receipt.verifier === identity && /^[a-f0-9]{64}$/u.test(proof)
        && timingSafeEqual(Buffer.from(proof, 'hex'), Buffer.from(sign(value), 'hex'));
    },
  };
}
export type ReceiptIssuer = ReturnType<typeof receiptIssuer>;

export function declarationCheck(declaration: Declaration): void {
  const { id, version, entry, provides, needs, environment } = declaration;
  if (!/^[a-z][a-z\d.-]+$/u.test(id) || !/^\d+\.\d+\.\d+$/u.test(version) || typeof entry !== 'string' || !entry) {
    throw new Error('Growth 或 Sand 声明无效 ' + id);
  }
  if (declaration.activation && (!list(declaration.activation) || !declaration.activation.length
    || declaration.activation.some(mode => !['startup', 'dynamic'].includes(mode)))) throw new Error('无效的 Growth 装配方式 ' + id);
  if (declaration.imports && (!list(declaration.imports) || declaration.imports.some(rule =>
    (rule.namespace !== '*' && !/^[a-z][a-z\d.-]*\.$/u.test(rule.namespace)) || !['local', 'process', 'peer'].includes(rule.isolation)))) {
    throw new Error('Growth 的 Trait 导入范围无效 ' + id);
  }
  for (const group of [provides.map(trait => ({ trait, provider: undefined })), needs, environment]) {
    if (new Set(group.map(item => JSON.stringify([item.trait.id, item.provider]))).size !== group.length) throw new Error('重复声明 Trait ' + id);
    for (const { trait: item } of group) {
      if (!/^[a-z][a-z\d._-]+$/iu.test(item.id) || !Number.isSafeInteger(item.version) || item.version < 1
        || item.key !== undefined && !/^[a-z][a-z0-9-]{0,63}$/u.test(item.key)
        || !['call', 'stream', 'mixed'].includes(item.interaction)
        || !item.operations.length || new Set(item.operations).size !== item.operations.length
        || item.operations.some(name => !/^[a-z][a-z\d._-]*$/iu.test(name)
          || ['constructor', 'prototype', '__proto__'].includes(name))) throw new Error('Trait 声明无效 ' + id);
    }
  }
}
export function allowsImport(consumer: Declaration, need: Need, provider: Pick<Component, 'id' | 'isolation'>): boolean {
  return need.provider === provider.id && Boolean(consumer.imports?.some(rule =>
    provider.isolation === rule.isolation && (rule.namespace === '*' || need.trait.id.startsWith(rule.namespace))));
}

export { composition, visible, localProvider } from './composition.js';
export type { Placement } from './composition.js';
