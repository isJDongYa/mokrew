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
import { traitValue, digest } from '@mokrew/trait';
import type { BondKind, CompatibilityReceipt, Expression, Requirement, Selection } from '@mokrew/trait';
import type { ActivationPermit, BondProposal, BondRecord, EndpointDescription, Seed } from '@mokrew/seed';

type Call = (...params: unknown[]) => unknown;
const callable = (method: unknown): method is Call => typeof method === 'function';
function cancellable(arguments_: unknown[], stopped: AbortSignal): unknown[] {
  return arguments_.map(value => {
    if (value instanceof AbortSignal) return AbortSignal.any([value, stopped]);
    if (value && typeof value === 'object' && 'signal' in value && value.signal instanceof AbortSignal) {
      return { ...value, signal: AbortSignal.any([value.signal, stopped]) };
    }
    return value;
  });
}
export class Endpoint<T extends object> {
  readonly description: EndpointDescription;
  readonly value: T;
  private readonly lifetime = new AbortController();
  private permit: ActivationPermit | undefined;
  private validating = false;
  private unsubscribe?: () => void;
  private expiry?: ReturnType<typeof setTimeout>;

  constructor(private readonly provider: object, readonly requirement: Requirement<T>, readonly expression: Expression,
    transport: EndpointDescription['transport']) {
    const operations = requirement.need.trait.operations;
    this.description = Object.freeze({ id: randomUUID(), transport, operations: Object.freeze([...operations]) });
    this.value = this.facade(() => this.permit, this.lifetime.signal);
  }
  private facade(authorization: () => ActivationPermit | undefined, signal: AbortSignal): T {
    const endpoints = this.description.operations.map(name => {
      const method: unknown = Reflect.get(this.provider, name);
      if (!callable(method)) throw new Error('Trait 端点尚未就绪 ' + this.requirement.need.trait.id + '.' + name);
      const invoke: Call = (...args) => {
        const permit = authorization();
        if (!permit || signal.aborted || permit.authority.expires !== null && permit.authority.expires <= performance.now()) {
          throw new Error('Bond 已失效 ' + this.requirement.need.trait.id);
        }
        return Reflect.apply(method, this.provider, cancellable(args, signal));
      };
      return [name, invoke] as const;
    });
    return traitValue(Object.freeze(Object.fromEntries(endpoints)), this.requirement.need.trait);
  }
  async validate<R>(seed: Seed, permit: ActivationPermit, inspect: (endpoint: T) => Promise<R>): Promise<R> {
    if (this.validating || this.lifetime.signal.aborted || this.permit || permit.endpoint !== digest(this.description)
      || seed.checkPermit(permit).state !== 'committed') throw new Error('候选验证许可无效');
    const trial = new AbortController();
    this.validating = true;
    try {
      return await inspect(this.facade(() => permit, AbortSignal.any([this.lifetime.signal, trial.signal])));
    } finally {
      this.validating = false;
      trial.abort();
    }
  }
  activate(seed: Seed, permit: ActivationPermit): T {
    if (this.validating || this.lifetime.signal.aborted || this.permit || permit.endpoint !== digest(this.description)
      || permit.authority.consumer !== this.requirement.consumer.instance || permit.authority.provider !== this.expression.provider.instance
      || permit.authority.isolation !== this.expression.provider.isolation || permit.boot !== this.requirement.consumer.boot
      || permit.boot !== this.expression.provider.boot || permit.authority.generation !== permit.generation
      || digest(permit.authority.operations) !== digest(this.description.operations)) throw new Error('Bond 激活许可与端点不符');
    try { seed.activate(permit) }
    catch (error) { this.close(); throw error }
    this.permit = permit;
    this.watch(seed, permit);
    return this.value;
  }
  watch(seed: Seed, permit: ActivationPermit): void {
    if (this.unsubscribe) return;
    this.unsubscribe = seed.observe(permit.transaction, fact => { if (fact.revoked) this.close() });
    if (permit.authority.expires !== null) {
      const expires = permit.authority.expires;
      const expire = () => {
        if (this.lifetime.signal.aborted) return;
        const ms = expires - performance.now();
        if (ms > 0) { this.expiry = setTimeout(expire, Math.min(ms, 2_147_483_647)); this.expiry.unref(); return }
        this.close();
        try { seed.retire(permit.transaction, 'expired') } catch { /* The endpoint has already stopped accepting calls. */ }
      };
      expire();
    }
  }
  close(): void {
    this.permit = undefined;
    this.lifetime.abort(new Error('Bond 已关闭'));
    if (this.expiry) clearTimeout(this.expiry);
    this.unsubscribe?.();
  }
}

export interface StagedBond<T extends object> {
  readonly record: BondRecord;
  activate(): T;
  close(): void;
}
export interface CandidateBond<T extends object> extends StagedBond<T> {
  validate<R>(inspect: (endpoint: T) => Promise<R>): Promise<R>;
}
export function stageEndpoint<T extends object>(seed: Seed, value: object, requirement: Requirement<T>, expression: Expression,
  receipt: CompatibilityReceipt, selection: Selection, scope: BondKind,
  options: Pick<BondProposal, 'lease' | 'peer' | 'upstream'> = {}) {
  const transport = scope === 'peer' ? 'peer' : expression.provider.isolation === 'process' ? 'process' : 'local';
  const endpoint = new Endpoint<T>(value, requirement, expression, transport);
  const transaction = randomUUID();
  try {
    seed.prepare({ transaction, scope, requirement, expression, receipt, selection, endpoint: endpoint.description, ...options });
    const permit = seed.commit(transaction, endpoint.description);
    const record = seed.lookup(transaction);
    if (!record) throw new Error("Bond 未登记");
    endpoint.watch(seed, permit);
    let active: T | undefined;
    let closed = false;
    return {
      record,
      validate: inspect => endpoint.validate(seed, permit, inspect),
      activate(): T {
        if (closed) throw new Error('Bond 已关闭');
        if (seed.lookup(transaction)?.revoked) throw new Error('Bond 已失效或租约已过期');
        try { return active ??= endpoint.activate(seed, permit) }
        catch (error) { this.close(); throw error }
      },
      close() {
        if (closed) return;
        closed = true;
        endpoint.close();
        seed.retire(transaction);
      },
    } satisfies CandidateBond<T>;
  } catch (error) {
    endpoint.close();
    seed.retire(transaction, 'aborted');
    throw error;
  }
}

export function bindEndpoint<T extends object>(seed: Seed, value: object, requirement: Requirement<T>, expression: Expression,
  receipt: CompatibilityReceipt, selection: Selection, scope: BondKind) {
  return stageEndpoint<T>(seed, value, requirement, expression, receipt, selection, scope).activate();
}

export { ActivityScope, type Activities } from './activity.js';
