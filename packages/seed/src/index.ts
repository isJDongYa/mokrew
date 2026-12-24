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
import { allowsImport, composition, digest, visible } from '@mokrew/trait';
export { SeedJournal } from './seed-journal.js';
import type {
  BondKind, CompatibilityReceipt, Component, Declaration, Expression, Placement, ReceiptIssuer, Requirement, Selection,
} from '@mokrew/trait';

type State = 'prepared' | 'committed' | 'active' | 'revoked' | 'aborted' | 'expired';
export interface Authority {
  readonly issuer: string;
  readonly consumer: string;
  readonly provider: string;
  readonly operations: readonly string[];
  readonly isolation: Component['isolation'];
  readonly generation: number;
  readonly expires: number | null;
  readonly expiresAt?: number;
  readonly delegate: boolean;
  readonly upstream?: string;
}
export interface EndpointDescription {
  readonly id: string;
  readonly transport: 'local' | 'process' | 'peer';
  readonly operations: readonly string[];
}
export interface BondRecord {
  readonly id: string;
  readonly transaction: string;
  readonly tree: string;
  readonly boot: string;
  readonly scope: BondKind;
  readonly consumer: string;
  readonly provider: string;
  readonly requirement: Requirement;
  readonly expression: Expression;
  readonly trait: string;
  readonly receipt: CompatibilityReceipt;
  readonly selection: Selection;
  readonly endpoint: EndpointDescription;
  readonly authority: Authority;
  readonly generation: number;
  readonly epoch: number;
  readonly revocation: number;
  readonly peer?: { id: string; transcript: string; remote: string };
  // Written in the active record, never in a prepared proposal or a permit.
  // Terminal records keep the selection for the next boot, not its authority.
  readonly selectedFor?: string;
  readonly state: State;
  readonly revoked: boolean;
}
export interface ActivationPermit {
  readonly id: string;
  readonly transaction: string;
  readonly boot: string;
  readonly generation: number;
  readonly epoch: number;
  readonly revocation: number;
  readonly endpoint: string;
  readonly authority: Authority;
}
export interface BondProposal {
  readonly transaction: string;
  readonly scope: BondKind;
  readonly requirement: Requirement;
  readonly expression: Expression;
  readonly receipt: CompatibilityReceipt;
  readonly selection: Selection;
  readonly endpoint: EndpointDescription;
  readonly lease?: number;
  readonly upstream?: ActivationPermit;
  readonly peer?: BondRecord['peer'];
}
export interface SeedState {
  readonly tree: string;
  readonly installation: string;
  readonly instance?: string;
  readonly runGeneration?: number;
  readonly revision: string;
  readonly boot: string;
  readonly epoch: number;
  readonly generation: number;
  readonly evidence: string;
  readonly root?: Component;
  readonly records: readonly BondRecord[];
}
export interface SeedStorage {
  load(): SeedState | undefined;
  save(state: Pick<SeedState, 'tree' | 'boot'>, change: BondRecord | undefined, snapshot: () => SeedState): void;
}
type Listener = (state: BondRecord) => void;
const terminal = (state: State) => state === 'revoked' || state === 'expired' || state === 'aborted';

export class Seed {
  readonly incarnation = randomUUID();
  readonly instance = randomUUID();
  readonly runGeneration: number;
  readonly installation: string;
  readonly revision: string;
  private readonly positions = new Map<string, Placement>();
  private readonly declarations = new Map<string, { component: Component; declaration: Declaration }>();
  private readonly bindings = new Map<string, BondRecord>();
  private readonly chosen = new Map<string, BondRecord>();
  private readonly permits = new Map<string, ActivationPermit>();
  private readonly listeners = new Map<string, Set<Listener>>();
  private generation = 0;
  private epoch = 0;
  private root: Component | undefined;
  private closed = false;

  constructor(readonly tree: string, readonly evidence: string, private readonly verifier: Pick<ReceiptIssuer, 'verify'>,
    private readonly storage?: SeedStorage, revision = evidence, private readonly rootId?: string) {
    if (!tree || !evidence) throw new Error('Tree 启动需要身份与启动材料');
    const saved = storage?.load();
    if (saved && (saved.tree !== tree || !saved.installation || !Number.isSafeInteger(saved.generation)
      || !Number.isSafeInteger(saved.epoch) || !Array.isArray(saved.records)
      || saved.runGeneration !== undefined && !Number.isSafeInteger(saved.runGeneration))) throw new Error('Seed 元事实无效');
    this.installation = saved?.installation ?? randomUUID();
    this.revision = revision;
    this.runGeneration = (saved?.runGeneration ?? saved?.epoch ?? 0) + 1;
    this.generation = saved?.generation ?? 0;
    this.epoch = (saved?.epoch ?? 0) + 1;
    for (const entry of saved?.records ?? []) {
      this.remember(entry);
      this.bindings.set(entry.transaction, terminal(entry.state) ? entry : {
        ...entry, state: entry.state === 'prepared' ? 'aborted' : 'revoked', revoked: true, revocation: (entry.revocation ?? 0) + 1,
      });
    }
    this.persist();
  }
  private remember(entry: BondRecord) {
    if (entry.selectedFor !== this.evidence || entry.scope !== 'intra-tree'
      || entry.selection.reason !== 'replacement' || entry.selection.provider !== entry.provider
      || entry.state === 'prepared' || entry.state === 'committed' || entry.state === 'aborted') return;
    const key = digest([entry.consumer, entry.requirement.consumer.evidence, entry.requirement.need]);
    const prior = this.chosen.get(key);
    if (!prior || prior.generation < entry.generation) this.chosen.set(key, entry);
  }
  selected(requirement: Requirement): string | undefined {
    const { consumer, need } = requirement;
    const entry = this.chosen.get(digest([consumer.id, consumer.evidence, need]));
    if (!entry || this.declarations.get(consumer.id)?.component.instance !== consumer.instance) return;
    const target = this.positions.get(entry.provider);
    if (!target || (target.declaration.evidence ?? digest(target.declaration)) !== entry.expression.provider.evidence
      || !visible(this.positions.get(consumer.id), target, need.trait)) return;
    return target.position;
  }
  private snapshot(): SeedState {
    return { ...this.identity(), records: this.facts() };
  }
  private persist(change?: BondRecord): void {
    this.storage?.save({ tree: this.tree, boot: this.incarnation }, change, () => this.snapshot());
  }
  facts(): BondRecord[] { return structuredClone([...this.bindings.values()]) }
  identity(): Omit<SeedState, 'records'> {
    return { tree: this.tree, installation: this.installation, instance: this.instance, runGeneration: this.runGeneration,
      revision: this.revision, boot: this.incarnation,
      epoch: this.epoch, generation: this.generation, evidence: this.evidence, ...(this.root && { root: this.root }) };
  }
  lookup(transaction: string): BondRecord | undefined {
    const entry = this.bindings.get(transaction);
    return entry ? structuredClone(entry) : undefined;
  }
  register(declaration: Declaration): void {
    const plan = composition(declaration);
    if (this.closed || plan.some(item => this.positions.has(item.position) || this.declarations.has(item.position))) {
      throw new Error('组成位置已登记或 Tree 正在退出 ' + declaration.id);
    }
    for (const item of plan) this.positions.set(item.position, item);
  }
  unregister(id: string): void {
    const positions = [...this.positions.keys()].filter(key => key === id || key.startsWith(id + '/'));
    if (id === this.rootId || positions.some(key => this.declarations.has(key))) throw new Error('Growth 尚未退出 ' + id);
    for (const key of positions) this.positions.delete(key);
  }
  enroll(declaration: Declaration, kind: Component['kind'], position = declaration.id): Component {
    if (this.closed || this.declarations.has(position)) throw new Error('组件已登记或 Tree 正在退出 ' + position);
    const slot = this.positions.get(position);
    if (slot ? kind !== 'growth' || digest(slot.declaration) !== digest(declaration)
      : position !== declaration.id || position.includes('/') || declaration.children?.length) {
      throw new Error('组件与登记的组成位置不符 ' + position);
    }
    if (kind === 'growth' && this.rootId && !this.root && position !== this.rootId) throw new Error('必须由已锁定的首个 Growth 引导装配');
    const component = Object.freeze({
      id: position, definition: declaration.id, ...(slot?.parent !== undefined && { parent: slot.parent }), instance: randomUUID(), kind, isolation: declaration.isolation ?? 'local',
      evidence: declaration.evidence ?? digest(declaration), boot: this.incarnation,
    });
    this.declarations.set(component.id, { declaration: structuredClone(declaration), component });
    if (component.id === this.rootId) {
      this.root = component;
      try { this.persist() }
      catch (error) { this.root = undefined; this.forget(component); throw error }
    }
    return component;
  }
  forget(component: Component): void {
    if (this.declarations.get(component.id)?.component.instance === component.instance) this.declarations.delete(component.id);
  }

  prepare(proposal: BondProposal): BondRecord {
    if (this.closed) throw new Error('Seed 已退出');
    const { requirement, expression, receipt, selection, endpoint, transaction, scope } = proposal;
    const existing = this.bindings.get(transaction);
    if (existing) {
      if (existing.boot !== this.incarnation || existing.scope !== scope
        || existing.authority.upstream !== proposal.upstream?.transaction
        || digest([existing.requirement, existing.expression, existing.selection, existing.endpoint, existing.receipt, existing.peer])
          !== digest([requirement, expression, selection, endpoint, receipt, proposal.peer])) throw new Error('Bond 事务冲突 ' + transaction);
      return structuredClone(existing);
    }
    const consumer = this.declarations.get(requirement.consumer.id);
    const provider = this.declarations.get(expression.provider.id);
    if (!consumer || !provider || digest(consumer.component) !== digest(requirement.consumer)
      || digest(provider.component) !== digest(expression.provider) || !transaction) throw new Error('Seed 未授权组件参与绑定');
    const offering = this.positions.get(provider.component.id);
    if (offering && !visible(this.positions.get(consumer.component.id), offering, requirement.need.trait)) {
      throw new Error('绑定超出组成开放范围 ' + requirement.need.trait.id);
    }
    const needs = scope === 'environment' ? consumer.declaration.environment : consumer.declaration.needs;
    if (!(needs.some(item => digest(item) === digest(requirement.need))
      || scope === 'intra-tree' && allowsImport(consumer.declaration, requirement.need, provider.component))
      || !provider.declaration.provides.some(item => digest(item) === digest(expression.trait))
      || (scope === 'environment' ? provider.component.kind !== 'sand' : provider.component.kind !== 'growth')
      || (scope === 'peer' ? !proposal.peer || endpoint.transport !== 'peer'
        || consumer.component.isolation !== 'peer' || provider.component.isolation !== 'peer'
        : Boolean(proposal.peer) || endpoint.transport === 'peer' || provider.component.isolation === 'peer')
      || (scope === 'intra-tree' && consumer.component.kind !== 'growth')
      || selection.provider !== provider.component.id || selection.receipt !== receipt.id
      || !selection.candidates.includes(provider.component.id)
      || !this.verifier.verify(receipt) || receipt.requires !== digest(requirement) || receipt.expresses !== digest(expression)
      || digest(receipt.operations) !== digest(requirement.need.trait.operations)
      || digest(endpoint.operations) !== digest(receipt.operations)) throw new Error('绑定收据、Trait 或授权范围无效 ' + requirement.need.trait.id);
    const lease = proposal.lease;
    if (lease !== undefined && (!Number.isFinite(lease) || lease <= 0)) throw new Error('Bond 租约已到期');
    const expires = lease === undefined ? null : performance.now() + lease;
    const upstream = proposal.upstream ? this.bindings.get(proposal.upstream.transaction) : undefined;
    if (proposal.upstream && (!upstream || upstream.state !== 'active' || !upstream.authority.delegate
      || this.permits.get(upstream.transaction) !== proposal.upstream || upstream.scope !== scope
      || upstream.scope === 'peer' || upstream.authority.provider !== provider.component.instance
      || digest(upstream.expression.trait) !== digest(expression.trait)
      || upstream.requirement.consumer.isolation !== consumer.component.isolation
      || upstream.authority.expires !== null && (upstream.authority.expires <= performance.now()
        || expires !== null && expires > upstream.authority.expires)
      || !receipt.operations.every(operation => upstream.authority.operations.includes(operation)))) {
      throw new Error('绑定超出上游授权范围 ' + requirement.need.trait.id);
    }
    const generation = ++this.generation;
    const expiresAt = lease === undefined ? upstream?.authority.expiresAt : Date.now() + lease;
    const authority: Authority = {
      issuer: this.tree, consumer: consumer.component.instance, provider: provider.component.instance,
      operations: [...receipt.operations], isolation: provider.component.isolation, generation,
      expires: expires ?? upstream?.authority.expires ?? null, delegate: requirement.need.delegate === true,
      ...(upstream && { upstream: upstream.transaction }),
      ...(expiresAt !== undefined && { expiresAt }),
    };
    const value: BondRecord = {
      id: randomUUID(), transaction, tree: this.tree, boot: this.incarnation, scope,
      consumer: consumer.component.id, provider: provider.component.id, requirement, expression, receipt, selection, endpoint,
      authority, generation, epoch: this.epoch, revocation: 0, ...(proposal.peer && { peer: proposal.peer }), trait: requirement.need.trait.id, state: 'prepared', revoked: false,
    };
    this.save(value);
    return structuredClone(value);
  }
  private save(entry: BondRecord): void {
    const old = this.bindings.get(entry.transaction);
    this.bindings.set(entry.transaction, structuredClone(entry));
    try { this.persist(entry) }
    catch (error) {
      if (old) this.bindings.set(entry.transaction, old); else this.bindings.delete(entry.transaction);
      throw error;
    }
    this.publish(entry);
  }
  private publish(entry: BondRecord): void {
    for (const listener of this.listeners.get(entry.transaction) ?? []) listener(structuredClone(entry));
  }
  commit(transaction: string, ready: EndpointDescription): ActivationPermit {
    const entry = this.bindings.get(transaction);
    if (this.closed || !entry || terminal(entry.state) || entry.boot !== this.incarnation
      || digest(entry.endpoint) !== digest(ready)) throw new Error('候选端点尚未就绪或事务无效');
    if (entry.authority.expires !== null && performance.now() >= entry.authority.expires) throw new Error('Bond 租约已到期');
    if (entry.state === 'prepared') this.save({ ...entry, state: 'committed' });
    const issued = this.permits.get(transaction);
    if (issued) return issued;
    const permit = Object.freeze({
      id: entry.id, transaction, boot: entry.boot, generation: entry.generation, epoch: entry.epoch, revocation: entry.revocation,
      endpoint: digest(entry.endpoint), authority: Object.freeze({ ...entry.authority, operations: Object.freeze([...entry.authority.operations]) }),
    });
    this.permits.set(transaction, permit);
    return permit;
  }
  checkPermit(permit: ActivationPermit): BondRecord {
    const entry = this.bindings.get(permit.transaction);
    if (!entry || !['committed', 'active'].includes(entry.state) || this.permits.get(permit.transaction) !== permit
      || permit.boot !== this.incarnation || permit.generation !== entry.generation || permit.epoch !== entry.epoch || permit.revocation !== entry.revocation
      || permit.authority.expires !== null && performance.now() >= permit.authority.expires) throw new Error('Bond 激活许可无效或已过期');
    return structuredClone(entry);
  }
  activate(permit: ActivationPermit): void {
    const entry = this.checkPermit(permit);
    if (entry.state === 'committed') {
      const active: BondRecord = { ...entry, state: 'active',
        ...(entry.scope === 'intra-tree' && entry.selection.reason === 'replacement' && { selectedFor: this.evidence }) };
      this.save(active);
      this.remember(active);
    }
  }
  observe(transaction: string, listener: Listener): () => void {
    const subscribed = this.listeners.get(transaction) ?? new Set<Listener>();
    this.listeners.set(transaction, subscribed);
    subscribed.add(listener);
    return () => {
      subscribed.delete(listener);
      if (!subscribed.size) this.listeners.delete(transaction);
    };
  }
  retire(transaction: string, reason: 'revoked' | 'expired' | 'aborted' = 'revoked'): void {
    const entry = this.bindings.get(transaction);
    if (!entry || terminal(entry.state)) return;
    this.permits.delete(transaction);
    const retired: BondRecord = { ...entry, state: reason, revoked: true, revocation: entry.revocation + 1 };
    try { this.save(retired) }
    catch (error) {
      this.bindings.set(transaction, retired);
      this.publish(retired);
      this.revokeMatching(candidate => candidate.authority.upstream === transaction);
      throw error;
    }
    this.revokeMatching(candidate => candidate.authority.upstream === transaction);
  }
  revoke(component: Component): void {
    this.revokeMatching(entry => entry.boot === component.boot
      && (entry.authority.consumer === component.instance || entry.authority.provider === component.instance));
  }
  private revokeMatching(matches: (entry: BondRecord) => boolean): void {
    const errors: unknown[] = [];
    for (const entry of this.bindings.values()) {
      if (!matches(entry)) continue;
      try { this.retire(entry.transaction) } catch (error) { errors.push(error) }
    }
    if (errors.length) throw new AggregateError(errors, 'Seed 无法持久写入撤销结果');
  }
  close(): void {
    if (this.closed) return;
    this.closed = true;
    try { this.revokeMatching(() => true) }
    finally { this.declarations.clear(); this.positions.clear() }
  }
}
