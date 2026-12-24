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
import { isList, isObject } from '@mokrew/contracts/field-values';
import { generateKeyPairSync, randomBytes, randomUUID, sign, timingSafeEqual, verify } from 'node:crypto';
import { setTimeout as delay } from 'node:timers/promises';
import type { StagedBond } from '@mokrew/bond';
import type { CredentialEnvironment, NetworkEnvironment } from '@mokrew/contracts/environment';
import { trait } from '@mokrew/growth';
import type { Declaration, Trait, Tree } from '@mokrew/growth';
import type { Operations } from '@mokrew/contracts/operations';
import { record, string, strings } from '@mokrew/contracts/schema';
import type { Store } from '@mokrew/storage';
import { digest, isTrait } from '@mokrew/trait';

type QueryName = 'status' | 'sessions' | `growth.${string}`;
type Directory = Partial<Record<QueryName, (signal?: AbortSignal, input?: unknown) => Promise<unknown>>>;
interface GrowthExports {
  peerExports(): { capability: string; growth: string; operation: string }[];
  readExport(capability: string, input: unknown, signal?: AbortSignal): Promise<unknown>;
}
type Args = Record<string, unknown>;
const allowed = new Set<QueryName>(['status', 'sessions']);
const peerTrait = 'mokrew.peer.read';
export interface Invitation { id: string; tree: string; issuedTo: string; capabilities: QueryName[]; expires: number; secret: string }
export interface PeerConfig {
  id: string; tree: string; url: string; capabilities: QueryName[]; expires: number; secret: string;
  key?: string; agreement?: PeerAgreement;
}
type Identity = { tree: string; boot: string; key: string };
type Offer = { issuer: Identity; audience: string; invitation: string; expires: number; capabilities: QueryName[]; challenge: string };
type Terms = { id: string; invitation: string; consumer: Identity; provider: Identity; expires: number; trait: Trait; offer: string };
type Receipt = { transcript: string; identity: Identity; bond: string; generation: number };
type Signed<T> = { body: T; signature: string };
export interface PeerAgreement { terms: Terms; local: Signed<Receipt>; remote?: Signed<Receipt> }
type LocalBond = { terms: Terms; staged: StagedBond<Directory>; receipt: Signed<Receipt>; endpoint?: Directory };

export class PeerError extends Error {
  constructor(readonly status: number, message: string) { super(message) }
}
function queryName(name: string): name is QueryName {
  return name === 'status' || name === 'sessions' || /^growth\.[a-f0-9]{64}$/u.test(name);
}
function selected(value: unknown): QueryName[] {
  const names = [...new Set(strings(value, 'Peer 能力'))].sort();
  if (!names.length || !names.every(queryName)) throw new Error('Peer 能力未声明');
  return names;
}
function peerEndpoint(value: unknown): URL {
  const url = new URL('/api/peer', string(value, 'Peer 地址'));
  if (url.protocol !== 'https:' && !(url.protocol === 'http:' && ['127.0.0.1', 'localhost', '[::1]'].includes(url.hostname))) {
    throw new Error('Peer 地址需要 HTTPS 或本机转发');
  }
  if (url.username || url.password) throw new Error('Peer 凭据必须单独提供');
  return url;
}
function descriptor(id: string, supplies: Trait[] = [], needs: Trait[] = []): Declaration {
  return { id, version: '1.0.0', entry: './peers.js', provides: supplies, needs: needs.map(trait => ({ trait })),
    environment: [], dependencies: [], optionalDependencies: [], isolation: 'peer' };
}
type Query = { id: string; transcript: string; operation: QueryName; request: string; input?: unknown };
function isIdentity(value: unknown): value is Identity {
  return isObject(value) && typeof value.tree === 'string' && typeof value.boot === 'string' && typeof value.key === 'string';
}
function isReceipt(value: unknown): value is Receipt {
  return isObject(value) && typeof value.transcript === 'string' && isIdentity(value.identity)
    && typeof value.bond === 'string' && Number.isSafeInteger(value.generation);
}
function isTerms(value: unknown): value is Terms {
  return isObject(value) && typeof value.id === 'string' && typeof value.invitation === 'string'
    && isIdentity(value.consumer) && isIdentity(value.provider) && typeof value.expires === 'number'
    && isTrait(value.trait) && value.trait.contract === undefined && typeof value.offer === 'string';
}
function isOffer(value: unknown): value is Offer {
  return isObject(value) && isIdentity(value.issuer) && typeof value.audience === 'string'
    && typeof value.invitation === 'string' && typeof value.expires === 'number' && typeof value.challenge === 'string'
    && isList(value.capabilities) && value.capabilities.every(name => typeof name === 'string' && queryName(name));
}
function isQuery(value: unknown): value is Query {
  return isObject(value) && typeof value.id === 'string' && typeof value.transcript === 'string'
    && typeof value.operation === 'string' && queryName(value.operation) && typeof value.request === 'string';
}
function decode<T>(value: unknown, validate: (body: unknown) => body is T): Signed<T> {
  const envelope = record(value);
  const signature = string(envelope.signature, 'Peer 签名');
  if (!/^[\w-]{86}$/u.test(signature)) throw new Error('Peer 签名无效');
  const body = envelope.body;
  if (!validate(body)) throw new Error('Peer 消息格式无效');
  return { body, signature };
}
function authentic<T>(envelope: Signed<T>, key: string): boolean {
  try { return verify(null, Buffer.from(digest(envelope.body)), key, Buffer.from(envelope.signature, 'base64url')) }
  catch { return false }
}
function verifyReceipt(value: unknown, terms: Terms, identity: Identity): Signed<Receipt> {
  const receipt = decode(value, isReceipt);
  if (!authentic(receipt, identity.key) || receipt.body.transcript !== digest(terms)
    || digest(receipt.body.identity) !== digest(identity) || !receipt.body.bond || !Number.isSafeInteger(receipt.body.generation)) {
    throw new Error('Peer 提交收据无效');
  }
  return receipt;
}

export class Peers {
  private readonly inbound = new Map<string, LocalBond>();
  private readonly outbound = new Map<string, LocalBond>();
  private readonly challenges = new Map<string, { grant: string; expires: number }>();
  private readonly connecting = new Map<string, { controller: AbortController; task: Promise<LocalBond> }>();
  private readonly stopped = new AbortController();

  constructor(private readonly store: Store, private readonly tree: Pick<Tree, 'stagePeer'>,
    private readonly identityOf: () => { tree: string; boot: string }, private readonly service: Directory,
    private readonly credentials: CredentialEnvironment, private readonly network: NetworkEnvironment, private readonly exports: GrowthExports) {}
  get identity() { return this.identityOf().tree }
  private signing() {
    const stored = this.store.read().peerIdentity;
    if (stored) return stored;
    const keys = generateKeyPairSync('ed25519');
    const value = {
      key: keys.publicKey.export({ type: 'spki', format: 'pem' }).toString(),
      secret: this.credentials.put(keys.privateKey.export({ type: 'pkcs8', format: 'pem' }).toString()),
    };
    return this.store.write(next => (next.peerIdentity ??= value));
  }
  private identityRecord(): Identity { return { ...this.identityOf(), key: this.signing().key } }
  private signed<T>(value: T): Signed<T> {
    return { body: value, signature: sign(null, Buffer.from(digest(value)), this.credentials.get(this.signing().secret)).toString('base64url') };
  }
  display() {
    const invitations = (this.store.read().invitations ?? []).map(({ secret: _secret, ...entry }) => entry);
    const peers = (this.store.read().peers ?? []).map(({ secret: _secret, agreement: _agreement, ...entry }) => entry);
    return { invitations, peers };
  }
  invite(args: Args) {
    const issuedTo = string(args.tree, '对端 Tree');
    if (issuedTo === this.identity) throw new Error('Peer 必须是独立 Tree');
    const capabilities = selected(args.capabilities);
    this.checkExports(capabilities);
    const hours = args.hours === undefined ? 24 : Number(args.hours);
    if (!Number.isFinite(hours) || hours <= 0 || hours > 720) throw new Error('邀请有效期必须在 0–720 小时内');
    const token = randomBytes(32).toString('base64url');
    const invitation: Invitation = {
      id: randomUUID(), tree: this.identity, issuedTo, capabilities, expires: Date.now() + hours * 3_600_000,
      secret: this.credentials.put(token),
    };
    this.store.write(next => { (next.invitations ??= []).push(invitation) });
    const { secret: _secret, ...publicValue } = invitation;
    return { ...publicValue, token, key: this.signing().key };
  }
  private checkExports(capabilities: QueryName[]) {
    const current = this.exports.peerExports();
    for (const name of capabilities) if (!allowed.has(name) && !current.some(item => item.capability === name)) {
      throw new PeerError(403, 'Growth 未开放此能力');
    }
  }
  private async request(url: string, token: string, params: Args, signal?: AbortSignal) {
    const combined = AbortSignal.any([this.stopped.signal, AbortSignal.timeout(8000), ...(signal ? [signal] : [])]);
    const send = () => this.network.request(url, {
      method: 'POST', redirect: 'error', signal: combined,
      headers: { authorization: 'Bearer ' + token, 'x-mokrew-tree': this.identity, 'content-type': 'application/json' },
      body: JSON.stringify(params),
    });
    let response: Response;
    try { response = await send() }
    catch (error) {
      const cause = error instanceof Error ? error.cause : undefined;
      if (!(cause instanceof Error) || !('code' in cause) || !['ECONNRESET', 'EPIPE', 'UND_ERR_SOCKET'].includes(String(cause.code))) throw error;
      await delay(25, undefined, { signal: combined });
      response = await send();
    }
    if (!response.ok) { await response.body?.cancel(); throw new PeerError(response.status, 'Peer 拒绝请求 HTTP ' + response.status) }
    const reply:unknown=await response.json();
    return record(reply).result;
  }

  async connect(args: Args, signal: AbortSignal) {
    const tree = string(args.tree, '对端 Tree');
    if (tree === this.identity) throw new Error('Peer 必须是独立 Tree');
    const url = peerEndpoint(args.url).href;
    const capabilities = selected(args.capabilities);
    const token = string(args.token, 'Peer 凭据');
    const existing = this.store.read().peers?.find(item => item.tree === tree && item.url === url
      && digest(item.capabilities) === digest(capabilities) && this.credentials.get(item.secret) === token);
    const config = existing ?? {
      id: randomUUID(), tree, url, capabilities, expires: 0, secret: this.credentials.put(token),
      ...(typeof args.key === 'string' ? { key: args.key } : {}),
    };
    await this.ensure(config, signal);
    return this.display();
  }
  private ensure(config: PeerConfig, signal?: AbortSignal): Promise<LocalBond> {
    const bound = this.outbound.get(config.id);
    if (bound?.endpoint && bound.terms.expires > Date.now()) return Promise.resolve(bound);
    const pending = this.connecting.get(config.id);
    if (pending) return pending.task;
    const controller = new AbortController();
    const cancellation = AbortSignal.any([controller.signal, this.stopped.signal, ...(signal ? [signal] : [])]);
    const task = this.establish(config, cancellation).finally(() => this.connecting.delete(config.id));
    this.connecting.set(config.id, { controller, task });
    return task;
  }
  private async establish(config: PeerConfig, signal: AbortSignal): Promise<LocalBond> {
    const token = this.credentials.get(config.secret);
    const ask = (params: Args) => this.request(config.url, token, params, signal);
    const current = this.identityRecord();
    const offer = decode(await ask({ action: 'describe' }), isOffer);
    const { issuer, audience, invitation, expires, capabilities, challenge } = offer.body;
    if (!issuer || issuer.tree !== config.tree || audience !== current.tree || expires <= Date.now()
      || !authentic(offer, config.key ?? issuer.key) || config.key && issuer.key !== config.key
      || !config.capabilities.every(name => selected(capabilities).includes(name))) {
      throw new Error('对端身份或双方授权范围不一致');
    }
    const contract = trait<Directory>(peerTrait, 'call', ...config.capabilities);
    const id = digest([invitation, issuer.tree, current.tree, contract]);
    let terms: Terms = { id, invitation, provider: issuer, consumer: current, expires, trait: contract, offer: challenge };
    const prior = config.agreement;
    if (prior && prior.terms.id === id && prior.terms.provider.boot === issuer.boot && prior.terms.consumer.boot === current.boot) {
      terms = prior.terms;
    }
    const remote = verifyReceipt(await ask({ action: 'commit', proposal: this.signed(terms) }), terms, issuer);
    signal.throwIfAborted();
    const cached = this.outbound.get(config.id);
    const transcript = digest(terms);
    const calls: Directory = Object.fromEntries(config.capabilities.map(name => [name, (requestSignal?: AbortSignal, input?: unknown) => {
      const query = this.signed({ id, transcript, operation: name, request: randomUUID(), input });
      return this.request(config.url, token, { action: 'query', query }, requestSignal);
    }] as const));
    const local = cached && digest(cached.terms) === transcript ? cached : this.stage(terms, calls, issuer.tree, true);
    if (cached && local !== cached) cached.staged.close();
    this.outbound.set(config.id, local);
    const agreement = { terms, local: local.receipt, remote };
    this.store.write(next => {
      next.peers = [...(next.peers ?? []).filter(item => item.id !== config.id), { ...config, key: issuer.key, expires, agreement }];
    });
    const confirmed = verifyReceipt(await ask({ action: 'confirm', id, receipt: local.receipt }), terms, issuer);
    signal.throwIfAborted();
    if (digest(confirmed) !== digest(remote)) throw new Error('Peer 确认与已提交收据不一致');
    local.endpoint = local.staged.activate();
    return local;
  }

  async accept(identity: string, token: string, data: Args, signal?: AbortSignal) {
    const bytes = Buffer.from(token);
    const grant = (this.store.read().invitations ?? []).find(item => {
      if (item.issuedTo !== identity || item.expires <= Date.now()) return false;
      const expected = Buffer.from(this.credentials.get(item.secret));
      return expected.length === bytes.length && timingSafeEqual(expected, bytes);
    });
    if (!grant) throw new PeerError(403, '此 Tree 未取得 Peer 授权');
    switch (data.action) {
      case 'describe': {
        for (const [id, challenge] of this.challenges) if (challenge.expires <= Date.now()) this.challenges.delete(id);
        const challenge = randomUUID();
        this.challenges.set(challenge, { grant: grant.id, expires: Date.now() + 45_000 });
        return this.signed<Offer>({ issuer: this.identityRecord(), audience: identity, invitation: grant.id,
          capabilities: grant.capabilities, expires: grant.expires, challenge });
      }
      case 'commit': return this.acceptCommit(grant, data.proposal);
      case 'confirm': {
        const id = string(data.id, 'Peer Bond ID');
        const agreement = this.agreement(grant, id);
        const local = this.inbound.get(id);
        if (!local || agreement.terms.provider.boot !== this.identityOf().boot) throw new PeerError(409, 'Peer Bond 需要重新联结');
        const remote = verifyReceipt(data.receipt, agreement.terms, agreement.terms.consumer);
        this.saveAgreement({ ...agreement, remote });
        local.endpoint = local.staged.activate();
        return local.receipt;
      }
      case 'query': {
        const request = decode(data.query, isQuery);
        const { id, transcript, operation } = request.body;
        const agreement = this.agreement(grant, id);
        if (!authentic(request, agreement.terms.consumer.key) || !grant.capabilities.includes(operation)
          || !agreement.terms.trait.operations.includes(operation)) throw new PeerError(403, 'Peer 未取得此能力');
        if (transcript !== digest(agreement.terms) || agreement.terms.provider.boot !== this.identityOf().boot) {
          throw new PeerError(409, 'Peer Bond 需要重新联结');
        }
        const endpoint = this.inbound.get(id)?.endpoint;
        if (!agreement.remote || !endpoint) throw new PeerError(409, 'Peer Bond 尚未激活');
        this.checkExports([operation]);
        const handler = endpoint[operation];
        if (!handler) throw new PeerError(403, 'Peer 操作未声明');
        return handler.call(endpoint, signal, request.body.input);
      }
      default: throw new PeerError(403, 'Peer 操作未声明');
    }
  }
  private agreement(grant: Invitation, id: string): PeerAgreement {
    const found = this.store.read().peerAgreements?.find(item => item.terms.id === id && item.terms.invitation === grant.id);
    if (!found) throw new PeerError(409, 'Peer Bond 需要重新联结');
    return found;
  }
  private saveAgreement(agreement: PeerAgreement): void {
    this.store.write(next => {
      next.peerAgreements = [...(next.peerAgreements ?? []).filter(item => item.terms.id !== agreement.terms.id), agreement];
    });
  }
  private acceptCommit(grant: Invitation, value: unknown) {
    const proposal = decode(value, isTerms);
    const terms = proposal.body;
    const { consumer, provider } = terms;
    const operations = selected(terms.trait?.operations);
    const contract = trait<Directory>(peerTrait, 'call', ...operations);
    if (!consumer || consumer.tree !== grant.issuedTo || !consumer.boot || !authentic(proposal, consumer.key)
      || digest(provider) !== digest(this.identityRecord()) || terms.invitation !== grant.id || terms.expires !== grant.expires
      || terms.id !== digest([grant.id, this.identity, consumer.tree, contract]) || digest(terms.trait) !== digest(contract)
      || !operations.every(name => grant.capabilities.includes(name))) throw new PeerError(403, 'Peer 绑定提案越权或无效');
    const old = this.store.read().peerAgreements?.find(item => item.terms.id === terms.id);
    if (old && old.terms.consumer.key !== consumer.key) throw new PeerError(403, 'Peer 密钥与已验证身份不一致');
    const cached = this.inbound.get(terms.id);
    if (cached && digest(cached.terms) === digest(terms)) return cached.receipt;
    const challenge = this.challenges.get(terms.offer);
    if (!challenge || challenge.grant !== grant.id || challenge.expires < Date.now()) throw new PeerError(409, 'Peer 提案已过期');
    this.checkExports(operations);
    const exposed = { ...this.service };
    for (const name of operations) if (!allowed.has(name)) {
      exposed[name] = (signal, input) => this.exports.readExport(name, input, signal);
    }
    const staged = this.stage(terms, exposed, consumer.tree, false);
    try { this.saveAgreement({ terms, local: staged.receipt }) }
    catch (error) { staged.staged.close(); throw error }
    cached?.staged.close();
    this.inbound.set(terms.id, staged);
    this.challenges.delete(terms.offer);
    return staged.receipt;
  }

  async invoke(id: string, action: string, signal?: AbortSignal, input?: unknown) {
    const config = this.store.read().peers?.find(item => item.id === id);
    if (!config || !queryName(action) || !config.capabilities.includes(action) || config.expires <= Date.now()) throw new Error('未取得有效 Peer 授权');
    const run = async () => {
      const current = this.store.read().peers?.find(item => item.id === id);
      if (!current) throw new Error('Peer 授权已撤销');
      const { endpoint } = await this.ensure(current, signal);
      const handler = endpoint?.[action];
      if (!handler) throw new Error('Peer Bond 尚未激活');
      return handler.call(endpoint, signal, input);
    };
    try { return await run() }
    catch (error) {
      if (!(error instanceof PeerError)) throw error;
      if (error.status === 403) {
        this.drop(this.outbound, id);
        this.store.write(next => {
          const connection = next.peers?.find(peer => peer.id === id);
          if (connection) connection.expires = 0;
        });
        throw error;
      }
      if (error.status !== 409) throw error;
      this.drop(this.outbound, id);
      return run();
    }
  }
  revoke(id: string) {
    const accepted = this.store.read().peerAgreements?.filter(item => item.terms.invitation === id) ?? [];
    this.store.write(next => {
      next.peers = (next.peers ?? []).filter(item => item.id !== id);
      next.invitations = (next.invitations ?? []).filter(item => item.id !== id);
      next.peerAgreements = (next.peerAgreements ?? []).filter(item => item.terms.invitation !== id);
    });
    this.connecting.get(id)?.controller.abort(new Error('Peer 授权已撤销'));
    for (const agreement of accepted) this.drop(this.inbound, agreement.terms.id);
    this.drop(this.outbound, id);
    return this.display();
  }
  private drop(cache: Map<string, LocalBond>, id: string): void {
    const local = cache.get(id);
    cache.delete(id);
    local?.staged.close();
  }
  async close(): Promise<void> {
    this.stopped.abort(new Error('Peer Growth 已退出'));
    await Promise.allSettled([...this.connecting.values()].map(item => item.task));
    for (const cache of [this.inbound, this.outbound]) for (const id of cache.keys()) this.drop(cache, id);
  }
  private stage(terms: Terms, value: Directory, remote: string, outgoing: boolean): LocalBond {
    const transcript = digest(terms);
    const identity = 'mokrew.peer.' + (outgoing ? 'out.' : 'in.') + transcript.slice(0, 32);
    const { contract: embedded, ...contract } = terms.trait;
    if (embedded !== undefined) throw new Error('Peer 声明不能携带本地实现');
    const staged = this.tree.stagePeer(descriptor(identity + '.consumer', [], [contract]),
      descriptor(identity + '.provider', [contract]), contract, value,
      { id: terms.id, transcript, remote }, terms.expires - Date.now());
    return { terms, staged, receipt: this.signed<Receipt>({ transcript, identity: this.identityRecord(),
      bond: staged.record.id, generation: staged.record.generation }) };
  }
}

export const peerOperations = {
  'peer.list': owner => owner.display(),
  'peer.invite': (owner, args) => owner.invite(args),
  'peer.connect': (owner, args, signal) => owner.connect(args, signal),
  'peer.call': (owner, args, signal) => owner.invoke(string(args.id, 'Peer'), string(args.action, 'Peer 动作'), signal, args.input),
  'peer.revoke': (owner, args) => owner.revoke(string(args.id, 'Peer')),
} satisfies Operations<Peers>;
