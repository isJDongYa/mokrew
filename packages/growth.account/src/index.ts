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
import { optionalField } from '@mokrew/contracts/field-values';
import { setTimeout as delay } from 'node:timers/promises';
import { accountSiteOrigin, canonicalAccountOrigin } from '@mokrew/contracts/account';
import type { DeviceRoute, AccountEvents, AccountIssue, AccountStatus, SavedAccount } from '@mokrew/contracts/account';
import type { ManagedCredentialEnvironment } from '@mokrew/contracts/environment';
import { managedCredential, net } from '@mokrew/contracts/environment-traits';
import { operationsFor } from '@mokrew/contracts/operations';
import type { Operations } from '@mokrew/contracts/operations';
import type { Wiring } from '@mokrew/growth';
import type { StorageContext } from '@mokrew/growth/module';
import type { Store } from '@mokrew/storage';
import { AccountService, AccountServiceError } from './service.js';
import type { AccountTokens, DeviceGrant } from './service.js';

type Attempt = {
  controller: AbortController;
  ready: Promise<AccountStatus>;
  grant?: DeviceGrant;
};

class AccountStorageError extends Error {}

export class Account implements AccountEvents {
  private readonly listeners = new Set<() => void>();
  private readonly lifetime = new AbortController();
  private session = new AbortController();
  private attempt: Attempt | undefined;
  private timer?: ReturnType<typeof setTimeout>;
  private syncing: Promise<AccountStatus> | undefined;
  private access: Pick<AccountTokens, 'expiresAt' | 'access'> | undefined;
  private offline = true;
  private issue: AccountIssue | undefined;

  constructor(private readonly store: Store, private readonly credentials: ManagedCredentialEnvironment,
    private readonly service?: AccountService) {
    if (!service) this.issue = 'unavailable';
  }

  private saved(): SavedAccount | undefined {
    const account = this.store.read().account;
    return account && account.origin === this.service?.origin ? account : undefined;
  }

  snapshot(): AccountStatus {
    const saved = this.saved();
    return {
      state: this.attempt ? 'authorizing' : saved ? this.offline ? 'offline' : 'signed-in' : 'signed-out',
      website: this.service?.origin ?? canonicalAccountOrigin, ...optionalField('profile', saved?.profile),
      ...optionalField('authorization', this.attempt?.grant?.authorization), ...optionalField('issue', this.issue),
    };
  }

  async deviceRequest(route: DeviceRoute, fields: Record<string, unknown>, signal: AbortSignal) {
    const lifetime = this.session.signal;
    if (!this.service || !this.saved()) throw new AccountServiceError('signed_out');
    if (this.offline || !this.access || this.access.expiresAt-Date.now() < 20000) await this.refresh();
    lifetime.throwIfAborted();
    if (!this.access || this.offline) throw new AccountServiceError('unavailable');
    const result = await this.service.devices(route, fields, this.access.access, AbortSignal.any([lifetime,signal]));
    lifetime.throwIfAborted();
    return result;
  }

  avatar() { return this.saved()?.avatar }

  subscribe(listener: () => void) {
    this.listeners.add(listener);
    return () => { this.listeners.delete(listener) };
  }

  private changed(): void { for (const listener of this.listeners) listener() }

  private report(issue?: AccountIssue): void {
    if (this.issue !== issue) { this.issue = issue; this.changed() }
  }

  recover(): void {
    if (this.saved()) void this.refresh();
  }

  login(): Promise<AccountStatus> {
    if (!this.service || this.saved()) return Promise.resolve(this.snapshot());
    if (this.attempt) return this.attempt.ready;
    const service = this.service;
    const controller = new AbortController();
    const ready = Promise.resolve().then(() => this.begin(service, attempt));
    const attempt: Attempt = { controller, ready };
    this.attempt = attempt;
    this.issue = undefined;
    this.changed();
    return ready;
  }

  private async begin(service: AccountService, attempt: Attempt): Promise<AccountStatus> {
    const signal = attempt.controller.signal;
    try {
      attempt.grant = await service.begin(signal);
      signal.throwIfAborted();
      this.changed();
      void this.waitForApproval(service, attempt, attempt.grant);
    } catch {
      if (!signal.aborted && this.attempt === attempt) this.finish(attempt, 'unavailable');
    }
    return this.snapshot();
  }

  private async waitForApproval(service: AccountService, attempt: Attempt, grant: DeviceGrant): Promise<void> {
    const signal = attempt.controller.signal;
    let interval = grant.interval;
    let tokens: AccountTokens | undefined;
    let issue: AccountIssue | undefined = 'expired';
    let accepted = false;
    try {
      while (Date.now() < grant.authorization.expiresAt) {
        const next = Math.min(interval, grant.authorization.expiresAt - Date.now());
        await delay(Math.max(0, next), undefined, { signal, ref: false });
        if (Date.now() >= grant.authorization.expiresAt) break;
        try {
          tokens ??= await service.poll(grant.deviceCode, signal);
          const identity = await service.profile(tokens.access, signal);
          signal.throwIfAborted();
          this.saveNew(service.origin, tokens.refresh, identity);
          this.access = { access: tokens.access, expiresAt: tokens.expiresAt };
          this.offline = false;
          accepted = true;
          issue = undefined;
          this.schedule();
          break;
        } catch (error) {
          signal.throwIfAborted();
          if (error instanceof AccountStorageError) { issue = 'credentials'; break }
          const code = error instanceof AccountServiceError ? error.code : undefined;
          if (code === 'policy_required') { issue = 'policy'; break }
          if (code === 'access_denied') { issue = 'denied'; break }
          if (code === 'expired_token' || code === 'invalid_grant') break;
          if (code === 'slow_down') interval = Math.max(interval + 5000, error instanceof AccountServiceError ? error.interval ?? 0 : 0);
          else if (code !== 'authorization_pending') interval = Math.max(interval, Math.min(30_000, interval * 2));
          this.report(code === 'authorization_pending' || code === 'slow_down' ? undefined : 'unavailable');
        }
      }
    } catch {
      if (!signal.aborted) issue = 'unavailable';
    } finally {
      if (tokens && !accepted) void service.revoke(tokens.refresh, this.lifetime.signal).catch(() => {});
      if (this.attempt === attempt) this.finish(attempt, issue);
    }
  }

  private finish(attempt: Attempt, issue?: AccountIssue): void {
    if (this.attempt !== attempt) return;
    this.attempt = undefined;
    this.issue = issue;
    this.changed();
  }

  private saveNew(origin: string, refresh: string, identity: Pick<SavedAccount, 'profile' | 'avatar'>): void {
    const prior = this.store.read().account;
    let id: string | undefined;
    try {
      id = this.credentials.put(refresh);
      const account = { origin, credential: id, ...identity };
      this.store.write(next => { next.account = account });
    } catch {
      if (id) this.removeCredential(id);
      throw new AccountStorageError('account credential');
    }
    if (prior) this.removeCredential(prior.credential);
  }

  private removeCredential(id: string): void {
    try { this.credentials.remove(id) }
    catch { /* The stored account only references the current credential. */ }
  }

  private stopAttempt(issue?: AccountIssue): void {
    const active = this.attempt;
    if (!active) return;
    this.finish(active, issue);
    active.controller.abort();
    if (active.grant && this.service) void this.service.cancel(active.grant.deviceCode, this.lifetime.signal).catch(() => {});
  }

  cancel(): AccountStatus {
    this.stopAttempt('cancelled');
    return this.snapshot();
  }

  private stopSession(): void {
    clearTimeout(this.timer);
    this.session.abort();
    this.session = new AbortController();
    this.syncing = undefined;
    this.access = undefined;
    this.offline = true;
  }

  private discard(account: SavedAccount, issue?: AccountIssue): void {
    this.stopSession();
    this.store.write(next => { delete next.account });
    this.removeCredential(account.credential);
    this.issue = issue;
    this.changed();
  }

  async logout(): Promise<AccountStatus> {
    this.stopAttempt();
    const account = this.saved();
    if (!account || !this.service) return this.snapshot();
    let refresh: string;
    try { refresh = this.credentials.get(account.credential) }
    catch {
      this.discard(account, 'credentials');
      return this.snapshot();
    }
    this.discard(account);
    const signedOut = this.session;
    try { await this.service.revoke(refresh, this.lifetime.signal) }
    catch {
      if (this.session === signedOut && !this.lifetime.signal.aborted && !this.attempt && !this.saved()) {
        this.report('revocation');
      }
    }
    return this.snapshot();
  }

  refresh(): Promise<AccountStatus> {
    const account = this.saved();
    if (!account || !this.service) return Promise.resolve(this.snapshot());
    if (this.syncing) return this.syncing;
    clearTimeout(this.timer);
    const service = this.service;
    const signal = this.session.signal;
    const sync = this.sync(service, account, signal).finally(() => { if (this.syncing === sync) this.syncing = undefined });
    return this.syncing = sync;
  }

  private async renew(service: AccountService, account: SavedAccount, signal: AbortSignal): Promise<string> {
    let secret: string;
    try { secret = this.credentials.get(account.credential) }
    catch { throw new AccountStorageError('account credential') }
    const tokens = await service.refresh(secret, signal);
    signal.throwIfAborted();
    try { this.credentials.put(tokens.refresh, account.credential) }
    catch { throw new AccountStorageError('account credential') }
    this.access = { access: tokens.access, expiresAt: tokens.expiresAt };
    return tokens.access;
  }

  private async sync(service: AccountService, account: SavedAccount, signal: AbortSignal): Promise<AccountStatus> {
    try {
      const access = this.access && this.access.expiresAt - Date.now() > 60_000
        ? this.access.access : await this.renew(service, account, signal);
      const identity = await service.profile(access, signal, account).catch(async (error: unknown) => {
        if (!(error instanceof AccountServiceError) || error.code !== 'invalid_token') throw error;
        return service.profile(await this.renew(service, account, signal), signal, account);
      });
      signal.throwIfAborted();
      if (account.profile.id !== identity.profile.id) throw new AccountServiceError('invalid_grant');
      this.offline = false;
      this.issue = undefined;
      if (account.profile.name !== identity.profile.name || account.profile.avatar !== identity.profile.avatar) {
        this.store.write(next => { next.account = { ...account, ...identity } });
      }
      this.changed();
      this.schedule();
    } catch (error) {
      if (signal.aborted) return this.snapshot();
      if (error instanceof AccountServiceError && error.code === 'policy_required') {
        this.discard(account, 'policy');
      } else if (error instanceof AccountServiceError && ['invalid_grant', 'invalid_token'].includes(error.code)) {
        this.discard(account, 'expired');
      } else {
        this.offline = true;
        this.issue = error instanceof AccountStorageError ? 'credentials' : 'unavailable';
        this.changed();
        this.schedule(30_000);
      }
    }
    return this.snapshot();
  }

  private schedule(ms = 4 * 60_000): void {
    clearTimeout(this.timer);
    if (this.lifetime.signal.aborted) return;
    const expires = this.access && !this.offline ? Math.max(1000, this.access.expiresAt - Date.now() - 60_000) : ms;
    this.timer = setTimeout(() => void this.refresh(), Math.min(ms, expires));
    this.timer.unref();
  }

  close(): void {
    this.lifetime.abort();
    this.stopSession();
    const attempt = this.attempt;
    this.attempt = undefined;
    attempt?.controller.abort();
    this.listeners.clear();
  }
}

const accountOperations = {
  'account.status': account => account.snapshot(),
  'account.avatar': account => account.avatar() ?? null,
  'account.login': account => account.login(),
  'account.cancel': account => account.cancel(),
  'account.logout': account => account.logout(),
  'account.refresh': account => account.refresh(),
} satisfies Operations<Account>;

export function start(wiring: Wiring, { store }: StorageContext) {
  const network = wiring.use(net);
  let origin: string | undefined;
  try { origin = accountSiteOrigin(process.env.MOKREW_ACCOUNT_ORIGIN ?? canonicalAccountOrigin) }
  catch { /* Local work remains available if the account endpoint is misconfigured. */ }
  const owner = new Account(store, wiring.use(managedCredential), origin ? new AccountService(origin, network) : undefined);
  return Object.assign(owner, operationsFor(owner, accountOperations));
}

export function release(owner: Account): void { owner.close() }
