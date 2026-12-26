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
import { readAccountStatus } from '@mokrew/contracts/action-results';
import { choice, nullable, reader, shape, text } from '@mokrew/contracts/response-checks';
import { accountPage } from '@mokrew/contracts/account';
import type { AccountIssue, AccountProfile, AccountStatus } from '@mokrew/contracts/account';
import { accountMethods, accountPolicyLinks, accountRecoveryUrl, accountSecurityUrl, type Label } from '@mokrew/workbench/workbench-ui';
import { button, element, icon } from '@mokrew/workbench/ui/elements';
import type { Panel } from './panels.js';
import type { Workbench } from './web.js';

const readAvatar = reader(nullable(shape({mime: choice('image/png', 'image/jpeg', 'image/webp'), data: text})), 'account.avatar');

const issues: Record<AccountIssue, Label> = {
  unavailable: 'accountUnavailable', denied: 'accountDenied', expired: 'accountExpired',
  cancelled: 'accountCancelled', credentials: 'accountCredentials', revocation: 'accountRevocation', policy: 'accountPolicyRequired',
};

export class AccountControl {
  private readonly control: HTMLButtonElement;
  private state: AccountStatus | undefined;
  private stamp = '';
  private avatarUrl: string | undefined;
  private center: HTMLElement | undefined;
  private onboarding = false;
  private setupLogin = false;
  private busy = false;
  private feedback: Label | undefined;

  constructor(private readonly app: Workbench) {
    this.control = button(app.tr('management'), () => {
      this.control.focus({ preventScroll: true });
      app.openManagement();
    }, undefined, 'account-rail-button');
    this.control.dataset.railView = 'account';
    this.control.setAttribute('aria-haspopup', 'dialog');
    this.setExpanded(false);
  }

  railButton(): HTMLButtonElement {
    this.drawControl();
    return this.control;
  }

  setExpanded(expanded: boolean): void { this.control.setAttribute('aria-expanded', String(expanded)) }

  mount(parent: HTMLElement, onboarding = false): Panel {
    const center = element('section', 'management-account');
    center.setAttribute('aria-label', this.app.tr('account'));
    center.tabIndex = -1;
    parent.append(center);
    this.center = center;
    this.onboarding = onboarding;
    this.drawCenter();
    // The normal workbench event subscription starts after setup.
    const poll = onboarding ? window.setInterval(() => {
      const current = this.state;
      if (this.busy || current?.state !== 'authorizing') return;
      void this.app.api('account.status', {}, AbortSignal.timeout(1000), false, true).then(readAccountStatus).then(next => {
        if (this.center === center && current === this.state) this.apply(next);
      }).catch(() => {});
    }, 1200) : undefined;
    return { key: 'account', dispose: () => {
      window.clearInterval(poll);
      this.center = undefined;
      this.onboarding = false;
      this.feedback = undefined;
    } };
  }

  async skipLogin(): Promise<void> {
    if (!this.setupLogin) return;
    this.setupLogin = false;
    if (this.busy || this.state?.state === 'authorizing') await this.request('account.cancel');
  }

  apply(next?: AccountStatus): void {
    const stamp = JSON.stringify(next) ?? '';
    if (stamp === this.stamp) return;
    const avatar = next?.profile?.avatar;
    if (avatar !== this.state?.profile?.avatar) {
      this.avatarUrl = undefined;
      if (avatar) void this.fetchAvatar(avatar);
    }
    this.state = next;
    if (next?.state !== 'authorizing') this.setupLogin = false;
    this.stamp = stamp;
    this.drawControl();
    this.drawCenter();
  }

  private async fetchAvatar(version: string): Promise<void> {
    try {
      const image = readAvatar(await this.app.api('account.avatar', {}, AbortSignal.timeout(10_000), false, true));
      if (this.state?.profile?.avatar !== version || !image || !/^image\/(?:png|jpeg|webp)$/u.test(image.mime)
        || image.data.length > 700_000 || !/^[A-Za-z0-9+/]+={0,2}$/u.test(image.data)) return;
      this.avatarUrl = 'data:' + image.mime + ';base64,' + image.data;
      this.drawControl();
      this.drawCenter();
    } catch { /* Keep the account's initials when an avatar is unavailable. */ }
  }

  private avatar(profile?: AccountProfile): HTMLElement {
    const node = element('span', 'account-avatar');
    node.setAttribute('aria-hidden', 'true');
    if (!profile) node.append(icon('user-round'));
    else if (this.avatarUrl) {
      const image = element('img');
      image.src = this.avatarUrl;
      image.alt = '';
      image.addEventListener('error', () => { node.textContent = Array.from(profile.name)[0] ?? '' }, { once: true });
      node.append(image);
    } else node.textContent = (Array.from(profile.name)[0] ?? '').toLocaleUpperCase(this.app.language);
    return node;
  }

  private drawControl(): void {
    this.control.replaceChildren(this.avatar(this.state?.profile));
    const label = this.app.tr('management');
    this.control.setAttribute('aria-label', label);
    this.control.dataset.hint = label;
  }

  private drawCenter(): void {
    const center = this.center;
    if (!center) return;
    const active = document.activeElement;
    const focused = active instanceof HTMLElement && center.contains(active) ? active : undefined;
    const status = this.state;
    const profile = status?.profile;
    const identity = element('div', 'account-identity');
    const copy = element('div', 'account-identity-copy');
    const actions = element('div', 'account-center-actions');
    identity.append(this.avatar(profile), copy);
    copy.append(element('strong', '', profile?.name ?? this.app.tr(status?.state === 'authorizing' ? 'accountWaiting' : 'accountSignedOut')));
    if (profile) {
      copy.append(element('span', 'muted', profile.id));
      if (status?.state === 'offline') copy.append(element('span', 'muted', this.app.tr('accountOffline')));
      if (!this.onboarding) {
        if (status?.website) actions.append(
          this.link('accountManage', accountPage(status.website + '/account', status.website, '/account').href),
          this.link('accountSecurity', accountSecurityUrl(status.website, this.app.language)),
        );
        actions.append(this.action('accountLogout', () => this.request('account.logout')));
      } else actions.append(icon('check'));
    } else if (status?.authorization) {
      const authorization = status.authorization;
      const methods = accountMethods(authorization.methods, key => this.app.tr(key), authorization.passwordLogin);
      if (methods) copy.append(element('span', 'muted', methods));
      copy.append(element('span', 'muted', this.app.tr('accountCheckCode')));
      const code = element('output', 'account-authorization-code', authorization.code);
      code.setAttribute('aria-label', this.app.tr('accountCode'));
      copy.append(code);
      const url = accountPage(authorization.browserUrl, status.website, '/activate').href;
      actions.append(this.link('accountOpenApproval', url),
        this.action('accountCopyLink', async () => { await navigator.clipboard.writeText(url); this.feedback = 'accountLinkCopied' }),
        this.action('accountCancel', () => this.request('account.cancel')));
    } else {
      const login = this.action(this.onboarding ? 'setupLogin' : 'accountContinue', () => this.begin(), true);
      login.append(icon('external-link'));
      actions.append(login);
    }
    center.replaceChildren(identity, actions);
    if (!profile && status?.website) {
      const policies = element('div', 'account-policy-links');
      const links = accountPolicyLinks(status.website, this.app.language);
      if (status.authorization?.passwordLogin) links.push({
        label: 'accountForgotPassword', url: accountRecoveryUrl(status.website, this.app.language, status.authorization.code),
      });
      for (const { label, url } of links) {
        const link = this.link(label, url);
        link.className = 'account-policy-link';
        policies.append(link);
      }
      center.append(policies);
    }
    const feedback = this.feedback ?? (status?.issue && issues[status.issue]);
    if (feedback) {
      const notice = element('p', 'account-feedback', this.app.tr(feedback));
      notice.setAttribute('role', 'status');
      center.append(notice);
    }
    if (focused) {
      const controls = Array.from(center.querySelectorAll<HTMLElement>('[data-account-action]:not(:disabled)'));
      const previous = controls.find(control => control.dataset.accountAction === focused.dataset.accountAction);
      (previous ?? controls[0] ?? center).focus({ preventScroll: true });
    }
  }

  private action(label: Label, run: () => Promise<unknown>, primary = false): HTMLButtonElement {
    const control = button(this.app.tr(label), () => {
      if (this.busy) return;
      const result = run();
      this.busy = true;
      this.drawCenter();
      void result.catch(() => { this.feedback = 'accountUnavailable' }).finally(() => {
        this.busy = false;
        this.drawCenter();
      });
    }, undefined, primary ? 'primary-button' : 'flat-button');
    control.dataset.accountAction = label;
    control.disabled = this.busy || primary && this.state?.state === 'authorizing';
    return control;
  }

  private link(label: Label, url: string): HTMLAnchorElement {
    const link = element('a', 'flat-button account-link', this.app.tr(label));
    link.dataset.accountAction = label;
    link.href = url;
    link.target = '_blank';
    link.rel = 'noopener noreferrer';
    return link;
  }

  private async request(action: string): Promise<AccountStatus> {
    this.feedback = undefined;
    const state = readAccountStatus(await this.app.api(action, {}, AbortSignal.timeout(12_000), false, true));
    this.apply(state);
    return state;
  }

  private async begin(): Promise<void> {
    this.setupLogin = this.onboarding;
    // Reserve the tab during the click so browser popup protection can stay enabled.
    const tab = window.mokrew ? null : window.open('about:blank', '_blank');
    if (tab) Object.assign(tab,{opener:null});
    let used = false;
    try {
      const state = await this.request('account.login');
      if (!state.authorization || this.onboarding && !this.setupLogin) return;
      const url = accountPage(state.authorization.browserUrl, state.website, '/activate').href;
      if (tab && !tab.closed) { tab.location.replace(url); used = true }
      else if (window.mokrew) window.open(url, '_blank', 'noopener,noreferrer');
    } finally {
      if (tab && !used) tab.close();
    }
  }
}
