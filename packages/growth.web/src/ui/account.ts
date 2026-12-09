import { accountPage } from '@mokrew/contracts/account';
import type { AccountAvatar, AccountIssue, AccountProfile, AccountStatus } from '@mokrew/contracts/account';
import type { Label } from '@mokrew/workbench/workbench-ui';
import { button, element, icon } from './dom.js';
import type { Workbench } from './web.js';

const issues: Record<AccountIssue, Label> = {
  unavailable: 'accountUnavailable', denied: 'accountDenied', expired: 'accountExpired',
  cancelled: 'accountCancelled', credentials: 'accountCredentials', revocation: 'accountRevocation',
};

export class AccountControl {
  private readonly control: HTMLButtonElement;
  private state?: AccountStatus;
  private stamp = '';
  private avatarUrl?: string;
  private dialog?: HTMLDialogElement;
  private busy = false;
  private feedback?: Label;

  constructor(private readonly app: Workbench) {
    this.control = button(app.tr('account'), () => this.open(), undefined, 'account-rail-button');
    this.control.dataset.railView = 'account';
    this.control.setAttribute('aria-haspopup', 'dialog');
  }

  railButton(): HTMLButtonElement {
    this.drawControl();
    return this.control;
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
    this.stamp = stamp;
    this.drawControl();
    this.drawDialog();
  }

  private async fetchAvatar(version: string): Promise<void> {
    try {
      const image = await this.app.api<AccountAvatar | null>('account.avatar', {}, AbortSignal.timeout(10_000), false, true);
      if (this.state?.profile?.avatar !== version || !image || !/^image\/(?:png|jpeg|webp)$/u.test(image.mime)
        || image.data.length > 700_000 || !/^[A-Za-z0-9+/]+={0,2}$/u.test(image.data)) return;
      this.avatarUrl = 'data:' + image.mime + ';base64,' + image.data;
      this.drawControl();
      this.drawDialog();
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
    const label = this.state?.profile ? this.app.tr('account') + ' · ' + this.state.profile.name : this.app.tr('accountSignIn');
    this.control.setAttribute('aria-label', label);
    this.control.dataset.hint = label;
  }

  private open(): void {
    if (this.dialog?.open) return;
    this.app.popups.closeAll();
    this.feedback = undefined;
    const dialog = element('dialog', 'account-dialog');
    dialog.setAttribute('aria-labelledby', 'mokrew-account-heading');
    this.dialog = dialog;
    dialog.addEventListener('close', () => {
      if (this.dialog === dialog) this.dialog = undefined;
      dialog.remove();
      this.control.focus({ preventScroll: true });
    }, { once: true });
    document.body.append(dialog);
    this.drawDialog();
    dialog.showModal();
  }

  private drawDialog(): void {
    const dialog = this.dialog;
    if (!dialog) return;
    const previous = (document.activeElement as HTMLElement | null)?.dataset.accountAction;
    const focused = dialog.contains(document.activeElement);
    const status = this.state;
    const profile = status?.profile;
    const header = element('header', 'account-dialog-header');
    const title = element('h2', '', this.app.tr(profile ? 'accountDetails' : 'accountSignIn'));
    title.id = 'mokrew-account-heading';
    header.append(title, button(this.app.tr('close'), () => dialog.close(), 'x'));
    const body = element('section', 'account-dialog-body');
    const footer = element('footer', 'account-dialog-actions');
    const feedback = this.feedback ?? (status?.issue && issues[status.issue]);
    if (profile) {
      const identity = element('div', 'account-identity');
      identity.append(this.avatar(profile), element('div', 'account-identity-copy'));
      identity.lastElementChild!.append(element('strong', '', profile.name), element('span', 'muted', profile.id));
      body.append(identity);
      if (status?.state === 'offline') body.append(element('span', 'muted', this.app.tr('accountOffline')));
      if (status?.website) footer.append(this.link('accountManage', accountPage(status.website + '/account', status.website, '/account').href));
      footer.append(this.action('accountLogout', 'logout', () => this.request('account.logout')));
    } else if (status?.authorization) {
      const authorization = status.authorization;
      body.append(element('p', 'muted', this.app.tr('accountCheckCode')));
      const code = element('output', 'account-authorization-code', authorization.code);
      code.setAttribute('aria-label', this.app.tr('accountCode'));
      body.append(code);
      const url = accountPage(authorization.browserUrl, status.website, '/activate').href;
      footer.append(this.link('accountOpenApproval', url),
        this.action('accountCopyLink', 'copy', async () => { await navigator.clipboard.writeText(url); this.feedback = 'accountLinkCopied' }),
        this.action('accountCancel', 'cancel', () => this.request('account.cancel')));
    } else {
      body.append(element('p', 'muted', this.app.tr('accountSignInHint')));
      footer.append(this.action(status?.state === 'authorizing' ? 'accountWaiting' : 'accountOpenBrowser', 'login', () => this.begin(), true));
    }
    if (feedback) {
      const notice = element('p', 'account-feedback', this.app.tr(feedback));
      notice.setAttribute('role', 'status');
      body.append(notice);
    }
    dialog.replaceChildren(header, body, footer);
    if (focused && previous) dialog.querySelector<HTMLElement>('[data-account-action="' + previous + '"]')?.focus();
  }

  private action(label: Label, action: string, run: () => Promise<unknown>, primary = false): HTMLButtonElement {
    const control = button(this.app.tr(label), () => {
      if (this.busy) return;
      const result = run();
      this.busy = true;
      this.drawDialog();
      void result.catch(() => { this.feedback = 'accountUnavailable' }).finally(() => {
        this.busy = false;
        this.drawDialog();
      });
    }, undefined, primary ? 'primary-button' : 'flat-button');
    control.dataset.accountAction = action;
    control.disabled = this.busy || action === 'login' && this.state?.state === 'authorizing';
    return control;
  }

  private link(label: Label, url: string): HTMLAnchorElement {
    const link = element('a', 'flat-button account-link', this.app.tr(label));
    link.href = url;
    link.target = '_blank';
    link.rel = 'noopener noreferrer';
    return link;
  }

  private async request(action: string): Promise<AccountStatus> {
    this.feedback = undefined;
    const state = await this.app.api<AccountStatus>(action, {}, AbortSignal.timeout(12_000), false, true);
    this.apply(state);
    return state;
  }

  private async begin(): Promise<void> {
    const dialog = this.dialog;
    // Reserve the tab during the click so browser popup protection can stay enabled.
    const tab = window.mokrew ? null : window.open('about:blank', '_blank');
    if (tab) tab.opener = null;
    let used = false;
    try {
      const state = await this.request('account.login');
      if (!state.authorization || !dialog?.open) return;
      const url = accountPage(state.authorization.browserUrl, state.website, '/activate').href;
      if (tab && !tab.closed) { tab.location.replace(url); used = true }
      else if (window.mokrew) window.open(url, '_blank', 'noopener,noreferrer');
    } finally {
      if (tab && !used) tab.close();
    }
  }
}
