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
import { execFile } from 'node:child_process';
import { setTimeout as delay } from 'node:timers/promises';
import { accountPage } from '@mokrew/contracts/account';
import type { AccountStatus } from '@mokrew/contracts/account';
import { accountMethods, accountPolicyLinks, accountSecurityUrl, say } from '@mokrew/workbench/workbench-ui';
import type { Client } from '@mokrew/tree/transport';
import type { Result } from './conversation.js';
import { safeTerminal } from './conversation.js';

export function accountLabel(state?: AccountStatus): string {
  if (!state) return '不可用';
  if (state.issue === 'policy') return say('zh-CN', 'accountPolicyRequired');
  if (state.profile) return state.profile.name + ' (' + state.profile.id + ')' + (state.state === 'offline' ? ' · 离线' : '');
  return state.state === 'authorizing' ? '正在等待网页授权' : '未登录';
}

function openBrowser(url: URL, signal: AbortSignal): void {
  if (process.env.SSH_CONNECTION || process.env.SSH_TTY) return;
  if (process.platform === 'linux' && !(process.env.DISPLAY || process.env.WAYLAND_DISPLAY)) return;
  const command = process.platform === 'darwin' ? 'open' : process.platform === 'win32' ? 'rundll32.exe' : 'xdg-open';
  const args = process.platform === 'win32' ? ['url.dll,FileProtocolHandler', url.href] : [url.href];
  execFile(command, args, { signal, timeout: 2500, windowsHide: true }, () => {});
}

export async function signIn(client: Client, browser: boolean, signal: AbortSignal): Promise<Result> {
  const request = (action: string) => client.call(action, {}, AbortSignal.any([signal, AbortSignal.timeout(12_000)])).then(readAccountStatus);
  let state = await request('account.login');
  const pending = state.authorization;
  if (pending) {
    const url = accountPage(pending.url, state.website, '/activate');
    const direct = accountPage(pending.browserUrl, state.website, '/activate');
    const methods = accountMethods(pending.methods, key => say('zh-CN', key), pending.passwordLogin);
    if (methods) process.stderr.write(methods + '\n');
    for (const { label, url } of accountPolicyLinks(state.website, 'zh-CN')) {
      process.stderr.write(safeTerminal(say('zh-CN', label) + '  ' + url + '\n'));
    }
    process.stderr.write(safeTerminal('请打开 ' + url.href + '，确认协议并核对授权码 ' + pending.code
      + '\n正在等待网页确认。也可从另一台设备打开该地址。\n'));
    if (browser && process.stderr.isTTY) openBrowser(direct, signal);
    while (state.state === 'authorizing' && (state.authorization?.code ?? pending.code) === pending.code) {
      await delay(1000, undefined, { signal });
      state = await request('account.status');
    }
  }
  if (state.profile) return { data: state, text: '墨伴账号  ' + accountLabel(state)
    + '\n' + say('zh-CN', 'accountSecurity') + '  ' + accountSecurityUrl(state.website, 'zh-CN') };
  const notice = {
    policy: say('zh-CN', 'accountPolicyRequired'),
    denied: '已拒绝授权。', expired: '授权已过期，请重新运行 mokrew login。',
    cancelled: '登录已取消。', unavailable: '目前无法连接墨伴官网，请稍后重试。',
    credentials: '无法保存登录凭据，请检查数据目录权限后重试。', revocation: '请在官网撤销旧设备授权后重试。',
  }[state.issue ?? 'cancelled'];
  return { data: { state: 'signed-out', issue: state.issue ?? 'cancelled' }, notice, exit: 1 };
}

export async function signOut(client: Client, signal: AbortSignal): Promise<Result> {
  const state = await client.call('account.logout', {}, AbortSignal.any([signal, AbortSignal.timeout(12_000)])).then(readAccountStatus);
  return { data: state, text: '墨伴账号已退出',
    ...((state.issue === 'revocation') && { notice: '本机已退出。可在官网的「登录与安全」撤销这台设备的授权。' }) };
}
