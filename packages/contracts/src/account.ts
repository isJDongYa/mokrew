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
import { choice, list } from './response-checks.js';

export const isAccountMethods = list(choice('email', 'phone', 'github', 'google'));
export type AccountMethod = 'email' | 'phone' | 'github' | 'google';

export const canonicalAccountOrigin = 'https://mokrew.com';

export interface AccountProfile {
  id: string;
  name: string;
  avatar?: string;
}

export interface AccountAvatar {
  mime: 'image/png' | 'image/jpeg' | 'image/webp';
  data: string;
}

export interface SavedAccount {
  origin: string;
  credential: string;
  profile: AccountProfile;
  avatar?: AccountAvatar;
}

export interface AccountAuthorization {
  methods: AccountMethod[];
  passwordLogin?: boolean;
  code: string;
  url: string;
  browserUrl: string;
  expiresAt: number;
}

export type AccountIssue = 'unavailable' | 'denied' | 'expired' | 'cancelled' | 'credentials' | 'revocation' | 'policy';

export interface AccountStatus {
  state: 'signed-out' | 'authorizing' | 'signed-in' | 'offline';
  website: string;
  profile?: AccountProfile;
  authorization?: AccountAuthorization;
  issue?: AccountIssue;
}

export type DeviceRoute = 'devices' | 'poll' | 'reply' | 'send';
export interface AccountEvents {
  deviceRequest(route: DeviceRoute, fields: Record<string, unknown>, signal: AbortSignal): Promise<Record<string, unknown>>;
  recover(): void;
  snapshot(): AccountStatus;
  subscribe(listener: () => void): () => void;
}

export function accountSiteOrigin(value: string): string {
  const url = new URL(value);
  const local = url.protocol === 'http:' && ['127.0.0.1', '[::1]', 'localhost'].includes(url.hostname);
  if ((!local && url.protocol !== 'https:') || url.username || url.password || url.pathname !== '/' || url.search || url.hash) {
    throw new Error('Mokrew 账号地址必须是 HTTPS 源地址');
  }
  return url.origin;
}

export function accountPage(value: string, origin: string, path: '/activate' | '/account'): URL {
  const url = new URL(value);
  if (url.origin !== accountSiteOrigin(origin) || url.username || url.password || url.pathname !== path || url.hash) {
    throw new Error('Mokrew 账号页面地址无效');
  }
  return url;
}
