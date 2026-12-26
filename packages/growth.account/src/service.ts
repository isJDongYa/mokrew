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
import { createHash } from 'node:crypto';
import { accountPage, isAccountMethods } from '@mokrew/contracts/account';
import type { DeviceRoute, AccountAuthorization, AccountAvatar, AccountProfile } from '@mokrew/contracts/account';
import type { NetworkEnvironment } from '@mokrew/contracts/environment';
import { decodeJson, obj } from '@mokrew/contracts/json-values';

const tokenPattern = /^[A-Za-z0-9_-]{43}$/u;
const codePattern = /^[2-9A-HJ-NP-Z]{4}-[2-9A-HJ-NP-Z]{4}$/u;
const accountIdPattern = /^MOKREW_[2-9A-HJ-NP-Z]{4}-[2-9A-HJ-NP-Z]{4}$/u;
const images = ['image/png', 'image/jpeg', 'image/webp'] as const;

export class AccountServiceError extends Error {
  constructor(readonly code: string, readonly interval?: number) {
    super(code);
  }
}

export interface DeviceGrant {
  deviceCode: string;
  interval: number;
  authorization: AccountAuthorization;
}

export interface AccountTokens {
  access: string;
  refresh: string;
  expiresAt: number;
}

async function bytes(response: Response, limit: number): Promise<Buffer> {
  const reader = response.body?.getReader();
  if (!reader) return Buffer.alloc(0);
  const chunks: Uint8Array[] = [];
  let length = 0;
  try {
    for (;;) {
      const { done, value } = await reader.read();
      if (done) return Buffer.concat(chunks, length);
      length += value.byteLength;
      if (length > limit) throw new AccountServiceError('invalid_response');
      chunks.push(value);
    }
  } finally {
    await reader.cancel().catch(() => {});
    reader.releaseLock();
  }
}

function seconds(value: unknown, maximum: number): number {
  if (typeof value !== 'number' || !Number.isSafeInteger(value) || value < 1 || value > maximum) {
    throw new AccountServiceError('invalid_response');
  }
  return value * 1000;
}

function stringMatching(value: unknown, expression: RegExp): string {
  if (typeof value !== 'string' || !expression.test(value)) throw new AccountServiceError('invalid_response');
  return value;
}

export class AccountService {
  constructor(readonly origin: string, private readonly network: NetworkEnvironment) {}

  private request(path: string, signal: AbortSignal, init?: RequestInit) {
    return this.network.request(new URL(path, this.origin), {
      ...init, redirect: 'error', signal: AbortSignal.any([signal, AbortSignal.timeout(path==='/api/devices/send'?32000:8000)]),
    });
  }

  private async json(path: string, signal: AbortSignal, init?: RequestInit) {
    const response = await this.request(path, signal, init);
    const raw = await bytes(response, 16 * 1024);
    let body: Record<string, unknown>;
    try { body = decodeJson(raw.toString('utf8'), obj) }
    catch { throw new AccountServiceError('invalid_response') }
    if (!response.ok) {
      const interval = body.interval === undefined ? undefined : seconds(body.interval, 120);
      throw new AccountServiceError(typeof body.error === 'string' ? body.error : 'unavailable', interval);
    }
    return body;
  }

  async devices(route: DeviceRoute, fields: Record<string, unknown>, access: string, signal: AbortSignal) {
    const path = { devices: '/api/devices', poll: '/api/devices/poll', reply: '/api/devices/reply', send: '/api/devices/send' }[route];
    const response = await this.request(path, signal, {method:'POST', body: JSON.stringify(fields),
      headers: { authorization:'Bearer ' + access, 'content-type':'application/json' }});
    const raw = await bytes(response, route === 'send' ? 17 * 1024 * 1024 : route === 'poll' ? 512 * 1024 : 192 * 1024);
    const result = decodeJson(raw.toString('utf8'), obj);
    if (!response.ok) throw new AccountServiceError(typeof result.error === 'string' ? result.error : 'unavailable');
    return result;
  }

  private post(path: string, fields: Record<string, string>, signal: AbortSignal) {
    return this.json(path, signal, { method: 'POST', body: new URLSearchParams({ client_id: 'mokrew', ...fields }) });
  }

  async begin(signal: AbortSignal): Promise<DeviceGrant> {
    const began = Date.now();
    const systems: Partial<Record<NodeJS.Platform, string>> = { darwin: 'macOS', win32: 'Windows', linux: 'Linux' };
    const system = systems[process.platform];
    const reply = await this.post('/api/oauth/device/code', { device_name: system ? 'Mokrew · ' + system : 'Mokrew' }, signal);
    const methods = reply.sign_in_methods;
    if (!isAccountMethods(methods) || methods.length !== new Set(methods).size) throw new AccountServiceError('invalid_response');
    const code = stringMatching(reply.user_code, codePattern);
    const url = accountPage(String(reply.verification_uri), this.origin, '/activate');
    if (url.search) throw new AccountServiceError('invalid_response');
    const browser = reply.verification_uri_complete ? accountPage(String(reply.verification_uri_complete), this.origin, '/activate') : url;
    if (browser !== url && (browser.searchParams.size !== 1 || browser.searchParams.get('user_code') !== code)) {
      throw new AccountServiceError('invalid_response');
    }
    return {
      deviceCode: stringMatching(reply.device_code, tokenPattern),
      interval: reply.interval === undefined ? 5000 : seconds(reply.interval, 120),
      authorization: {
        // Older clients validate each entry in sign_in_methods. Passwords stay on the website.
        methods, ...(reply.password_login === true && { passwordLogin: true }),
        code, url: url.href, browserUrl: browser.href, expiresAt: began + seconds(reply.expires_in, 1800),
      },
    };
  }

  private async tokens(fields: Record<string, string>, signal: AbortSignal): Promise<AccountTokens> {
    const began = Date.now();
    const reply = await this.post('/api/oauth/token', fields, signal);
    if (reply.policy_confirmed !== true) throw new AccountServiceError('policy_required');
    if (reply.token_type !== 'Bearer') throw new AccountServiceError('invalid_response');
    return {
      access: stringMatching(reply.access_token, tokenPattern), refresh: stringMatching(reply.refresh_token, tokenPattern),
      expiresAt: began + seconds(reply.expires_in, 3600),
    };
  }

  poll(deviceCode: string, signal: AbortSignal) {
    return this.tokens({ grant_type: 'urn:ietf:params:oauth:grant-type:device_code', device_code: deviceCode }, signal);
  }

  refresh(secret: string, signal: AbortSignal) {
    return this.tokens({ grant_type: 'refresh_token', refresh_token: secret }, signal);
  }

  async cancel(deviceCode: string, signal: AbortSignal): Promise<void> {
    await this.post('/api/oauth/device/cancel', { device_code: deviceCode }, signal);
  }

  async revoke(token: string, signal: AbortSignal): Promise<void> {
    await this.post('/api/oauth/revoke', { token }, signal);
  }

  async profile(access: string, signal: AbortSignal, prior?: { profile: AccountProfile; avatar?: AccountAvatar }) {
    const headers = { authorization: 'Bearer ' + access };
    const reply = await this.json('/api/account/me', signal, { headers });
    const id = stringMatching(reply.id, accountIdPattern);
    const name = typeof reply.name === 'string' ? reply.name.trim() : '';
    if (!name || Array.from(name).length > 40 || /[\p{Cc}\u202A-\u202E\u2066-\u2069]/u.test(name)) {
      throw new AccountServiceError('invalid_response');
    }
    let avatar: AccountAvatar | undefined;
    if (reply.hasAvatar === true) {
      avatar = await this.readAvatar(headers, signal).catch((error: unknown) => {
        signal.throwIfAborted();
        if (error instanceof AccountServiceError && error.code === 'invalid_token') throw error;
        return prior?.profile.id === id ? prior.avatar : undefined;
      });
    }
    const profile: AccountProfile = { id, name, ...optionalField('avatar', avatar && createHash('sha256').update(avatar.mime).update(avatar.data).digest('hex')) };
    return { profile, ...(avatar !== undefined && { avatar }) };
  }

  private async readAvatar(headers: Record<string, string>, signal: AbortSignal): Promise<AccountAvatar | undefined> {
    const response = await this.request('/api/account/avatar', signal, { headers });
    const mime = images.find(type => type === response.headers.get('content-type')?.split(';')[0]);
    if (!response.ok || !mime) {
      await response.body?.cancel().catch(() => {});
      if (response.status === 401) throw new AccountServiceError('invalid_token');
      if (response.status === 404) return;
      throw new AccountServiceError('unavailable');
    }
    const data = await bytes(response, 512 * 1024);
    if (data.length) return { mime, data: data.toString('base64') };
    return undefined;
  }
}
