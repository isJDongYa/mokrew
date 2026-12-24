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
import { choice, flag, finite, list, optional, shape, text, isObject } from '@mokrew/contracts/response-checks';
import { createPublicKey, verify } from 'node:crypto';

export interface LicenseInfo {
  version: string;
  licenseVersion: string;
  termsId: string;
  repository: string;
  source: string;
  contact: string;
  status: 'effective' | 'review';
  issuers: Record<string,string>;
}
export interface Order {
  order: string;
  holder: string;
  group: string;
  deployment: string;
  version: string;
  termsId: string;
  from: string;
  until: string;
  internal?: {
    seats: number;
    free: number;
    receiptsUsdCents: number;
    reviewMonth: string;
    transition?: { firstCrossing:string; existingSeats:number };
  };
  special?: {
    rights: ('service'|'distribution'|'embedding'|'resale'|'white-label')[];
    scope: string;
    operators: number;
    zeroFee: boolean;
  };
}
const orderData = shape<Order>({
  order: text, holder: text, group: text, deployment: text, version: text, termsId: text, from: text, until: text,
  internal: optional(shape({
    seats: finite, free: finite, receiptsUsdCents: finite, reviewMonth: text,
    transition: optional(shape({ firstCrossing: text, existingSeats: finite })),
  })),
  special: optional(shape({
    rights: list(choice('service', 'distribution', 'embedding', 'resale', 'white-label')),
    scope: text, operators: finite, zeroFee: flag,
  })),
});

export const domain = 'mokrew.order/1\n';
const integer = (v: number) => Number.isSafeInteger(v) && v >= 0;
const clean = (s: unknown) => typeof s === 'string' && s.trim().length > 0 && s.length <= 512 && !/[\p{Cc}\p{Cf}]/u.test(s);
function date(value: string) {
  if (typeof value !== 'string' || !/^\d{4}-\d{2}-\d{2}$/u.test(value) || !Number.isFinite(Date.parse(value))
    || new Date(value).toISOString().slice(0,10) !== value) throw new Error('授权日期应为 YYYY-MM-DD');
  return Date.parse(value + 'T00:00:00+08:00');
}
export function validateOrder(order: Order, release: LicenseInfo) {
  if (release.status !== 'effective' || !order || typeof order !== 'object' ||
    ![order.order, order.holder, order.group, order.deployment].every(clean)
    || !/^[a-zA-Z0-9][a-zA-Z0-9_.-]{0,95}$/u.test(order.order)
    || order.version !== release.version || order.termsId !== release.termsId
    || date(order.from) > date(order.until) || !(order.internal || order.special)) throw new Error('订单身份、版本、期限或授权范围无效');
  const a = order.internal;
  if (a !== undefined) {
    if (!a || !integer(a.seats) || a.seats < 1 || !integer(a.free) || a.free > Math.min(20,a.seats)
      || !integer(a.receiptsUsdCents) || typeof a.reviewMonth !== 'string' || !/^\d{4}-(0[1-9]|1[0-2])$/u.test(a.reviewMonth)
      || a.reviewMonth > order.from.slice(0,7)) throw new Error('内部席位或月度核定信息无效');
    const transition = a.transition;
    if (transition !== undefined) {
      if (!transition || a.receiptsUsdCents <= 50_000_000 || !integer(transition.existingSeats)
        || a.free > transition.existingSeats || transition.firstCrossing !== a.reviewMonth + '-01'
        || date(transition.firstCrossing) > date(order.from)
        || date(order.until) >= date(transition.firstCrossing) + 30 * 86400000) throw new Error('首次越线过渡最多 30 日，仅限原席位');
    } else if (a.receiptsUsdCents > 50_000_000 && a.free !== 0) throw new Error('超过总流水门槛不得使用免费额度');
  }
  const b = order.special;
  if (b !== undefined && (!b || !Array.isArray(b.rights) || !b.rights.length || new Set(b.rights).size !== b.rights.length ||
    !b.rights.every(r => ['service','distribution','embedding','resale','white-label'].includes(r)) ||
    !clean(b.scope) || !integer(b.operators) || typeof b.zeroFee !== 'boolean')) throw new Error('专项授权范围或操作人数无效');
}
export function verifyOrder(input: unknown, release: LicenseInfo, now = Date.now()) {
  const doc = input;
  if (!isObject(doc) || typeof doc.keyId !== 'string' || !Object.hasOwn(release.issuers,doc.keyId) ||
    typeof doc.payload !== 'string' || doc.payload.length > 32768 || typeof doc.signature !== 'string'
    || !/^[\w-]+$/u.test(doc.payload) || !/^[\w-]{86}$/u.test(doc.signature)) throw new Error('签发人或授权凭证无效');
  const issuer = release.issuers[doc.keyId];
  if (!issuer) throw new Error('签发人或授权凭证无效');
  const key = createPublicKey(issuer);
  const signature = Buffer.from(doc.signature,'base64url');
  if (key.asymmetricKeyType !== 'ed25519' || signature.toString('base64url') !== doc.signature
    || !verify(null,Buffer.from(domain + doc.payload),key,signature)) throw new Error('授权签名验证失败');
  const order: unknown = JSON.parse(Buffer.from(doc.payload,'base64url').toString('utf8'));
  if (!orderData(order)) throw new Error('订单身份、版本、期限或授权范围无效');
  validateOrder(order,release);
  if (now < date(order.from) || now >= date(order.until)+86400000) throw new Error('凭证未生效或已过期');
  return order;
}
