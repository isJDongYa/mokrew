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
import { isObject } from '@mokrew/contracts/field-values';
import { randomUUID } from 'node:crypto';
import { compatibilityProtocol, scopedReadProtocol, type DocumentReadAccess, type CompatibilityReport, type DocumentEngine, type ReviewOrigin } from '@mokrew/contracts/document-engine';
import { reviewRequest } from '@mokrew/contracts/document-review';
import type { DocumentReviews } from './compatibility/index.js';

type Fields = Record<string,unknown>;

// Do not fall back to a generic preview when an old provider ignores the
// scope. Require the nonce of this exact request before releasing any content.
export async function projectDocument(engine:DocumentEngine,id:string,query:Fields,signal?:AbortSignal,access?:DocumentReadAccess) {
  if (!access) return engine.project(id,query,signal);
  signal?.throwIfAborted();
  const nonce=randomUUID();
  const result=await engine.project(id,{view:'document-scoped-read',protocol:scopedReadProtocol,access,query,nonce},signal);
  signal?.throwIfAborted();
  if (!isObject(result) || result.protocol!==scopedReadProtocol || result.nonce!==nonce || !('content' in result))
    throw Object.assign(new Error('当前提供者无法按授权范围读取文档'),{code:'DOCUMENT_SCOPE_DENIED'});
  return result.content;
}

// A scoped projection and any late-result check must succeed before the
// review service can release a report to the caller.
export async function reviewDocument(engine: DocumentEngine, id: string, origin: ReviewOrigin, review: unknown,
    reviews: DocumentReviews, signal?: AbortSignal, options: {
      access?: DocumentReadAccess;
      verify?: () => void;
    } = {}): Promise<CompatibilityReport> {
  signal?.throwIfAborted();
  const request = reviewRequest(review);
  const result = await projectDocument(engine, id, { view: 'document-compatibility', protocol: compatibilityProtocol,
    origin: Object.freeze({ ...origin }), review: request }, signal, options.access);
  signal?.throwIfAborted();
  options.verify?.();
  return reviews.inspect(origin, request, result);
}
