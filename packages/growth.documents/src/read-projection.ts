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
  const result=await engine.project(id,{view:'document-scoped-read',protocol:scopedReadProtocol,access,query,nonce},signal) as Fields | undefined;
  signal?.throwIfAborted();
  if (!result || result.protocol!==scopedReadProtocol || result.nonce!==nonce || !('content' in result))
    throw Object.assign(new Error('当前提供者无法按授权范围读取文档'),{code:'DOCUMENT_SCOPE_DENIED'});
  return result.content;
}

// A scoped projection and any late-result check must succeed before the
// private review service can see the report or issue a one-use confirmation.
export async function reviewDocument(engine: DocumentEngine, id: string, origin: ReviewOrigin, review: unknown,
    reviews: DocumentReviews, signal?: AbortSignal, options: {
      access?: DocumentReadAccess;
      output?: Parameters<DocumentReviews['inspect']>[3];
      verify?: () => void;
    } = {}): Promise<CompatibilityReport> {
  signal?.throwIfAborted();
  const request = reviewRequest(review);
  if (options.access && (request.stage === 'copy' || options.output))
    throw Object.assign(new Error('局部读取不允许写出副本'), { code: 'DOCUMENT_SCOPE_DENIED' });
  const result = await projectDocument(engine, id, { view: 'document-compatibility', protocol: compatibilityProtocol,
    origin: Object.freeze({ ...origin }), review: request, destination: options.output?.destination }, signal, options.access);
  signal?.throwIfAborted();
  options.verify?.();
  return reviews.inspect(origin, request, result, options.output);
}
