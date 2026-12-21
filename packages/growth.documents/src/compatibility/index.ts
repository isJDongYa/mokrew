import { isDeepStrictEqual } from 'node:util';
import { compatibilityProtocol, type CompatibilityReport,
  type ReviewOrigin, type ReviewRequest } from '@mokrew/contracts/document-engine';

import { reviewRequest } from '@mokrew/contracts/document-review';

function unsupported(): never {
  throw Object.assign(new Error('当前提供者未返回匹配的文档兼容检查结果'), { code: 'DOCUMENT_REVIEW_UNAVAILABLE' });
}

export function start() {
  function inspect(origin: ReviewOrigin, request: ReviewRequest, value: unknown): CompatibilityReport {
    const report = value as CompatibilityReport | undefined;
    const targets = request.targets?.length ? request.targets : request.stage==='save' && report?.targets
      ? reviewRequest({stage:'save',targets:report.targets}).targets! : [];
    if (!report || typeof report!=='object' || 'copy' in report || report.protocol !== compatibilityProtocol || !isDeepStrictEqual(report.origin, origin)
      || report.stage !== request.stage || report.object !== request.object || report.viewId !== request.viewId
      || typeof report.rulesVersion !== 'string' || !report.rulesVersion.trim()
      || !Array.isArray(report.results) || report.results.length !== Math.max(1, targets.length)) unsupported();

    for (const [i, result] of report.results.entries()) {
      if (!result || !isDeepStrictEqual(result.target, targets[i]) || typeof result.key !== 'string' || !result.key
        || !['allowed', 'unknown', 'blocked'].includes(result.local)
        || !['supported', 'unknown', 'risk'].includes(result.recipient)
        || !Array.isArray(result.checked) || !Array.isArray(result.unchecked)
        || !Array.isArray(result.issues) || !Array.isArray(result.decisions)) unsupported();
    }
    return report;
  }
  return { inspect };
}

export type DocumentReviews = ReturnType<typeof start>;
