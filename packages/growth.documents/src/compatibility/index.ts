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
import { isDeepStrictEqual } from 'node:util';
import { compatibilityProtocol, type CompatibilityReport,
  type ReviewOrigin, type ReviewRequest } from '@mokrew/contracts/document-engine';
import { isList, isObject, strings } from '@mokrew/contracts/field-values';
import { reviewRequest } from '@mokrew/contracts/document-review';

function unsupported(): never {
  throw Object.assign(new Error('当前提供者未返回匹配的文档兼容检查结果'), { code: 'DOCUMENT_REVIEW_UNAVAILABLE' });
}

function matches(report: unknown, origin: ReviewOrigin, request: ReviewRequest): report is CompatibilityReport {
  if (!isObject(report) || 'copy' in report || report.protocol !== compatibilityProtocol || !isDeepStrictEqual(report.origin, origin)
      || report.stage !== request.stage || report.object !== request.object || report.viewId !== request.viewId
      || typeof report.rulesVersion !== 'string' || !report.rulesVersion.trim() || !isList(report.results)) return false;
  // A save can report all declared receivers while evaluating just the
  // requested subset. Each result must still match its individual target.
  const declared = report.targets === undefined ? [] : reviewRequest({stage:'save',targets:report.targets}).targets ?? [];
  const targets = request.targets?.length ? request.targets : request.stage==='save' ? declared : [];
  if (report.results.length !== Math.max(1, targets.length)) return false;

  for (const [i, result] of report.results.entries()) {
    if (!isObject(result) || !isDeepStrictEqual(result.target, targets[i]) || typeof result.key !== 'string' || !result.key
        || typeof result.local !== 'string' || !['allowed', 'unknown', 'blocked'].includes(result.local)
        || typeof result.recipient !== 'string' || !['supported', 'unknown', 'risk'].includes(result.recipient)
        || typeof result.environment !== 'string' || !strings(result.checked) || !strings(result.unchecked)
        || !isList(result.issues) || !isList(result.decisions)) return false;
    for (const issue of result.issues) {
      if (!isObject(issue) || typeof issue.code !== 'string' || typeof issue.object !== 'string'
          || typeof issue.effect !== 'string' || !['unknown','preserve','loss','blocked','change'].includes(issue.effect)) return false;
    }
    for (const decision of result.decisions) {
      if (!isObject(decision) || typeof decision.rule !== 'string' || typeof decision.behavior !== 'string'
          || typeof decision.basis !== 'string' || !['standard','document','observed','local'].includes(decision.basis)
          || decision.evidence !== undefined && typeof decision.evidence !== 'string') return false;
    }
  }
  return true;
}

export function start() {
  function inspect(origin: ReviewOrigin, request: ReviewRequest, value: unknown): CompatibilityReport {
    if (!matches(value, origin, request)) unsupported();
    return value;
  }
  return { inspect };
}

export type DocumentReviews = ReturnType<typeof start>;
