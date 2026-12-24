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
import { isList, isObject } from './field-values.js';
import { reviewStages, type ReviewRequest } from './document-compatibility.js';
import type { DocumentFields, DocumentTarget } from './document-engine.js';

export function failReview(message: string, code='DOCUMENT_INVALID_REVIEW'): never {
  const error=code==='DOCUMENT_INVALID_REVIEW' ? new TypeError(message) : new Error(message);
  throw Object.assign(error, {code});
}
export function reviewField(value: unknown, name: string): string {
  if (typeof value !== 'string' || !value.trim() || value.length > 512) failReview('文档目标参数无效 ' + name);
  return value.trim();
}
export function reviewObject(input: unknown): DocumentFields {
  if (!isObject(input)) failReview('缺少文档目标');
  return input;
}
export function documentTarget(input: unknown): Readonly<DocumentTarget> {
  const data = reviewObject(input);
  const purpose = data.purpose;
  if (purpose !== 'print' && purpose !== 'display') failReview('文档目标用途无效');
  return Object.freeze({product:reviewField(data.product,'product'),version:reviewField(data.version,'version'),
    platform:reviewField(data.platform,'platform'),language:reviewField(data.language,'language'),fonts:reviewField(data.fonts,'fonts'),purpose});
}

export function reviewRequest(input: unknown): ReviewRequest {
  const data = reviewObject(input);
  const stage = reviewStages.find(candidate => candidate === data.stage);
  if (!stage || Object.keys(data).some(k=>!['stage','object','viewId','targets'].includes(k)))
    failReview('文档检查阶段或范围无效');
  const supplied = data.targets === undefined ? [] : data.targets;
  if (!isList(supplied) || supplied.length > (stage==='save' ? 8 : 1))
    failReview('文档检查目标数量无效');
  const targets = Array.from(supplied, documentTarget);
  if (new Set(targets.map(t=>JSON.stringify(t))).size!==targets.length) failReview('文档目标重复');
  for (const target of targets) {
    const purpose = stage==='print' ? 'print' : 'display';
    if (target.purpose !== purpose) failReview('文档目标用途与操作不符');
  }
  return Object.freeze({stage, targets:Object.freeze(targets),
    ...(data.object!==undefined && {object:reviewField(data.object,'object')}),
    ...(data.viewId!==undefined && {viewId:reviewField(data.viewId,'viewId')})});
}
