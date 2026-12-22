import { reviewStages, type ReviewRequest, type ReviewStage } from './document-compatibility.js';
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
  if (!input || typeof input !== 'object' || Array.isArray(input)) failReview('缺少文档目标');
  return input as DocumentFields;
}
export function documentTarget(input: unknown): Readonly<DocumentTarget> {
  const data = reviewObject(input);
  const purpose = data.purpose;
  if (purpose !== 'print' && purpose !== 'display' && purpose !== 'compatible-copy') failReview('文档目标用途无效');
  return Object.freeze({product:reviewField(data.product,'product'),version:reviewField(data.version,'version'),
    platform:reviewField(data.platform,'platform'),language:reviewField(data.language,'language'),fonts:reviewField(data.fonts,'fonts'),purpose});
}

export function reviewRequest(input: unknown): ReviewRequest {
  const data = reviewObject(input);
  const stage = data.stage as ReviewStage;
  if (!reviewStages.includes(stage) || Object.keys(data).some(k=>!['stage','object','viewId','targets'].includes(k)))
    failReview('文档检查阶段或范围无效');
  const supplied = data.targets === undefined ? [] : data.targets;
  if (!Array.isArray(supplied) || supplied.length > (stage==='save' ? 8 : 1) || stage==='copy' && supplied.length!==1)
    failReview('文档检查目标数量无效');
  const targets = Array.from(supplied, documentTarget);
  if (new Set(targets.map(t=>JSON.stringify(t))).size!==targets.length) failReview('文档目标重复');
  for (const target of targets) {
    const purpose = stage==='copy' ? 'compatible-copy' : stage==='print' ? 'print' : 'display';
    if (target.purpose !== purpose) failReview('文档目标用途与操作不符');
  }
  return Object.freeze({stage, targets:Object.freeze(targets),
    ...(data.object!==undefined && {object:reviewField(data.object,'object')}),
    ...(data.viewId!==undefined && {viewId:reviewField(data.viewId,'viewId')})});
}
