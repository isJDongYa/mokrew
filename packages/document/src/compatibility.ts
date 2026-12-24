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
import { itemAt, isList } from '@mokrew/contracts/field-values';
import { documentTarget, failReview as fail, reviewField as field, reviewObject as fields, reviewRequest } from '@mokrew/contracts/document-review';
import { createHash } from 'node:crypto';
import { compatibilityProtocol, isDocumentReadAccess } from '@mokrew/contracts/document-engine';
import type { CompatibilityReport, DocumentReadAccess, DocumentFields, DocumentTarget, Format,
  ReviewFindings, ReviewOrigin, ReviewStage, TargetDecision } from '@mokrew/contracts/document-engine';
import type { NativeSession } from './native.js';

export type ReviewContext = Readonly<{
  stage: ReviewStage; target?: Readonly<DocumentTarget>; object?: string; viewId?: string;
  origin: ReviewOrigin; access?: DocumentReadAccess;
  decisions: readonly TargetDecision[]; signal?: AbortSignal;
}>;
export type ReviewResult = ReviewFindings & { decisions?: readonly TargetDecision[] };
export type CompatibilityAdapter = {
  readonly version: string;
  readonly targets?: readonly Readonly<DocumentTarget>[];
  // Providers only receive their own bound session. They resolve scope,
  // effective settings, permissions and dependencies through that session's AST.
  review(native: NativeSession, request: ReviewContext): ReviewResult | Promise<ReviewResult>;
  checkSave?(native: NativeSession, operation: 'save' | 'original-copy'): void;
};
function labels(value: readonly string[]): readonly string[] {
  if (!isList(value) || value.length>4096) fail('文档检查范围无效');
  return Object.freeze(Array.from(value,v=>field(v,'scope')));
}

// A provider supplies the applicable rules for this exact object and stage.
// Refuse conflicting choices rather than letting registration order decide.
export function resolveDecisions(source: readonly TargetDecision[]) {
  const groups = new Map<string, TargetDecision[]>();
  for (const row of source) {
    const {basis}=row;
    if (!['document','standard','observed','local'].includes(basis)) fail('无效的目标依据');
    if (basis==='observed' && !row.evidence?.trim()) fail('目标差异需要实测依据');
    const rule=field(row.rule,'rule');
    const decision=Object.freeze({rule, behavior:field(row.behavior,'behavior'), basis,
      ...(row.evidence && {evidence:field(row.evidence,'evidence')})});
    const group=groups.get(rule);
    if (group) group.push(decision);
    else groups.set(rule,[decision]);
  }
  const choices: TargetDecision[]=[];
  const conflicts: string[]=[];
  for (const [rule, group] of groups) {
    const explicit=group.filter(row=>row.basis==='document');
    const base=group.filter(row=>row.basis==='standard');
    const variants=group.filter(row=>row.basis==='observed' || row.basis==='local');
    const applicable=explicit.length ? explicit : variants.length ? variants : base;
    const agree=(list: TargetDecision[])=>list.every(row=>row.behavior===itemAt(list, 0).behavior);
    if (!agree(applicable)) {
      conflicts.push(rule);
      // Conflicting observations can only fall back to an unambiguous
      // standard. Never discard conflicting explicit document settings.
      if (!explicit.length && base.length && agree(base)) choices.push(itemAt(base, 0));
      continue;
    }
    choices.push(applicable.find(row=>row.basis==='observed') ?? itemAt(applicable, 0));
  }
  return {decisions:Object.freeze(choices), conflicts:conflicts.sort()};
}

function stale(): never { fail('文档或兼容条件已变化，请重新检查', 'DOCUMENT_STALE_REVIEW') }

// An in-flight read belongs to exactly one live AST generation.
export class CompatibilitySession {
  private epoch=0;
  invalidate() { this.epoch++ }
  async review(format: Format, native: NativeSession, adapter: CompatibilityAdapter | undefined,
      policy: ((target: Readonly<DocumentTarget>)=>readonly TargetDecision[]) | undefined,
      request: DocumentFields, signal?: AbortSignal): Promise<CompatibilityReport> {
    const query = reviewRequest(request.review);
    const access=request.access;
    if (access !== undefined && !isDocumentReadAccess(access)) fail('无效的文档授权范围', 'DOCUMENT_SCOPE_DENIED');
    if (request.destination!==undefined) fail('文档检查不接受写入路径');
    const owner = fields(request.origin);
    if (typeof owner.revision!=='number' || !Number.isSafeInteger(owner.revision) || owner.revision<0 ||
        owner.source!=='active' && owner.source!=='saved') fail('无效的检查来源');
    const origin: ReviewOrigin = Object.freeze({revision:owner.revision,binding:field(owner.binding,'binding'),
      version:field(owner.version,'version'),source:owner.source});
    const {stage,object,viewId}=query;
    const epoch=this.epoch;
    const rulesVersion=adapter ? field(adapter.version,'version') : 'policy-only';
    const results: CompatibilityReport['results'][number][]=[];
    const targets=adapter?.targets?.map(documentTarget);
    // A save review compares all declared receivers on the same snapshot.
    // Ordinary compilation is independent of the requested diagnostic scope.
    const requested=query.targets?.length ? query.targets : stage==='save' ? targets : undefined;
    if (requested?.length && !query.targets?.length) reviewRequest({stage,targets:requested});
    for (const target of requested?.length ? requested : [undefined]) {
      signal?.throwIfAborted();
      const defaults=resolveDecisions(target && policy ? policy(target) : []);
      const context=Object.freeze({stage,...(target !== undefined && { target }),...(object !== undefined && { object }),...(viewId !== undefined && { viewId }),origin,...(access !== undefined && { access }),decisions:defaults.decisions,...(signal && { signal })});
      const result: ReviewResult=adapter ? await adapter.review(native,context) : {
        local:'unknown',recipient:'unknown',environment:'unverified',checked:[],unchecked:['object-review'],issues:[],
      };
      signal?.throwIfAborted();
      if (epoch!==this.epoch || adapter && adapter.version!==rulesVersion) stale();
      const resolved=result.decisions ? resolveDecisions(result.decisions) : defaults;
      const unchecked=labels(access ? [...new Set([...result.unchecked,'restricted-scope'])] : result.unchecked);
      const checked=labels(result.checked);
      if (!['allowed','blocked','unknown'].includes(result.local) ||
          !['unknown','supported','risk'].includes(result.recipient) || !isList(result.issues) || result.issues.length>4096)
        fail('无效的文档检查结果');
      const issues: ReviewFindings["issues"][number][]=result.issues.map(({code,object,effect})=>{
        if(!['blocked','unknown','change','loss','preserve'].includes(effect)) fail('无效的文档差异类型');
        return {code:field(code,'code'),object:field(object,'object'),effect};
      });
      const conflicts=[...new Set([...defaults.conflicts,...resolved.conflicts])]
        .filter(rule=>!resolved.decisions.some(d=>d.rule===rule && d.basis==='document'));
      for (const rule of conflicts) issues.push({code:'rule-conflict',object:rule,effect:'unknown'});
      const incomplete=!!(unchecked.length || !checked.length || issues.some(i=>i.effect==='unknown'));
      const blocked=issues.some(i=>i.effect==='blocked');
      const local=blocked ? 'blocked' : result.local;
      const recipient=result.recipient==='supported' && (!target || incomplete || local!=='allowed' || resolved.decisions.some(d=>d.basis==='local') || issues.some(i=>i.effect==='loss'))
        ? 'unknown' : result.recipient;
      const environment=field(result.environment,'environment');
      const decisions=resolved.decisions;
      const key=createHash('sha256').update(JSON.stringify([format,origin,stage,object,viewId,target,rulesVersion,access,
        environment,decisions,conflicts])).digest('hex');
      results.push({...(target !== undefined && { target }),decisions,checked,unchecked,issues,local,recipient,environment,key});
    }
    return {protocol:compatibilityProtocol, origin, stage, ...(object !== undefined && { object }), ...(viewId !== undefined && { viewId }), rulesVersion, results,
      ...(targets?.length && {targets})};
  }
}
