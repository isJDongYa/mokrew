import { createHash, randomUUID } from 'node:crypto';
import { compatibilityProtocol, reviewStages } from '@mokrew/contracts/document-engine';
import type { CompatibilityReport, CopyConfirmation, DocumentReadAccess, DocumentFields, DocumentTarget, Format,
  ReviewFindings, ReviewOrigin, ReviewRequest, ReviewStage, TargetDecision } from '@mokrew/contracts/document-engine';
import type { NativeSession } from './native.js';

export type ReviewContext = Readonly<{
  stage: ReviewStage; target?: Readonly<DocumentTarget>; object?: string; viewId?: string;
  origin: ReviewOrigin; access?: DocumentReadAccess;
  decisions: readonly TargetDecision[]; signal?: AbortSignal;
}>;
export type ReviewResult = ReviewFindings & {
    decisions?: readonly TargetDecision[];
    copy?: {
      changes: readonly string[];
      // Recheck private dependencies (e.g. measurements and calculation epochs).
      valid(): boolean;
      compile(signal?: AbortSignal): Uint8Array | Promise<Uint8Array>;
    };
  };
export type CompatibilityAdapter = {
  readonly version: string;
  readonly targets?: readonly Readonly<DocumentTarget>[];
  // Providers only receive their own bound session. They resolve scope,
  // effective settings, permissions and dependencies through that session's AST.
  review(native: NativeSession, request: ReviewContext): ReviewResult | Promise<ReviewResult>;
  checkSave?(native: NativeSession): void;
};
function fail(message: string, code='DOCUMENT_INVALID_REVIEW'): never {
  const error=code==='DOCUMENT_INVALID_REVIEW' ? new TypeError(message) : new Error(message);
  throw Object.assign(error, {code});
}
function field(value: unknown, name: string): string {
  if (typeof value !== 'string' || !value.trim() || value.length > 512) fail('文档目标参数无效 ' + name);
  return value.trim();
}
function fields(input: unknown): DocumentFields {
  if (!input || typeof input !== 'object' || Array.isArray(input)) fail('缺少文档目标');
  return input as DocumentFields;
}
export function documentTarget(input: unknown): Readonly<DocumentTarget> {
  const data = fields(input);
  const purpose = data.purpose;
  if (purpose !== 'print' && purpose !== 'display' && purpose !== 'compatible-copy') fail('文档目标用途无效');
  return Object.freeze({product:field(data.product,'product'),version:field(data.version,'version'),
    platform:field(data.platform,'platform'),language:field(data.language,'language'),fonts:field(data.fonts,'fonts'),purpose});
}

export function reviewRequest(input: unknown): ReviewRequest {
  const data = fields(input);
  const stage = data.stage as ReviewStage;
  if (!reviewStages.includes(stage) || Object.keys(data).some(k=>!['stage','object','viewId','targets'].includes(k)))
    fail('文档检查阶段或范围无效');
  const supplied = data.targets === undefined ? [] : data.targets;
  if (!Array.isArray(supplied) || supplied.length > (stage==='save' ? 8 : 1) || stage==='copy' && supplied.length!==1)
    fail('文档检查目标数量无效');
  const targets = Array.from(supplied, documentTarget);
  if (new Set(targets.map(t=>JSON.stringify(t))).size!==targets.length) fail('文档目标重复');
  for (const target of targets) {
    const purpose = stage==='copy' ? 'compatible-copy' : stage==='print' ? 'print' : 'display';
    if (target.purpose !== purpose) fail('文档目标用途与操作不符');
  }
  return Object.freeze({stage, targets:Object.freeze(targets),
    ...(data.object!==undefined && {object:field(data.object,'object')}),
    ...(data.viewId!==undefined && {viewId:field(data.viewId,'viewId')})});
}

function labels(value: readonly string[]): readonly string[] {
  if (!Array.isArray(value) || value.length>4096) fail('文档检查范围无效');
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
    const agree=(list: TargetDecision[])=>list.every(row=>row.behavior===list[0]!.behavior);
    if (!agree(applicable)) {
      conflicts.push(rule);
      // Conflicting observations can only fall back to an unambiguous
      // standard. Never discard conflicting explicit document settings.
      if (!explicit.length && base.length && agree(base)) choices.push(base[0]!);
      continue;
    }
    choices.push(applicable.find(row=>row.basis==='observed') ?? applicable[0]!);
  }
  return {decisions:Object.freeze(choices), conflicts:conflicts.sort()};
}

type Plan = {origin: ReviewOrigin; version: string; destination: string; copy: NonNullable<ReviewResult['copy']>};
function stale(): never { fail('文档或兼容条件已变化，请重新检查', 'DOCUMENT_STALE_REVIEW') }

// Owned by one native binding, including isolated reads. Plans never travel
// through the bridge and expire even when undo returns to the same content.
export class CompatibilitySession {
  private epoch=0;
  private readonly plans=new Map<string,Plan>();
  invalidate() { this.epoch++; this.plans.clear() }
  async review(format: Format, native: NativeSession, adapter: CompatibilityAdapter | undefined,
      policy: ((target: Readonly<DocumentTarget>)=>readonly TargetDecision[]) | undefined,
      request: DocumentFields, signal?: AbortSignal): Promise<CompatibilityReport> {
    const query = reviewRequest(request.review);
    const access=request.access as DocumentReadAccess | undefined;
    if (access && (query.stage==='copy' || request.destination!==undefined)) fail('局部读取不允许写出副本');
    const owner = fields(request.origin);
    if (typeof owner.revision!=='number' || !Number.isSafeInteger(owner.revision) || owner.revision<0 ||
        owner.source!=='active' && owner.source!=='saved') fail('无效的检查来源');
    const origin: ReviewOrigin = Object.freeze({revision:owner.revision,binding:field(owner.binding,'binding'),
      version:field(owner.version,'version'),source:owner.source});
    const {stage,object,viewId}=query;
    const destination=request.destination;
    if (destination!==undefined && (stage!=='copy' || origin.source!=='active' || typeof destination!=='string' || !destination))
      fail('副本需要活动文档及单独的目标路径');
    const epoch=this.epoch;
    const rulesVersion=adapter ? field(adapter.version,'version') : 'policy-only';
    const results: CompatibilityReport['results'][number][]=[];
    let proposal: Plan['copy'] | undefined;
    for (const target of query.targets?.length ? query.targets : [undefined]) {
      signal?.throwIfAborted();
      const defaults=resolveDecisions(target && policy ? policy(target) : []);
      const context=Object.freeze({stage,target,object,viewId,origin,access,decisions:defaults.decisions,signal});
      const result: ReviewResult=adapter ? await adapter.review(native,context) : {
        local:'unknown',recipient:'unknown',environment:'unverified',checked:[],unchecked:['object-review'],issues:[],
      };
      signal?.throwIfAborted();
      if (epoch!==this.epoch || adapter && adapter.version!==rulesVersion) stale();
      const resolved=result.decisions ? resolveDecisions(result.decisions) : defaults;
      const unchecked=labels(access ? [...new Set([...result.unchecked,'restricted-scope'])] : result.unchecked);
      const checked=labels(result.checked);
      if (!['allowed','blocked','unknown'].includes(result.local) ||
          !['unknown','supported','risk'].includes(result.recipient) || !Array.isArray(result.issues) || result.issues.length>4096)
        fail('无效的文档检查结果');
      const issues=result.issues.map(({code,object,effect})=>{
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
      results.push({target,decisions,checked,unchecked,issues,local,recipient,environment,key});
      if (stage==='copy' && destination && !incomplete && local==='allowed' && result.copy) {
        const changes=labels(result.copy.changes);
        if (new Set(changes).size!==changes.length) fail('副本更改标识重复');
        proposal={...result.copy,changes};
      }
    }
    const targets=adapter?.targets?.map(documentTarget);
    const report: CompatibilityReport={protocol:compatibilityProtocol, origin, stage, object, viewId, rulesVersion, results,
      ...(targets?.length && {targets})};
    if (!proposal || typeof destination!=='string') return report;
    const planId=randomUUID();
    if (this.plans.size>=16) this.plans.delete(this.plans.keys().next().value!);
    this.plans.set(planId,{origin,version:rulesVersion,destination,copy:proposal});
    return {...report,copy:{planId,changes:proposal.changes}};
  }
  async compile(confirmation: CopyConfirmation, adapter: CompatibilityAdapter | undefined, signal?: AbortSignal) {
    signal?.throwIfAborted();
    const {planId, origin, destination, approved}=confirmation;
    const plan=this.plans.get(planId);
    if (!plan || !adapter || !origin || plan.origin.binding!==origin.binding ||
        plan.origin.revision!==origin.revision || plan.origin.version!==origin.version || origin.source!=='active' ||
        plan.destination!==destination || plan.version!==adapter.version || !plan.copy.valid()) stale();
    if (!Array.isArray(approved) || approved.length!==plan.copy.changes.length ||
        !plan.copy.changes.every((change,i)=>change===approved[i])) fail('请逐项确认副本的实际更改');
    this.plans.delete(planId);
    const epoch=this.epoch;
    const output=await plan.copy.compile(signal);
    signal?.throwIfAborted();
    if (epoch!==this.epoch || adapter.version!==plan.version || !plan.copy.valid()) stale();
    if (!(output instanceof Uint8Array) || !output.byteLength) fail('未能生成有效副本');
    return output;
  }
}
