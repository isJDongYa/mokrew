import { compatibilityProtocol, type CompatibilityReport, type DocumentEngine, type ReviewOrigin } from '@mokrew/contracts/document-engine';
import type { Binding } from './document-session.js';

type Fields = Record<string,unknown>;
const unsupported = () => Object.assign(new Error('当前提供者不支持文档兼容检查'), {code:'DOCUMENT_REVIEW_UNAVAILABLE'});

// Keep the registered provider and request origin authoritative. A legacy
// project() may fall back to a generic preview for an unrecognized view.
export async function reviewDocument(engine: DocumentEngine, id: string, origin: ReviewOrigin, review: unknown,
    signal?: AbortSignal, destination?: string): Promise<CompatibilityReport> {
  signal?.throwIfAborted();
  const result = await engine.project(id, {view:'document-compatibility', protocol:compatibilityProtocol,
    origin, review, destination}, signal) as CompatibilityReport | undefined;
  signal?.throwIfAborted();
  if (!result || result.protocol!==compatibilityProtocol || result.origin?.binding!==origin.binding ||
      result.origin.revision!==origin.revision || result.origin.source!==origin.source || result.origin.version!==origin.version ||
      !Array.isArray(result.results) || !result.results.length || result.stage!==(review as Fields)?.stage ||
      (result.copy && (!destination || origin.source!=='active' || result.stage!=='copy'))) throw unsupported();
  return result;
}

// Both sides hold a one-use token. A v1 serializer that simply ignores
// options.copy must never receive a caller-invented confirmation.
export class DocumentCopies {
  private readonly issued=new WeakMap<Binding, Map<string, {destination:string; origin:ReviewOrigin}>>();
  register(binding: Binding, destination: string, report: CompatibilityReport) {
    if (!report.copy) return;
    const plans=this.issued.get(binding) ?? new Map();
    if (plans.size>=16) plans.delete(plans.keys().next().value!);
    plans.set(report.copy.planId,{destination,origin:{...report.origin}});
    this.issued.set(binding,plans);
  }
  take(binding: Binding, destination: string, revision: number, version: string, args: Fields) {
    const plans=this.issued.get(binding);
    const planId=args.planId;
    const plan=typeof planId==='string' && plans?.get(planId);
    if (!plan || args.revision!==revision || plan.origin.revision!==revision || plan.origin.version!==version ||
        plan.destination!==destination || typeof planId!=='string' || !Array.isArray(args.approved) ||
        !args.approved.every(v=>typeof v==='string'))
      throw Object.assign(new Error('请重新预览并确认兼容副本'),{code:'DOCUMENT_STALE_REVIEW'});
    plans!.delete(planId);
    return {planId, destination, origin:plan.origin, approved:[...args.approved] as string[]};
  }
}
