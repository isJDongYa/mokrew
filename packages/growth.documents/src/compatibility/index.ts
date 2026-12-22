import { isDeepStrictEqual } from 'node:util';
import { compatibilityProtocol, type CompatibilityReport, type CopyConfirmation,
  type ReviewOrigin, type ReviewRequest } from '@mokrew/contracts/document-engine';

type Scope = Readonly<{ binding: string }>;
type Output = Readonly<{ scope: Scope; destination: string }>;
type Confirmation = Readonly<{ revision: unknown; planId: unknown; approved: unknown }>;
type Plan = Readonly<{ destination: string; origin: ReviewOrigin; changes: readonly string[] }>;

function unsupported(): never {
  throw Object.assign(new Error('当前提供者未返回匹配的文档兼容检查结果'), { code: 'DOCUMENT_REVIEW_UNAVAILABLE' });
}

function stale(): never {
  throw Object.assign(new Error('请重新预览并确认兼容副本'), { code: 'DOCUMENT_STALE_REVIEW' });
}

// Only the session holds the opaque scope. The provider independently owns
// its compiler and validates the AST and device dependencies at compile time.
export function start() {
  const issued = new WeakMap<Scope, Map<string, Plan>>();

  function inspect(origin: ReviewOrigin, request: ReviewRequest, value: unknown, output?: Output): CompatibilityReport {
    const report = value as CompatibilityReport | undefined;
    const targets = request.targets ?? [];
    if (!report || report.protocol !== compatibilityProtocol || !isDeepStrictEqual(report.origin, origin)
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
    if (report.copy === undefined) return report;

    const result: CompatibilityReport['results'][number] = report.results[0]!;
    if (!output?.destination || !report.copy || origin.source !== 'active' || output.scope.binding !== origin.binding
      || request.stage !== 'copy' || targets.length !== 1 || targets[0]?.purpose !== 'compatible-copy'
      || result.local !== 'allowed' || !result.checked.length || result.unchecked.length
      || result.issues.some(item => !item || item.effect === 'blocked' || item.effect === 'unknown')) unsupported();
    const { planId, changes } = report.copy;
    if (typeof planId !== 'string' || !planId.trim() || !Array.isArray(changes)
      || changes.length > 4096 || new Set(changes).size !== changes.length
      || Array.from(changes).some(change => typeof change !== 'string' || !change.trim())) unsupported();

    const plans = issued.get(output.scope) ?? new Map<string, Plan>();
    if (plans.has(planId)) stale();
    if (plans.size >= 16) plans.delete(plans.keys().next().value!);
    plans.set(planId, { destination: output.destination, origin: { ...origin }, changes: [...changes] });
    issued.set(output.scope, plans);
    return report;
  }

  function confirm(scope: Scope, destination: string, revision: number, version: string,
      { revision: expected, planId, approved }: Confirmation): CopyConfirmation {
    const plans = issued.get(scope);
    if (typeof planId !== 'string' || !plans) stale();
    const plan = plans.get(planId);
    if (!plan || expected !== revision || plan.origin.revision !== revision || plan.origin.version !== version
      || plan.destination !== destination || !Array.isArray(approved) || approved.length !== plan.changes.length
      || !plan.changes.every((change, i) => change === approved[i])) stale();
    plans.delete(planId);
    return { planId, destination, origin: plan.origin, approved: plan.changes };
  }

  return { inspect, confirm };
}

export type DocumentReviews = ReturnType<typeof start>;
