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
import { omitUndefined } from '@mokrew/contracts/field-values';
import { randomUUID } from 'node:crypto';
import { dirname, isAbsolute, normalize, sep } from 'node:path';
import type { ApprovalRule, ApprovalTarget, Session, State, ToolAuthorization } from '@mokrew/contracts/schema';
import { now } from '@mokrew/contracts/schema';
import type { PreparedTool } from '@mokrew/contracts/tool';

function sameTarget(left: ApprovalTarget, right: ApprovalTarget): boolean {
  return left.kind === right.kind && left.capability === right.capability && left.value === right.value;
}

export function approvalTargets(plan: PreparedTool): ApprovalTarget[] {
  const values = plan.approvalTargets;
  if (!values?.length) throw new Error('工具没有提供可核验的授权目标');
  const unique: ApprovalTarget[] = [];
  for (const target of values) {
    if (!target.value || (target.kind !== 'operation' &&
      (target.capability !== undefined || !isAbsolute(target.value) || normalize(target.value) !== target.value))) {
      throw new Error('工具授权目标无效');
    }
    if (!unique.some(item => sameTarget(item, target))) unique.push(target);
  }
  return unique;
}

export function sameApprovalTargets(left: ApprovalTarget[], right: ApprovalTarget[]): boolean {
  return left.length === right.length && left.every(target => right.some(item => sameTarget(item, target)));
}
function folderTargets(targets: ApprovalTarget[]): ApprovalTarget[] {
  const mapped: ApprovalTarget[] = [];
  for (const source of targets) {
    const target = source.kind === 'file'
      ? { kind: 'directory' as const, value: dirname(source.value) }
      : source;
    if (!mapped.some(item => sameTarget(item, target))) mapped.push(target);
  }
  return mapped;
}

export function newAuthorization(targets: ApprovalTarget[], once?: boolean): ToolAuthorization {
  return omitUndefined({ id: randomUUID(), targets, once, directoryTargets: targets.some(target => target.kind === 'file') ? folderTargets(targets) : undefined });
}
export function approvalSelection(args: Record<string, unknown>): { target: ApprovalTarget['kind']; scope: ApprovalRule['scope'] } {
  const { target, scope } = args;
  if (target !== 'file' && target !== 'directory' && target !== 'operation') throw new Error('授权目标类型无效');
  if (scope !== 'session' && scope !== 'workspace') throw new Error('授权范围无效');
  return { target, scope };
}

function covers(rule: ApprovalTarget, target: ApprovalTarget): boolean {
  if (sameTarget(rule, target)) return true;
  if (rule.kind !== 'directory' || target.kind === 'operation') return false;
  const prefix = rule.value.endsWith(sep) ? rule.value : rule.value + sep;
  return target.value.startsWith(prefix);
}

export function approved(state: Readonly<State>, session: Session, tool: string, targets: ApprovalTarget[]): boolean {
  const applicable = state.approvals?.filter(rule => rule.scope === 'session' ? rule.sessionId === session.id
    : Boolean(rule.workspaceId && rule.workspaceId === session.workspaceId)) ?? [];
  return targets.length > 0 && targets.every(target => applicable.some(rule =>
    (target.capability !== undefined || rule.tool === tool) && covers(rule.target, target)));
}

export function rememberApproval(state: State, session: Session, tool: string, request: ToolAuthorization,
  targetKind: ApprovalTarget['kind'], scope: ApprovalRule['scope']): void {
  if (scope === 'workspace' && !state.workspaces.some(workspace => workspace.id === session.workspaceId)) {
    throw new Error('当前会话未关联可用工作区');
  }
  if ((targetKind === 'file' && !request.targets.some(target => target.kind === 'file')) ||
    (targetKind === 'directory' && !request.targets.some(target => target.kind !== 'operation')) ||
    (targetKind === 'operation' && request.targets.some(target => target.kind !== 'operation'))) {
    throw new Error('选择的授权目标不适用于此操作');
  }
  const rules = state.approvals ??= [];
  const sessionId = scope === 'session' ? session.id : undefined;
  const workspaceId = session.workspaceId;
  const targets = targetKind === 'directory' ? folderTargets(request.targets) : request.targets;
  for (const target of targets) {
    if (rules.some(rule => (target.capability !== undefined || rule.tool === tool) && rule.scope === scope && rule.sessionId === sessionId &&
      (scope === 'session' || rule.workspaceId === workspaceId) && sameTarget(rule.target, target))) continue;
    rules.push(omitUndefined({ id: randomUUID(), tool, scope, workspaceId, sessionId, target, createdAt: now() }));
  }
}
