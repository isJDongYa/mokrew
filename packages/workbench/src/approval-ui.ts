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
import { itemAt } from '@mokrew/contracts/field-values';
import { approvalTargetLabel, commandDiagnosticText, type Session } from '@mokrew/contracts/schema';
import { approvalDecision, approvalLabels, approvalOptions, pendingApproval } from './session-ui.js';
import { approvalCapability, describeTool, isTerminalRun } from './tool-ui.js';
import type { Label, Snapshot } from './workbench-ui.js';

type Translate = (key: Label, values?: Record<string, string | number>) => string;
type Pending = NonNullable<ReturnType<typeof pendingApproval>>;
type ReviewLine = { kind: 'target' | 'command' | 'environment' | 'reason' | 'coverage'; text: string };

export function approvalForSession(state: Snapshot | undefined, session?: Session) {
  if (!session || session.replacement) return;
  const connection = state?.externalTerminal?.pending;
  if (connection?.source === 'agent' && connection.sessionId === session.id) {
    return { id: connection.id, session, connection };
  }
  const pending = pendingApproval(session);
  if (pending) return { id: pending.request.id, session, pending };
  return undefined;
}

function approvalRange(pending: Pending, state: Snapshot, stop: boolean, tr: Translate) {
  const { request } = pending;
  if (request.once) return;
  const { targets, scopes, workspace } = approvalOptions(pending, state.workspaces);
  const capability = approvalCapability(request.targets[0]);
  const labels = {
    file: tr(request.targets.length === 1 ? 'approvalOnlyFile' : 'approvalFiles'),
    directory: tr(targets.length === 1 ? 'approvalDirectoryOnly' : 'approvalTargetDirectory'),
    operation: tr(stop ? 'approvalThisTurn' : capability?.[0] ?? 'approvalTargetOperation'),
    session: tr('approvalScopeSession'),
    workspace: tr('approvalWorkspaceName', { name: workspace?.name ?? '' }),
  };
  return {
    targets, scopes, labels, target: itemAt(targets, 0), scope: itemAt(scopes, 0),
    get summary() { return labels[this.target] + ' · ' + labels[this.scope] },
    get wider() { return this.target === 'directory' || this.scope === 'workspace' },
    get hint() {
      const who = this.scope === 'workspace' && workspace ? tr('approvalAllChats', { name: workspace.name }) : labels.session;
      const key = stop ? 'approvalStopHint' : capability ? 'approvalCapabilityHint'
        : this.target === 'directory' ? 'approvalDirectoryHint' : 'approvalRuleHint';
      return tr(key, { who });
    },
    get directories() {
      return this.target === 'directory' ? (request.directoryTargets ?? request.targets).map(entry => approvalTargetLabel(entry)) : [];
    },
  };
}

export type ApprovalReview = ReturnType<typeof createApprovalReview>;
export type ApprovalRange = NonNullable<ApprovalReview['range']>;

// One review belongs to one request. The three front ends keep their own layout
// and selection state, but display and submit the same runtime targets.
export function createApprovalReview(state: Snapshot, source: NonNullable<ReturnType<typeof approvalForSession>>, tr: Translate) {
  const { session, id, connection, pending } = source;
  const lines: ReviewLine[] = [];
  if (connection) {
    const workspace = state.workspaces.find(item => item.id === session.workspaceId);
    lines.push({ kind: 'target', text: [state.externalTerminal.host, session.name, workspace?.path].filter(Boolean).join(' · ') },
      { kind: 'coverage', text: tr('approvalTerminalScope') });
    return {
      id, lines, kind: 'connection' as const, title: tr('approvalConnect', { name: connection.application.name }),
      deny: tr('cancel'), allow: tr('approvalConnectTerminal'), note: tr('approvalDisconnectHint'),
      resolve: (allow: boolean) => ({ action: 'terminal.external.resolve', args: { id, allow } }),
    };
  }

  const { call, request } = pending;
  const { input } = call;
  const description = describeTool(state, session, call, tr);
  const first = request.targets[0];
  const stop = call.name === 'session_stop' || call.name === 'subtask_stop';
  const command = isTerminalRun(call.name) && typeof input.command === 'string' ? input.command : undefined;
  let title = tr('approvalAsk', { action: description.title });
  if (stop) title = tr('approvalStop', { name: description.target || first?.label || description.title });
  else if (command) title = tr('approvalCommand');
  else if (call.name === 'file_write' && first?.kind === 'file' && request.targets.length === 1) {
    const name = first.value.split(/[\\/]/u).at(-1) || first.value;
    title = tr(input.mode === 'create' ? 'approvalCreate' : 'approvalWrite', { name });
  }

  for (const [index, target] of request.targets.entries()) {
    const fallback = target.kind === 'operation' ? (index === 0 ? description.target : '') : target.value;
    if (command && target.kind === 'operation' && index === 0) {
      // The runtime label includes the resolved terminal context before the command.
      const label = target.label ?? '';
      const context = label.endsWith('\n' + command) ? label.slice(0, -command.length - 1) : label;
      lines.push({ kind: 'command', text: command });
      if (context && context !== command) lines.push({ kind: 'environment', text: context });
      if (target.diagnostic) lines.push({ kind: 'reason', text: commandDiagnosticText(target.diagnostic) });
    } else {
      const text = approvalTargetLabel(target, fallback);
      if (text) lines.push({ kind: 'target', text });
    }
  }
  const capability = approvalCapability(first);
  if (stop || capability) lines.push({ kind: 'coverage', text: tr(capability?.[1] ?? 'approvalStopInfo') });
  const range = approvalRange(pending, state, stop, tr);
  return {
    id, lines, title, range, kind: stop ? 'stop' as const : request.once ? 'once' as const : 'tool' as const,
    deny: tr(stop ? 'approvalKeepRunning' : 'approvalReject'),
    allow: tr(stop ? 'confirmStopAction' : approvalLabels(pending).allow),
    note: request.once ? tr('approvalNoRule') : undefined,
    resolve: (allow: boolean) => ({ action: 'approval.resolve',
      args: approvalDecision(pending, allow ? 'allow' : 'deny', range?.target ?? 'operation', range?.scope ?? 'session') }),
  };
}
