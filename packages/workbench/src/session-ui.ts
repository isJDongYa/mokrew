import { checkingGoal, providerModels, selectedModel, selectedProviderId, sessionPermissionMode } from '@mokrew/contracts/schema';
import type { ApprovalTarget, GoalCheck, ModelSelection, PermissionMode, Receipt, Session, Turn, Workspace } from '@mokrew/contracts/schema';
import { receiptLookupMs, sendConfirmationMs } from '@mokrew/contracts/diagnostics';
import type { DiagnosticSnapshot, LiveDiagnostic } from '@mokrew/contracts/diagnostics';
import type { ConversationReference } from '@mokrew/contracts/references';
import type { SessionHome } from './workbench.js';
import type { Label, Snapshot } from './workbench-ui.js';

export type SendMode = 'send' | 'replace' | 'steer';
export interface Submission {
  requestId: string;
  submissionId?: string;
  mode: SendMode;
  workspace?: string;
  template?: string;
  language?: string;
  turnId?: string;
  directive?: 'goal';
  permissionMode?: PermissionMode;
}
export interface DraftInput {
  text: string;
  references: ConversationReference[];
  directive?: 'goal';
  replace?: { turnId: string; requestId: string };
  submission?: Submission;
  pendingRequestId?: string;
  template?: string;
  permissionMode?: PermissionMode;
}

export const composerPermissions = [
  ['read-only', 'permissionReadOnly'], ['approval', 'permissionApproval'], ['full', 'permissionFull'],
] as const satisfies readonly [PermissionMode, Label][];

export const composerActionLabels = {
  send: 'send', queue: 'queueMessage', replace: 'sendReplacement', stop: 'stop', retry: 'retrySend',
  sending: 'sending', stopping: 'stopping',
} as const satisfies Record<string, Label>;

export function activeTurn(session?: Session): Turn | undefined {
  return session?.turns.find(turn => turn.id === session.activeTurnId);
}
export function goalStateLabel(session: Session): Label {
  switch (session.goal?.status) {
    case 'complete': return 'goalComplete';
    case 'paused': return 'goalPaused';
    case 'blocked': return 'goalBlocked';
    default: return checkingGoal(session) ? 'goalChecking' : 'goalRunning';
  }
}
export function goalCheckLabel(check: GoalCheck): Label {
  if (check.status === 'running') return 'goalChecking';
  if (check.status === 'failed') return 'goalCheckFailed';
  if (check.status === 'stopped') return 'goalCheckStopped';
  if (check.result?.outcome === 'complete') return 'goalComplete';
  return check.result?.outcome === 'blocked' ? 'goalBlocked' : 'goalGap';
}

export function composerPermission(value: DraftInput, session?: Session): PermissionMode {
  return session ? sessionPermissionMode(session) : sessionPermissionMode({ permissionMode: value.permissionMode });
}

export function composerModels(state?: Pick<Snapshot, 'providers' | 'activeProviderId' | 'defaultModel'>, session?: Session) {
  const provider = state?.providers.find(item => item.id === selectedProviderId(state));
  const selection = state && provider ? selectedModel(state, session?.model) : undefined;
  return { provider, selection, choices: provider ? providerModels(provider) : [] };
}

export function composerContext(session?: Session, model?: ModelSelection) {
  const active = activeTurn(session);
  const last = session?.turns.at(-1);
  const turn = active ?? (last?.model && model && (last.model.providerId !== model.providerId || last.model.modelId !== model.modelId)
    ? undefined : last);
  const estimate = turn?.estimate;
  const limit = turn?.inputBudget;
  const ratio = estimate !== undefined && Number.isFinite(estimate) && estimate >= 0 && limit !== undefined && Number.isFinite(limit) && limit > 0
    ? Math.min(1, estimate / limit) : undefined;
  return { turn, estimate, limit, ratio };
}

export function composerButtons(value: DraftInput, session: Session | undefined, hasModel: boolean,
  pending?: 'sending' | 'stopping', checkingReferences = false) {
  const active = activeTurn(session);
  const waiting = active?.status === 'waiting';
  const busy = pending ?? (active?.status === 'stopping' ? 'stopping' : undefined);
  const retry = Boolean(value.submission);
  const canSend = Boolean(value.text.trim() || !value.directive && value.references.length) && hasModel && !(value.replace && session?.replacement);
  const action: keyof typeof composerActionLabels = busy ?? (waiting ? 'stop' : retry ? 'retry' : canSend ? value.replace ? 'replace' : active ? 'queue' : 'send'
    : active || checkingGoal(session) ? 'stop' : 'send');
  return { action, active, waiting, retry, busy, canSend, disabled: Boolean(busy || checkingReferences && action !== 'stop') || action === 'send' && !canSend,
    alternatives: Boolean(active && !value.directive && !busy && ['queue', 'replace', 'retry'].includes(action)) };
}

export function prepareSubmission(value: DraftInput, mode: SendMode, createId: () => string,
  home?: SessionHome, language?: string, turnId?: string): Submission {
  const saved = value.submission;
  if (value.directive) { mode = 'send'; turnId = undefined }
  if (saved?.mode === mode && saved.turnId === turnId) return saved;
  return { requestId: value.pendingRequestId ?? saved?.requestId ?? createId(), submissionId: createId(),
    mode, turnId, directive: value.directive, ...home, language, template: home ? value.template : undefined,
    permissionMode: home ? composerPermission(value) : undefined };
}

export function withoutSubmission(value: DraftInput): DraftInput {
  const { submission, ...draft } = value;
  return submission ? { ...draft, pendingRequestId: submission.requestId } : draft;
}

export function submittingDraft(value: DraftInput, submission: Submission): DraftInput {
  const draft = value.submission && value.submission !== submission ? withoutSubmission(value) : value;
  return { ...draft, submission };
}

export async function confirmSubmission(send: (signal: AbortSignal) => Promise<Receipt>,
  lookup: (signal: AbortSignal) => Promise<Receipt | undefined | null>, options: { reconcile?: boolean; signal?: AbortSignal } = {}): Promise<Receipt> {
  const deadline = (duration: number) => {
    const timeout = AbortSignal.timeout(duration);
    return options.signal ? AbortSignal.any([options.signal, timeout]) : timeout;
  };
  const recover = () => lookup(deadline(receiptLookupMs)).catch(() => undefined);
  if (options.reconcile) {
    const accepted = await recover();
    if (accepted) return accepted;
  }
  try { return await send(deadline(sendConfirmationMs)) }
  catch (error) {
    options.signal?.throwIfAborted();
    const accepted = await recover();
    if (accepted) return accepted;
    throw error;
  }
}

export type DiagnosticSource = Pick<Snapshot, 'cursor' | 'diagnostics'>;

export class SessionDiagnosticView {
  private sessionId?: string;
  private tree?: string;
  private boot?: string;
  private after = 0;
  private observed?: DiagnosticSnapshot;
  private observedLocally = 0;

  open(sessionId?: string, snapshot?: DiagnosticSource, submittedFrom?: DiagnosticSource): void {
    const { tree, boot } = snapshot?.cursor ?? {};
    if (sessionId === this.sessionId && tree === this.tree && boot === this.boot && !submittedFrom) return;
    this.sessionId = sessionId;
    this.tree = tree;
    this.boot = boot;
    const sameRuntime = submittedFrom?.cursor?.tree === tree && submittedFrom?.cursor?.boot === boot;
    this.after = (sameRuntime ? submittedFrom?.diagnostics?.sequence : undefined) ?? snapshot?.diagnostics?.sequence ?? 0;
  }

  recent(sessionId?: string, snapshot?: DiagnosticSource): LiveDiagnostic | undefined {
    this.open(sessionId, snapshot);
    const source = snapshot?.diagnostics;
    if (!sessionId || !source) return;
    if (source !== this.observed) {
      this.observed = source;
      this.observedLocally = Date.now();
    }
    const now = source.observedAt + Date.now() - this.observedLocally;
    return source.notices.findLast(item => item.scope.sessionId === sessionId
      && item.sequence > this.after && item.expiresAt > now);
  }

  dismiss(sequence: number): void { this.after = Math.max(this.after, sequence) }
}

export function resolveSessionHome(workspaces: readonly Workspace[], defaultWorkspace?: string, home?: SessionHome): SessionHome {
  const workspace = home?.workspace;
  return { workspace: workspaces.some(project => project.id === workspace) ? workspace : defaultWorkspace };
}

export function pendingApproval(session?: Session) {
  const turn = activeTurn(session);
  if (!session || turn?.status !== 'waiting') return undefined;
  for (const step of turn.steps) {
    if (step.kind !== 'assistant') continue;
    const call = step.tools.find(tool => tool.state === 'permission' && tool.authorization);
    if (call?.authorization) return { session, turn, call, request: call.authorization };
  }
}

export function approvalOptions(pending: NonNullable<ReturnType<typeof pendingApproval>>, workspaces: readonly Workspace[]) {
  const has = (kind: ApprovalTarget['kind']) => pending.request.targets.some(entry => entry.kind === kind);
  const targets: ApprovalTarget['kind'][] = has('file') ? ['file', 'directory'] : has('directory') ? ['directory'] : ['operation'];
  const workspace = workspaces.find(item => item.id === pending.session.workspaceId);
  const scopes: ('session' | 'workspace')[] = workspace ? ['session', 'workspace'] : ['session'];
  return { targets, scopes, workspace };
}

export function approvalLabels(pending: NonNullable<ReturnType<typeof pendingApproval>>): { title: Label; allow: Label } {
  if (pending.request.once && pending.call.name === 'session_stop') return { title: 'confirmSessionStop', allow: 'confirmStopAction' };
  return pending.request.once ? { title: 'approvalOnceRequired', allow: 'approvalAllowOnce' }
    : { title: 'approvalRequired', allow: 'approvalAllow' };
}

export function approvalDecision(pending: NonNullable<ReturnType<typeof pendingApproval>>, decision: 'allow' | 'deny',
  target: ApprovalTarget['kind'], scope: 'session' | 'workspace') {
  return { sessionId: pending.session.id, turnId: pending.turn.id, callId: pending.call.id, approvalId: pending.request.id, decision,
    target: pending.request.once ? undefined : target, scope: pending.request.once ? undefined : scope };
}
