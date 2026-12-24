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
import { omitUndefined, optionalField, isObject } from '@mokrew/contracts/field-values';
import { checkingGoal, defaultPromptId, promptVariant, providerModels, selectedModel, selectedProviderId, sessionPermissionMode, turnRequestId } from '@mokrew/contracts/schema';
import type { AssistantStep, ApprovalTarget, GoalCheck, ModelSelection, PermissionMode, Receipt, Session, Template, TemplateSummary, Turn, Workspace } from '@mokrew/contracts/schema';
import { diagnosticIsLive, diagnosticMessage, receiptLookupMs, sendConfirmationMs } from '@mokrew/contracts/diagnostics';
import type { DiagnosticNotice, DiagnosticSnapshot, LiveDiagnostic } from '@mokrew/contracts/diagnostics';
import type { ConversationReference } from '@mokrew/contracts/references';
import { mergeReferences, parseReferences } from '@mokrew/contracts/references';
import { pendingTarget, queuedUserInput, type PendingItem, type PendingTarget } from '@mokrew/contracts/pending';

import type { SessionHome } from './workbench.js';
import type { Label, Snapshot } from './workbench-ui.js';

export const pendingLabels = { supplement: 'pendingSteer', queued: 'queueShort', undelivered: 'notDelivered',
  replacement: 'sendReplacement', goal: 'goal', peer: 'queuePeer' } satisfies Record<PendingItem['kind'], Label>;

export function staleQueueEdit(session: Session | undefined, draft: DraftInput): boolean {
  const target = draft.queueEdit?.target;
  return !!target && !!session && !session.queue.some(input =>
    input.requestId === target.requestId && (input.pendingVersion ?? 0) === target.version);
}

export function keepQueueEdit(draft: DraftInput): DraftInput {
  if (!draft.queueEdit) return draft;
  const prior = draft.queueEdit.previous;
  return { ...prior, text: [prior.text, draft.text].filter(Boolean).join('\n'),
    references: mergeReferences(prior.references, draft.references) };
}

export function editQueuedDraft(draft: DraftInput, item: PendingItem): DraftInput | undefined {
  if (item.kind !== 'queued' || draft.submission || draft.pendingRequestId || draft.queueEdit || draft.replace || draft.directive) return;
  return { text: item.input.text, references: parseReferences(item.input.references),
    queueEdit: { target: pendingTarget(item), previous: draft } };
}

export function queueEditCommand(session: string, draft: DraftInput) {
  if (!draft.queueEdit) throw new Error('当前草稿未关联待编辑消息');
  return { session, action: 'edit', target: draft.queueEdit.target, text: draft.text, references: parseReferences(draft.references) };
}

export function canSteer(session: Session | undefined, draft: DraftInput) {
  return activeTurn(session)?.status === 'running' && !session?.replacement && !draft.replace && !draft.directive
    && !draft.queueEdit && !draft.submission && !draft.pendingRequestId;
}

/** Include child tasks, but never prompt for a different conversation's form. */
export function sessionInputs(state: Snapshot, session?: Session) {
  if (!session) return [];
  return (state.mcpInputs ?? []).filter(request => {
    const seen = new Set<string>();
    for (let id: string | undefined = request.sessionId; id && !seen.has(id); id = state.sessions.find(item => item.id === id)?.parentId) {
      if (id === session.id) return true;
      seen.add(id);
    }
    return false;
  });
}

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
  queueEdit?: { target: PendingTarget; previous: DraftInput };
  text: string;
  references: ConversationReference[];
  directive?: 'goal';
  replace?: { turnId: string; requestId: string };
  submission?: Submission;
  pendingRequestId?: string;
  template?: string;
  permissionMode?: PermissionMode;
}

function permission(value: unknown): value is PermissionMode | undefined {
  return value===undefined || value==='read-only' || value==='approval' || value==='full';
}

function submission(value: unknown): value is Submission {
  return isObject(value) && typeof value.requestId==='string'
    && (value.mode==='send' || value.mode==='replace' || value.mode==='steer')
    && (value.directive===undefined || value.directive==='goal') && permission(value.permissionMode)
    && ['submissionId','workspace','template','language','turnId'].every(key=>value[key]===undefined || typeof value[key]==='string');
}

function pending(value: unknown): value is PendingTarget {
  return isObject(value) && typeof value.kind==='string' && typeof value.requestId==='string'
    && typeof value.id==='string' && typeof value.version==='number' && Number.isSafeInteger(value.version)
    && ['queued','supplement','undelivered','replacement','goal','peer'].includes(value.kind);
}

// A queue edit temporarily replaces the composer. Recover both drafts together
// so cancelling the edit can still restore the previous text and references.
export function readComposerDraft(input: unknown): DraftInput | undefined {
  const seen=new Set<object>();
  function read(value: unknown): DraftInput | undefined {
    if (!isObject(value) || seen.has(value) || typeof value.text!=='string') return;
    seen.add(value);
    const draft: DraftInput={text:value.text,references:parseReferences(value.references)};
    if(value.directive==='goal')draft.directive='goal';
    if(typeof value.pendingRequestId==='string')draft.pendingRequestId=value.pendingRequestId;
    if(typeof value.template==='string')draft.template=value.template;
    if(value.permissionMode!==undefined && permission(value.permissionMode))draft.permissionMode=value.permissionMode;
    if(isObject(value.replace) && typeof value.replace.turnId==='string' && typeof value.replace.requestId==='string')
      draft.replace={turnId:value.replace.turnId,requestId:value.replace.requestId};
    if(value.submission!==undefined) {
      if(!submission(value.submission))return;
      draft.submission=value.submission;
    }
    if(value.queueEdit!==undefined) {
      if(!isObject(value.queueEdit)||!pending(value.queueEdit.target))return;
      const previous=read(value.queueEdit.previous);
      if(!previous)return;
      draft.queueEdit={target:value.queueEdit.target,previous};
    }
    return draft;
  }
  try {return read(input)} catch {return}
}

export function systemPromptOption(entry: TemplateSummary, locale = 'zh-CN', boundLanguage?: string) {
  const { id, name, variants } = entry;
  const variant = boundLanguage ? variants?.find(item => item.language === boundLanguage) : promptVariant(variants ?? [], locale);
  return { id, name, isDefault: id === defaultPromptId, language: boundLanguage ?? variant?.language,
    available: !variants || Boolean(variant) };
}

export function selectedSystemPrompt(state: Pick<Snapshot, 'templates'>, session?: Session, homeId?: string, locale = 'zh-CN') {
  const id = (session ? session.template?.id : homeId) ?? defaultPromptId;
  const entry = state.templates.find(item => item.id === id);
  const language = session?.template?.language;
  if (entry) return systemPromptOption(entry, session?.promptLanguage ?? locale, language);
  return { id, name: session?.template?.name ?? id, isDefault: id === defaultPromptId, language, available: false };
}

export async function readSystemPrompt(prompt: ReturnType<typeof selectedSystemPrompt>, locale: string,
  load: (args: { id: string; language: string }) => Promise<Template>) {
  if (!prompt.available) return;
  const value = await load({ id: prompt.id, language: prompt.language ?? locale });
  // Existing conversations keep their exact ID and language even if the catalog changes.
  if (value.id === prompt.id && (!prompt.language || value.language === prompt.language)) return value;
  return undefined;
}

export const composerPermissions = [
  ['read-only', 'permissionReadOnly'], ['approval', 'permissionApproval'], ['full', 'permissionFull'],
] as const satisfies readonly [PermissionMode, Label][];

export const composerActionLabels = {
  send: 'send', queue: 'queueMessage', steer: 'steer', saveQueue: 'saveQueueEdit', replace: 'sendReplacement', stop: 'stop', retry: 'retrySend',
  sending: 'sending', stopping: 'stopping',
} as const satisfies Record<string, Label>;

// A step can contain a visible reply or a delivered file alongside an action.
// Keep the public content in order, without including reasoning or tool payloads.
export function terminalReply(step: AssistantStep): string {
  const blocks = step.content?.length ? step.content : [{ type: 'text' as const, text: step.text }];
  return blocks.map(part => part.type === 'text' ? part.text
    : '[' + part.name + ' · resource=' + part.resource + ']' + (part.transcript ? ' ' + part.transcript : ''))
    .filter(Boolean).join('\n');
}

export function activeTurn(session?: Session): Turn | undefined {
  return session?.turns.find(turn => turn.id === session.activeTurnId);
}
const failureLabels = {
  'model-configuration': 'turnConfigError', 'model-network': 'turnNetworkError', 'model-timeout': 'turnTimedOut',
  'model-rate-limit': 'turnRateLimit', 'model-http': 'turnServiceError', 'system-prompt': 'turnPromptError',
} as const satisfies Record<NonNullable<Turn['failureCode']>, Label>;

const twoDigits = (value: number) => String(value).padStart(2, '0');

export function localCalendarDay(date = new Date()): string {
  return [date.getFullYear(), twoDigits(date.getMonth() + 1), twoDigits(date.getDate())].join('-');
}

/** The runtime records the end of the whole turn, including tool calls and interruptions. */
export function turnEndTime(turn: Pick<Turn, 'status' | 'endedAt'>, today = localCalendarDay()) {
  if (!turn.endedAt || (turn.status !== 'complete' && turn.status !== 'failed' && turn.status !== 'stopped')) return;
  const end = new Date(turn.endedAt);
  if (!Number.isFinite(end.getTime())) return;
  const day = localCalendarDay(end);
  const clock = twoDigits(end.getHours()) + ':' + twoDigits(end.getMinutes());
  return {
    iso: end.toISOString(),
    short: day === today ? clock : day + ' ' + clock,
    full: day + ' ' + clock + ':' + twoDigits(end.getSeconds()),
  };
}

export function turnOutcomeLabel(turn: Turn): Label | undefined {
  if (turn.status !== 'failed' && turn.status !== 'stopped') return;
  if (turn.steps.some(step => step.kind === 'assistant' && step.tools.some(tool => tool.uncertainty))) return 'turnUncertain';
  if (turn.status === 'stopped') return 'turnStopped';
  return turn.failureCode ? failureLabels[turn.failureCode] : 'turnFailed';
}

export function goalStateLabel(session: Session): Label {
  if (session.goal?.pendingRequestId && session.goal.status === 'active') return 'goalQueued';
  if (session.goal?.blockedTurnId) return 'goalRunFailed';
  if (session.goal?.reason && session.turns.at(-1)?.goalCheck?.status === 'failed') return 'goalCheckFailed';
  switch (session.goal?.status) {
    case 'complete': return 'goalComplete';
    case 'partial': return 'goalPartial';
    case 'paused': return 'goalPaused';
    case 'blocked': return 'goalBlocked';
    default: return checkingGoal(session) ? 'goalChecking' : 'goalRunning';
  }
}
export function goalCheckLabel(check: GoalCheck): Label {
  if (check.status === 'running') return 'goalChecking';
  if (check.status === 'failed') return 'goalCheckFailed';
  if (check.status === 'stopped') return 'goalCheckStopped';
  if (check.result?.outcome === 'partial') return 'goalPartial';
  if (check.result?.outcome === 'complete') return 'goalComplete';
  return check.result?.outcome === 'blocked' ? 'goalBlocked' : 'goalGap';
}

export function composerPermission(value: DraftInput, session?: Session): PermissionMode {
  return session ? sessionPermissionMode(session) : sessionPermissionMode({ ...optionalField('permissionMode', value.permissionMode) });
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

type ComposerTurnAction = 'queue' | 'steer' | 'stop';

export function hasComposerContent(value: DraftInput) {
  return Boolean(value.text.trim() || !value.directive && value.references.length);
}

export function composerButtons(value: DraftInput, session: Session | undefined, hasModel: boolean,
  pending?: 'sending' | 'stopping', checkingReferences = false, steerTurnId?: string) {
  const active = activeTurn(session);
  const turnId = active?.id ?? session?.goal?.checkingTurnId;
  const waiting = active?.status === 'waiting';
  const busy = pending ?? (active?.status === 'stopping' ? 'stopping' : undefined);
  const retry = Boolean(value.submission);
  const hasContent = hasComposerContent(value);
  const canSend = hasContent && !staleQueueEdit(session, value) && (hasModel || Boolean(value.queueEdit))
    && !(value.replace && session?.replacement);
  const switchable = hasContent && canSteer(session, value);
  // A mode selection belongs to this turn only. Never apply it to a later turn or a retry.
  let action: keyof typeof composerActionLabels = 'send';
  if (busy) action = busy;
  else if (waiting) action = 'stop';
  else if (value.queueEdit) action = 'saveQueue';
  else if (retry) action = 'retry';
  else if (value.replace) action = 'replace';
  else if (turnId && !hasContent && !value.directive) action = 'stop';
  else if (switchable && steerTurnId === turnId) action = 'steer';
  else if (hasContent && (active || session?.queuePaused || session?.queue?.length)) action = 'queue';
  const menu: ComposerTurnAction[] = [];
  if (turnId && !busy && action !== 'stop') {
    if (switchable) menu.push('queue', 'steer');
    menu.push('stop');
  }
  const disabled = Boolean(busy || action !== 'stop' && (checkingReferences || !canSend && !retry));
  const stopLabel = session?.queue?.some(queuedUserInput) ? 'queueStopPending' : 'queueStop';
  return { action, active, turnId, waiting, retry, busy, canSend, disabled, menu, stopLabel, menuOnly: disabled && menu.length > 0 } as const;
}

export function prepareSubmission(value: DraftInput, mode: SendMode, createId: () => string,
  home?: SessionHome, language?: string, turnId?: string): Submission {
  const saved = value.submission;
  if (value.directive) { mode = 'send'; turnId = undefined }
  if (saved?.mode === mode && saved.turnId === turnId) return saved;
  return { requestId: value.pendingRequestId ?? saved?.requestId ?? createId(), submissionId: createId(),
    mode, ...(turnId !== undefined && { turnId }), ...optionalField('directive', value.directive), ...home, ...(language !== undefined && { language }), ...optionalField('template', home ? value.template : undefined),
    ...(home && { permissionMode: composerPermission(value) }) };
}

export function withoutSubmission(value: DraftInput): DraftInput {
  const { submission, ...draft } = value;
  return submission ? { ...draft, pendingRequestId: submission.requestId } : draft;
}

type DraftEdit = Pick<Partial<DraftInput>, 'text' | 'references' | 'permissionMode'> & {
  directive?: DraftInput['directive'];
  replace?: DraftInput['replace'];
  template?: DraftInput['template'];
};

/** A change supersedes the submitted payload but keeps its request for reconciliation. */
export function editDraft(value: DraftInput, change: DraftEdit): DraftInput {
  return omitUndefined({ ...withoutSubmission(value), ...change });
}

export function clearDraftRequest(value: DraftInput): DraftInput {
  const { submission: _submission, pendingRequestId: _pending, ...draft } = value;
  return draft;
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
export type TurnDiagnostic = Pick<DiagnosticNotice, 'level' | 'message' | 'action'>;

export class SessionDiagnosticView {
  private sessionId: string | undefined;
  private tree: string | undefined;
  private boot: string | undefined;
  private after = 0;
  private observed?: DiagnosticSnapshot;
  private observedLocally = 0;
  private readonly turnFailures = new Map<string, LiveDiagnostic>();
  private retryFailures = new Map<string, TurnDiagnostic>();

  open(sessionId?: string, snapshot?: DiagnosticSource, submittedFrom?: DiagnosticSource): void {
    const { tree, boot } = snapshot?.cursor ?? {};
    if (sessionId === this.sessionId && tree === this.tree && boot === this.boot && !submittedFrom) return;
    this.sessionId = sessionId;
    this.tree = tree;
    this.boot = boot;
    const sameRuntime = submittedFrom?.cursor?.tree === tree && submittedFrom?.cursor?.boot === boot;
    this.after = (sameRuntime ? submittedFrom?.diagnostics?.sequence : undefined) ?? snapshot?.diagnostics?.sequence ?? 0;
    this.turnFailures.clear();
    this.retryFailures = new Map<string, TurnDiagnostic>();
  }

  private live(sessionId?: string, snapshot?: DiagnosticSource): LiveDiagnostic[] {
    this.open(sessionId, snapshot);
    const source = snapshot?.diagnostics;
    if (!sessionId || !source) return [];
    if (source !== this.observed) {
      this.observed = source;
      this.observedLocally = Date.now();
    }
    const now = source.observedAt + Date.now() - this.observedLocally;
    return source.notices.filter(item => item.scope.sessionId === sessionId
      && item.sequence > this.after && diagnosticIsLive(item, now));
  }

  recent(sessionId?: string, snapshot?: DiagnosticSource): LiveDiagnostic | undefined {
    return this.live(sessionId, snapshot).at(-1);
  }

  forTurns(session?: Pick<Session, 'id' | 'turns'>, snapshot?: DiagnosticSource): Map<string, TurnDiagnostic[]> {
    const live = Map.groupBy(this.live(session?.id, snapshot), notice => notice.scope.turnId);
    const notices = new Map<string, TurnDiagnostic[]>();
    for (const turn of session?.turns ?? []) {
      const current = (live.get(turn.id) ?? []).filter(notice => !notice.scope.requestId || notice.scope.requestId === turnRequestId(turn));
      const failure = current.findLast(notice => notice.level === 'error');
      if (turn.status === 'failed' && failure && failure.sequence > (this.turnFailures.get(turn.id)?.sequence ?? 0)) {
        this.turnFailures.set(turn.id, failure);
        this.retryFailures.delete(turn.id);
      }
      if (turn.status === 'complete') {
        this.turnFailures.delete(turn.id);
        this.retryFailures.delete(turn.id);
      }
      const messages: TurnDiagnostic[] = current.filter(notice => notice.level !== 'error'
        && (notice.code !== 'model-retrying' || turn.status === 'running'));
      const error = this.retryFailures.get(turn.id) ?? this.turnFailures.get(turn.id);
      if (error) messages.unshift(error);
      if (messages.length) notices.set(turn.id, messages);
    }
    return notices;
  }

  retryFeedback(turnId: string): (error: unknown) => void {
    const failures = this.retryFailures;
    failures.delete(turnId);
    return error => failures.set(turnId, { level: 'error', message: diagnosticMessage(error) });
  }

  dismiss(sequence: number): void { this.after = Math.max(this.after, sequence) }
}

export function resolveSessionHome(workspaces: readonly Workspace[], defaultWorkspace?: string, home?: SessionHome): SessionHome {
  const workspace = home?.workspace;
  return { ...optionalField('workspace', workspaces.some(project => project.id === workspace) ? workspace : defaultWorkspace) };
}

export function pendingApproval(session?: Session) {
  const turn = activeTurn(session);
  if (!session || session.replacement || turn?.status !== 'waiting') return undefined;
  for (const step of turn.steps) {
    if (step.kind !== 'assistant') continue;
    const call = step.tools.find(tool => tool.state === 'permission' && tool.authorization && !tool.authorization.decision);
    if (call?.authorization) return { session, turn, call, request: call.authorization };
  }
  return undefined;
}

export function approvalOptions(pending: NonNullable<ReturnType<typeof pendingApproval>>, workspaces: readonly Workspace[]) {
  const has = (kind: ApprovalTarget['kind']) => pending.request.targets.some(entry => entry.kind === kind);
  const targets: ApprovalTarget['kind'][] = has('file') ? ['file', 'directory'] : has('directory') ? ['directory'] : ['operation'];
  const workspace = workspaces.find(item => item.id === pending.session.workspaceId);
  const scopes: ('session' | 'workspace')[] = workspace ? ['session', 'workspace'] : ['session'];
  return { targets, scopes, workspace };
}

export function approvalLabels(pending: NonNullable<ReturnType<typeof pendingApproval>>): { title: Label; allow: Label } {
  return pending.request.once ? { title: 'approvalOnceRequired', allow: 'approvalAllowOnce' }
    : { title: 'approvalRequired', allow: 'approvalAllow' };
}

export function approvalDecision(pending: NonNullable<ReturnType<typeof pendingApproval>>, decision: 'allow' | 'deny',
  target: ApprovalTarget['kind'], scope: 'session' | 'workspace') {
  return { sessionId: pending.session.id, turnId: pending.turn.id, callId: pending.call.id, approvalId: pending.request.id, decision,
    target: pending.request.once ? undefined : target, scope: pending.request.once ? undefined : scope };
}
