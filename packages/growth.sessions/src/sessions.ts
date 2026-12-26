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
import { omitUndefined, setOptionalField, optionalField, itemAt, isList, isObject, strings, finite } from '@mokrew/contracts/field-values';
import { randomUUID } from 'node:crypto';
import { DiagnosticError, diagnosticMessage, rejectIfAborted } from '@mokrew/contracts/diagnostics';
import type { DiagnosticNotice, DiagnosticPublisher, DiagnosticReader } from '@mokrew/contracts/diagnostics';
import type { Catalog } from '@mokrew/contracts/catalog';
import type { Operations } from '@mokrew/contracts/operations';
import { executionEntry } from '@mokrew/contracts/entries';
import type { Agent } from '@mokrew/growth.agent/agent';
import { mimeOf } from '@mokrew/contracts/mime';
import { reasoningFromContinuation } from '@mokrew/contracts/model-reasoning';
import type { Resources } from '@mokrew/growth.resources/resources';
import type { Models } from '@mokrew/growth.models/models';
import type { AssistantStep, GoalCheckResult, Input, MediaProgress, ReplyBlock, ModelSelection, ModelUsageAttempt, PermissionMode, Receipt, Session, Source, State, ToolCall, ToolResult, Turn } from '@mokrew/contracts/schema';
import { canAssociateWorkspace, defaultPromptId, errorText, named, now, optionalString, record, resumableTurn, selectedModel, sessionPermissionMode, string,
  turnEntry, turnRequestId, workspaceByReference } from '@mokrew/contracts/schema';
import { decoded, versionOf } from '@mokrew/contracts/file-text';
import { referenceLabel, resourceReferenceIds, userPrompt } from '@mokrew/contracts/references';
import type { FileEnvironment } from '@mokrew/contracts/environment';
import { documentFormat } from '@mokrew/contracts/file-format';
import type { Documents } from '@mokrew/growth.documents/documents';
import type { Template } from '@mokrew/contracts/schema';
import type { Store } from '@mokrew/storage';
import type { ToolKit } from '@mokrew/growth.tools/toolkit';
import { StaleToolError, tool, ToolExecutionError, UncertainToolError } from '@mokrew/contracts/tool';
import type { PreparedTool, ToolContext } from '@mokrew/contracts/tool';
import { approvalSelection, approvalTargets, approved, newAuthorization, rememberApproval, sameApprovalTargets } from './approvals.js';
import { installGenerationTools, mediaIds, saveBlocks } from './media.js';
import { installSessionTools } from './collaboration.js';
import { queuedUserInput } from '@mokrew/contracts/pending';
import { changeQueue, nextHandle } from './queue.js';
import { askUser } from './questions.js';
import { answerText, parseAnswers, pendingQuestions } from '@mokrew/contracts/questions';
import { promptLanguage } from './tasker-prompt.js';
import { resolveInputReferences } from './reference-input.js';
import { goalCheckMessage, goalContinuation, goalInput, goalPrompt, installGoalTools, mergeSkipped } from './goals.js';

const textField = { type: 'string' };
const unnamedSession = '新会话';
const titleLimits = { maximum: 32, hanWeight: 2 };
const titleTimeoutMs = 45_000;
const titleCharacters = new Intl.Segmenter(undefined, { granularity: 'grapheme' });
const hanCharacter = /\p{Script=Han}/u;

function boundedTitle(value: string): string {
  const title = value.replace(/\s+/gu, ' ').trim();
  const characters: string[] = [];
  let length = 0;
  for (const { segment } of titleCharacters.segment(title)) {
    length += hanCharacter.test(segment) ? titleLimits.hanWeight : 1;
    if (length > titleLimits.maximum) break;
    characters.push(segment);
  }
  return characters.join('').trimEnd();
}

function firstTitle(text: string): string {
  const line = text.trim().split(/\r?\n/u, 1)[0] ?? '';
  const sentence = line.split(/[。！？!?]|\.(?=\s|$)/u, 1)[0];
  return boundedTitle(sentence || line) || unnamedSession;
}

function modelTitle(text: string): string {
  const line = text.split(/\r?\n/u).map(value => value.trim()).find(value => value && !value.startsWith('\x60\x60\x60')) ?? '';
  return boundedTitle(line.replace(/^(?:#+\s+|(?:标题|Title)\s*[:：]\s*)/iu, '')
    .replace(/^[“”"'‘’「」『』]+|[“”"'‘’「」『』]+$/gu, ''));
}

function isGoalCheckResult(value: unknown): value is GoalCheckResult {
  if (!isObject(value)) return false;
  const { outcome, evidence, gaps, skipped, notes } = value;
  return (outcome === 'complete' || outcome === 'continue' || outcome === 'partial' || outcome === 'blocked')
    && strings(evidence) && strings(gaps) && (notes === undefined || strings(notes))
    && (skipped === undefined || isList(skipped) && skipped.every(entry => isObject(entry)
      && typeof entry.item === 'string' && typeof entry.reason === 'string' && typeof entry.evidence === 'string'));
}

function isReplyBlock(block: unknown): block is ReplyBlock {
  if (!isObject(block)) return false;
  if (block.type === 'text') return typeof block.text === 'string';
  return (block.type === 'image' || block.type === 'audio')
    && typeof block.resource === 'string' && typeof block.name === 'string' && typeof block.mime === 'string'
    && (block.transcript === undefined || typeof block.transcript === 'string')
    && [block.duration, block.width, block.height].every(value => value === undefined || finite(value));
}

function current(session: Session): Turn | undefined {
  return session.turns.find(turn => turn.id === session.activeTurnId);
}
function currentCheck(session: Session) {
  return session.turns.find(turn => turn.id === session.goal?.checkingTurnId)?.goalCheck;
}
function detachGoalCheck(session: Session) {
  const check = currentCheck(session);
  if (session.goal) delete session.goal.checkingTurnId;
  if (check?.status === 'running') check.status = 'stopped';
  return check;
}
function mainTurnFailure(session: Session): string {
  return session.promptLanguage === 'en-US' ? 'The main turn failed.' : '主会话轮次执行失败。';
}
function activateGoal(session: Session): void {
  if (!session.goal) return;
  if (session.goal.status === 'blocked') delete session.goal.skipped;
  session.goal.status = 'active';
  delete session.goal.blockedTurnId;
  delete session.goal.reason;
}
function reserveGoal(input: Input): NonNullable<Session['goal']> {
  return { id: randomUUID(), objective: input.text.trim(), revision: 0, status: 'active', pendingRequestId: input.requestId };
}
function nextInputIndex(session: Session): number {
  // Pausing a queued goal must not hold up ordinary messages behind it.
  const pending = session.goal?.status === 'paused' ? session.goal.pendingRequestId : undefined;
  return session.queue.findIndex(input => input.requestId !== pending && !(session.queuePaused && queuedUserInput(input)));
}
function cancelGoalInputs(next: State, session: Session, pending?: string): void {
  session.queue = session.queue.filter(input => {
    if (input.source.kind !== 'goal' && input.requestId !== pending) return true;
    setReceipt(next, input.requestId, 'cancelled');
    return false;
  });
}
function lastUser(session: Session): Turn | undefined {
  return session.turns.findLast(turn => turn.input.source.kind === 'user');
}
function toolsIn(turn: Turn): ToolCall[] {
  return turn.steps.flatMap(step => step.kind === 'assistant' ? step.tools : []);
}
function pendingGrowth(call: ToolCall) {
  const summary = call.result?.summary;
  return call.name === 'growth_apply' && call.state === 'done' && call.result?.ok
    && typeof summary?.growthRestart === 'string' && typeof summary.evidence === 'string'
    ? { id: summary.growthRestart, evidence: summary.evidence } : undefined;
}
const terminalJobTool = /^(internal|external)_terminal_(run|read)$/u;
function pendingTerminalId(call: ToolCall) {
  const summary = call.result?.summary;
  if (!call.completion && typeof summary?.runId === 'string' && terminalJobTool.test(call.name)
    && (summary.status === 'starting' || summary.status === 'running')) return summary.runId;
  return undefined;
}
// A PTY cannot be reattached after a runtime restart. Older sessions may
// already contain a final observation made by a later terminal_read.
function recoverTerminalCalls(session: Session): void {
  const outcomes = new Map<string, ToolResult>();
  const calls = session.turns.flatMap(toolsIn);
  for (const call of calls) {
    const result = call.completion ?? call.result;
    const summary = result?.summary;
    if (result && typeof summary?.runId === 'string' && terminalJobTool.test(call.name)
      && (summary.status === 'exited' || summary.status === 'interrupted' || summary.status === 'uncertain')) {
      outcomes.set(summary.runId, result);
    }
  }
  for (const call of calls) {
    const id = pendingTerminalId(call);
    if (!id) continue;
    const summary = { ...call.result?.summary, status: 'uncertain' };
    call.completion = outcomes.get(id) ?? {
      ok: false, failure: 'failed', summary, value: summary, text: '运行端已重启，无法确认原终端任务的结果。',
    };
  }
}
function outputResources(call: ToolCall): string[] {
  return [call.result, call.completion].flatMap(result => [
    ...(result?.resources ?? []), ...(result?.outputFiles?.map(file => file.resource) ?? []),
    ...(result?.detailResource ? [result.detailResource] : [])]);
}
function completeCall(call: ToolCall, result: ToolResult): void {
  call.state = 'done';
  call.result = result;
  delete call.readOnly;
  if (result.ok) delete call.mediaJob;
  if (!call.authorization?.decision) delete call.authorization;
  delete call.uncertainty;
}
function unknownEffect(next: State, session: Session, turn: Turn, call: ToolCall,
  uncertainty: NonNullable<ToolCall['uncertainty']>, partial?: ToolResult): ToolResult {
  const status = uncertainty === 'timed-out' ? '工具执行超时，操作结果无法确认'
    : uncertainty === 'cancelled' ? '工具执行已取消，操作结果无法确认' : '工具执行中断，操作结果无法确认';
  const result: ToolResult = { ...partial, ok: false, failure: uncertainty === 'interrupted' ? 'failed' : uncertainty,
    text: partial?.text ? status + '\n' + partial.text : status };
  completeCall(call, result);
  call.uncertainty = uncertainty;
  const previous = next.effects.find(item => item.sessionId === session.id && item.turnId === turn.id && item.callId === call.id);
  if (previous) previous.result ??= result;
  else {
    next.effects.push({ sessionId: session.id, turnId: turn.id, callId: call.id, tool: call.name, input: call.input, result });
  }
  return result;
}
const deniedApproval: ToolResult = { ok: false, failure: 'cancelled', text: '用户拒绝了这次工具授权' };
const readOnlyApproval: ToolResult = { ok: false, failure: 'cancelled', text: '会话已切换为只读，待授权调用已取消' };
const interruptedTurn: ToolResult = { ok: false, failure: 'cancelled', text: '工具调用随轮次结束而停止' };
function freshTurn(session: Session, input: Input, next: State): Turn {
  const instant = now();
  return {
    id: randomUUID(), input, stage: 'model', status: 'running',
    steps: [], supplements: [], cancelledSupplements: [], children: [],
    ...optionalField('model', input.model ?? selectedModel(next, session.model)), startedAt: instant,
  };
}
function receipt(next: State, requestId: string): Receipt | undefined {
  return next.receipts.find(entry => entry.requestId === requestId);
}
function setReceipt(next: State, requestId: string, state: Receipt['state'], turnId?: string): void {
  const entry = receipt(next, requestId);
  if (entry) { entry.state = state; if (turnId) entry.turnId = turnId }
}
function parsePermissionMode(value: unknown): PermissionMode {
  if (value === 'read-only' || value === 'approval' || value === 'full') return value;
  throw new Error('会话权限模式无效');
}
function newSession(args: Record<string, unknown>, next: State, templateFor: (ref: string, language: string) => Template, parent?: Session): Session {
  if (args.parent !== undefined) throw new Error('子会话由父会话通过分任务工具创建');
  if (parent && (args.workspace !== undefined || args.template !== undefined || args.permissionMode !== undefined)) {
    throw new Error('子会话沿用父会话的工作区和初始权限，并需要专用系统提示词');
  }
  const workspace = optionalString(args.workspace, '工作区');
  const workspaceId = parent ? parent.workspaceId ?? next.defaultWorkspace?.id
    : workspace ? workspaceByReference(next, workspace).id : next.defaultWorkspace?.id;
  const templateKey = optionalString(args.template, '模板');
  const explicitPrompt = parent ? string(args.systemPrompt, '子任务系统提示词') : optionalString(args.systemPrompt, '系统提示词');
  const locale = parent?.promptLanguage ?? promptLanguage(args.language);
  const template = explicitPrompt === undefined ? templateFor(templateKey ?? defaultPromptId, locale) : undefined;
  // A saved selection is an ID. A different prompt with that name must not replace a removed selection.
  if (templateKey && (args.commandDraft || args.composer) && template?.id !== templateKey) {
    throw new Error('所选系统提示词已不可用，请重新选择');
  }
  const systemPrompt = explicitPrompt ?? template?.body;
  if (systemPrompt === undefined) throw new Error('未找到系统提示词');
  const name = parent ? string(args.name, '子会话标题') : optionalString(args.name, '会话名') ?? unnamedSession;
  const created = now();
  return {
    id: randomUUID(), name,
    createdAt: created, updatedAt: created, ...optionalField('parentId', parent?.id), ...(workspaceId !== undefined && { workspaceId }),
    systemPrompt, promptLanguage: locale,
    ...(template ? { template: omitUndefined({ id: template.id, name: template.name, language: template.language, version: template.version }) } : {}),
    permissionMode: args.permissionMode === undefined ? sessionPermissionMode(parent ?? {}) : parsePermissionMode(args.permissionMode),
    ...optionalField('model', parent?.model), queue: [], turns: [],
  };
}

interface Job { controller: AbortController; done: Promise<void> }
interface ModelOutput {
  turnId: string;
  text: string;
  reasoning?: string;
  reasoningDurationMs?: number;
  media?: MediaProgress;
}

type PendingStop = '停用' | '替换';

function publicTurn(turn: Turn): Turn {
  return { ...turn, steps: turn.steps.map(step => {
    if (step.kind !== 'assistant') return step;
    const { continuation, reasoning, tools, ...rest } = step;
    return {
      ...rest, ...optionalField('reasoning', reasoning ?? reasoningFromContinuation(continuation)),
      // Keep the original observation intact for model history and replay.
      tools: tools.map(call => {
        if (!call.completion) return call;
        const { completion, ...original } = call;
        return { ...original, result: completion };
      }),
    };
  }) };
}
function publicSession(value: Session): Session {
  const { queueHistory: _history, ...visible } = value;
  return { ...visible, permissionMode: sessionPermissionMode(value), turns: value.turns.map(publicTurn) };
}
function publicReceipt(value: ReturnType<Sessions['status']>) {
  return { receipt: value.receipt, sessionId: value.session.id, turn: value.turn ? publicTurn(value.turn) : undefined };
}
const reference = (args: Record<string, unknown>) => string(args.session ?? args.id, '会话');

export class Sessions {
  private readonly jobs = new Map<string, Job>();
  private readonly titleJobs = new Map<string, Job>();
  private readonly submittingUsers = new Map<string, number>();
  private readonly held = new Set<string>();
  private readonly stopping = new Map<string, Promise<Session>>();
  private recovering = false;
  private resumedGrowthSession?: string;
  private closing = false;
  readonly streams = new Map<string, ModelOutput>();
  readonly toolStreams = new Map<string, { turnId: string; callId?: string; text: string }>();
  readonly listeners = new Set<() => void>();

  constructor(readonly store: Store, readonly catalog: Pick<Catalog, 'template' | 'templates' | 'variables' | 'saveTemplate' | 'removeTemplate'
    | 'skills' | 'readSkill' | 'readSkillFile' | 'createSkill' | 'editSkill' | 'deleteSkill'
    | 'workspace' | 'selected' | 'refresh' | 'restoreIn'>,
    readonly resources: Pick<Resources, 'get' | 'bytes' | 'create' | 'describe'>,
    readonly toolkit: Pick<ToolKit, 'compactResult' | 'scope' | 'setOutput' | 'register' | 'path'>,
    readonly agent: Pick<Agent, 'request' | 'title' | 'tool'>,
    readonly files: Pick<FileEnvironment, 'statSync' | 'readFileSync'>,
    readonly documentSelection: () => Pick<Documents, 'readReferenceSelection'> | undefined,
    private readonly models: Pick<Models, 'validateSelection' | 'prepareRequest'>,
    private readonly diagnostics: DiagnosticPublisher,
    private readonly diagnosticReader: Pick<DiagnosticReader, 'forRequest'>) {
    toolkit.setOutput((context, _channel, chunk) => {
      const id = context.session.id;
      const prior = this.toolStreams.get(id);
      const text = (prior?.turnId === context.turnId && prior.callId === context.callId ? prior.text : '') + chunk.toString();
      this.toolStreams.set(id, { turnId: context.turnId, ...optionalField('callId', context.callId), text: text.slice(-16_000) });
      this.emit();
    });
    installGenerationTools(this, models, (context, media) => {
      const id = context.session.id;
      if (current(this.live(id))?.id !== context.turnId) return;
      if (!media) this.streams.delete(id);
      else if (!context.signal.aborted) this.streams.set(id, { turnId: context.turnId, text: '', media });
      this.emit();
    }, (context, job) => {
      if (!context.callId || context.signal.aborted) return;
      this.change(context.session.id, context.turnId, (_next, _live, active) => {
        if (context.callIndex === undefined) return;
        const call = toolsIn(active)[context.callIndex];
        if (call && call.id === context.callId && call.state === 'running') call.mediaJob = job;
      });
    });
    installSessionTools(this);
    this.toolkit.register(askUser);
    installGoalTools(this);
    this.installLibraryTools();
  }
  private emit(): void { for (const listener of this.listeners) listener() }
  private diagnosticScope(session: Session, turn: Turn) {
    return { sessionId: session.id, turnId: turn.id, requestId: turnRequestId(turn) };
  }
  private notify(session: Session, turn: Turn, notice: Omit<DiagnosticNotice, 'scope'>): void {
    this.diagnostics.publish({ ...notice, scope: this.diagnosticScope(session, turn) });
  }
  recentDiagnostic(requestId: string) { return this.diagnosticReader.forRequest(requestId) }

  subscribe(listener: () => void): () => void {
    this.listeners.add(listener);
    return () => this.listeners.delete(listener);
  }
  snapshot(includeSessions = true) {
    const { sessions, effects, approvals } = this.store.read();
    return {
      ...(this.resumedGrowthSession ? { resumedGrowthSession: this.resumedGrowthSession } : {}),
      sessions: includeSessions ? sessions.filter(session => !session.goalChecker).map(session => this.view(session, sessions)) : [], effects,
      approvals: approvals ?? [],
      streams: Object.fromEntries([...this.streams].filter(([id]) => !sessions.find(session => session.id === id)?.goalChecker)),
      terminalStreams: Object.fromEntries([...this.toolStreams].filter(([id]) => !sessions.find(session => session.id === id)?.goalChecker)),
    };
  }
  private view(session: Session, sessions = this.store.read().sessions): Session {
    const view = publicSession(session);
    if (!view.turns.some(turn => turn.goalCheck)) return view;
    const checks = new Map<string, Turn>();
    for (const child of sessions) {
      if (child.goalChecker && child.parentId === session.id) for (const turn of child.turns) checks.set(turn.id, turn);
    }
    for (const turn of view.turns) {
      const check = turn.goalCheck;
      if (!check) continue;
      const detail = checks.get(check.turnId);
      if (detail) turn.goalCheck = omitUndefined({ ...check, steps: publicTurn(detail).steps, usage: detail.usage, usageAttempts: detail.usageAttempts });
    }
    return view;
  }
  list(archived = false): Session[] {
    const { sessions } = this.store.read();
    return sessions.filter(item => !item.goalChecker && Boolean(item.archive) === archived).map(item => this.view(item, sessions));
  }
  tree() {
    return this.store.read().sessions.filter(item => !item.archive && !item.goalChecker).map(item => ({
      id: item.id, parentId: item.parentId, name: item.name, workspaceId: item.workspaceId,
      active: item.activeTurnId ?? item.goal?.checkingTurnId, queued: item.queue.length,
      status: item.goal?.checkingTurnId ? 'running' as const : item.turns.at(-1)?.status,
    }));
  }
  show(id: string, archived = false) {
    const value = this.view(this.get(id, archived));
    const references = new Set(value.turns.flatMap(turn => [
      ...resourceReferenceIds(turn.input.references),
      ...turn.steps.flatMap(step => step.kind === 'supplement' ? resourceReferenceIds(step.input.references) : [...mediaIds(step.content), ...step.tools.flatMap(outputResources)]),
      ...(turn.goalCheck?.steps ?? []).flatMap(step => step.kind === 'assistant' ? step.tools.flatMap(outputResources) : []),
    ]));
    return { ...value, resources: [...references].map(reference => this.resources.describe(reference)) };
  }
  context(args: Record<string, unknown>, signal: AbortSignal): ToolContext {
    const reference = args.session ? this.get(string(args.session, '会话')) : undefined;
    const workspace = args.workspace ? this.catalog.workspace(string(args.workspace, '工作区')) : undefined;
    const home = args.homeWorkspace === undefined ? undefined : this.catalog.workspace(string(args.homeWorkspace, '首页工作区'));
    if (reference && home) throw new Error('请选择会话或工作区首页');
    const target: Session = reference ?? {
      id: 'workbench', name: '工作台', ...optionalField('workspaceId', workspace?.id ?? home?.id ?? this.catalog.selected()),
      systemPrompt: '', queue: [], turns: [], createdAt: now(), updatedAt: now(),
    };
    return { session: target, ...optionalField('entry', executionEntry(args.clientEntry)), ...optionalField('homeWorkspaceId', home?.id), turnId: randomUUID(), signal };
  }
  modelForSession(id: string): ModelSelection | undefined { return this.get(id).model }
  setModelForSession(reference: string, selection: ModelSelection): ModelSelection {
    const id = this.get(reference).id;
    return this.store.write(next => { named(next.sessions, id, '会话').model = selection; return selection });
  }
  async setPermissionMode(reference: string, input: unknown): Promise<Session> {
    const mode = parsePermissionMode(input);
    const session = this.get(reference);
    if (session.permissionMode === mode) return session;
    const cancelRunning = mode === 'read-only' || (mode === 'approval' && sessionPermissionMode(session) === 'full');
    const updated = this.store.write(next => {
      const target = named(next.sessions, session.id, '会话');
      target.permissionMode = mode;
      target.updatedAt = now();
      const turn = current(target);
      if (turn?.status === 'waiting' && mode !== 'approval' && !toolsIn(turn).some(pendingGrowth)) {
        for (const call of toolsIn(turn).filter(call => call.state === 'permission')) {
          if (mode === 'read-only') completeCall(call, readOnlyApproval);
          else if (!call.authorization?.once) {
            call.state = 'pending';
            delete call.authorization;
          }
        }
        if (!toolsIn(turn).some(call => call.state === 'permission')) turn.status = 'running';
      }
      return target;
    });
    const active = current(updated);
    if (cancelRunning && active && toolsIn(active).some(call => call.state === 'running' && !call.readOnly)) {
      return this.stop(updated.id, '停用', active.id);
    }
    this.kick(updated.id);
    return updated;
  }
  answerQuestion(args: Record<string, unknown>, signal: AbortSignal) {
    signal.throwIfAborted();
    const sessionId = string(args.sessionId, '会话 ID');
    const batchId = string(args.requestId, '提问 ID');
    // Commit the entire batch and its delivery together. A second client cannot send it again.
    const outcome = this.store.write(next => {
      const session = next.sessions.find(item => item.id === sessionId && !item.archive && !item.goalChecker);
      const origin = session?.turns.find(turn => turn.id === args.turnId);
      const request = origin && toolsIn(origin).find(call => call.question?.id === batchId)?.question;
      if (!session || !origin || !request || request.answers || origin.status === 'stopped' || origin.status === 'stopping'
        || session.replacement || this.stopping.has(sessionId)) throw new Error('此组问题已处理或已失效');
      const active = current(session);
      if (active?.status === 'waiting') throw new Error('请先处理当前会话的授权请求');
      const answers = parseAnswers(request.questions, args.answers);
      request.answers = answers;
      session.updatedAt = now();
      if (!answers.some(Boolean)) return { skipped: true };
      const requestId = randomUUID();
      const rows = request.questions.map(({ question }, i) => ({ question, answer: answers[i] }));
      const english = session.promptLanguage === 'en-US';
      const text = (english ? 'Answers' : '回答') + ' · ' + answers.flatMap(a => a ? [answerText(a)] : []).join(' · ');
      const input: Input = { requestId, questionId: batchId, text, references: [], at: now(), source: { kind: 'user' },
        ...optionalField('entry', turnEntry(origin) === 'peer' ? 'peer' : executionEntry(args.clientEntry) ?? turnEntry(origin)),
        prompt: '[USER ANSWERS]\n' + JSON.stringify({ requestId: batchId, answers: rows }) + '\n[/USER ANSWERS]' };
      const receipt: Receipt = { requestId, sessionId, state: active ? 'supplement' : 'queued', ...optionalField('turnId', active?.id) };
      next.receipts.push(receipt);
      if (active) {
        if (input.entry === 'peer') active.executionEntry = 'peer';
        active.supplements.push(input);
      } else {
        cancelGoalInputs(next, session);
        session.queue.push(input);
      }
      return { receipt, interrupted: active ? undefined : detachGoalCheck(session) };
    });
    if (outcome.interrupted) void this.stop(outcome.interrupted.sessionId, '停用', outcome.interrupted.turnId);
    if (outcome.receipt) this.kick(sessionId);
    return { ok: true, skipped: Boolean(outcome.skipped), receipt: outcome.receipt };
  }
  async resolveApproval(args: Record<string, unknown>, signal: AbortSignal) {
    signal.throwIfAborted();
    const sessionId = string(args.sessionId, '会话 ID');
    const turnId = string(args.turnId, '轮次 ID');
    const callId = string(args.callId, '工具调用 ID');
    const approvalId = optionalString(args.approvalId, '授权请求 ID');
    const decision = args.decision;
    if (decision !== 'allow' && decision !== 'deny') throw new Error('授权决定无效');
    const source = this.store.read().sessions.find(item => item.id === sessionId && !item.archive);
    const turn = source && current(source);
    const pending = turn && toolsIn(turn).filter(call => call.id === callId);
    const call = pending?.find(item => item.state === 'permission');
    const request = call?.authorization;
    if (!source || !turn || turn.id !== turnId || turn.status !== 'waiting' || this.stopping.has(sessionId) || source.replacement ||
      !call || !request || request.decision || (!request.once && sessionPermissionMode(source) !== 'approval') ||
      sessionPermissionMode(source) === 'read-only' ||
      (approvalId === undefined ? pending?.length !== 1 : request.id !== approvalId)) {
      throw new Error('授权请求已变化，请查看最新会话状态');
    }

    const selection = decision === 'allow' && !request.once ? approvalSelection(args) : undefined;
    const pendingCall = (session: Session, active: Turn) => {
      const item = toolsIn(active).find(entry => entry.id === callId && entry.state === 'permission');
      if (!item?.authorization || item.authorization.id !== request.id || item.authorization.decision || active.status !== 'waiting'
        || this.stopping.has(sessionId) || session.archive || session.replacement || sessionPermissionMode(source) !== sessionPermissionMode(session)) {
        throw new Error('授权请求已变化，请查看最新会话状态');
      }
      return { item, recorded: item.authorization };
    };
    if (decision === 'allow') {
      const context: ToolContext = { session: source, ...optionalField('entry', turnEntry(turn)), turnId, callId,
        callIndex: toolsIn(turn).indexOf(call), ...optionalField('binding', call.binding), authorization: request, signal };
      let planned: PreparedTool;
      try { planned = await this.agent.tool(call.name, call.input, context) }
      catch (error) {
        if (!(error instanceof StaleToolError)) throw error;
        this.change(sessionId, turnId, (_next, live, active) => {
          const { item } = pendingCall(live, active);
          completeCall(item, { ok: false, text: error.message });
          active.status = 'running';
        });
        this.kick(sessionId);
        return { ok: true };
      }
      const targets = approvalTargets(planned);
      if (!sameApprovalTargets(request.targets, targets) || Boolean(request.once) !== Boolean(planned.confirmOnce)) {
        this.change(sessionId, turnId, (_next, session, active) => {
          pendingCall(session, active).item.authorization = newAuthorization(targets, planned.confirmOnce);
        });
        throw new Error('操作目标已变化，请确认新的授权请求');
      }
    }
    signal.throwIfAborted();
    const ready = this.change(sessionId, turnId, (next, session, active) => {
      const { item, recorded } = pendingCall(session, active);
      recorded.decision = decision;
      recorded.decidedAt = now();
      if (!selection) {
        if (decision === 'deny') completeCall(item, deniedApproval);
        else item.state = 'pending';
        active.status = 'running';
        return [sessionId];
      }
      recorded.scope = selection.scope;
      recorded.targetKind = selection.target;
      rememberApproval(next, session, item.name, recorded, selection.target, selection.scope);
      return this.wakeApprovedCalls(next);
    });
    for (const id of ready) this.kick(id);
    return { ok: true };
  }
  revokeApproval(id: string, sessionId?: string) {
    return this.store.write(next => {
      const rules = next.approvals ?? [];
      const target = rules.find(rule => rule.id === id);
      if (!target || (sessionId !== undefined && (target.scope !== 'session' || target.sessionId !== sessionId))) {
        throw new Error('找不到授权条目');
      }
      next.approvals = rules.filter(rule => rule.id !== id);
      return { ok: true };
    });
  }
  private wakeApprovedCalls(next: State): string[] {
    const ready: string[] = [];
    for (const session of next.sessions) {
      const turn = current(session);
      if (turn?.status !== 'waiting' || session.archive || session.replacement || this.stopping.has(session.id) ||
        sessionPermissionMode(session) !== 'approval') continue;
      const call = toolsIn(turn).find(item => item.state === 'permission');
      const request = call?.authorization;
      if (!call || !request || request.once || !approved(next, session, call.name, request.targets)) continue;
      call.state = 'pending';
      turn.status = 'running';
      session.updatedAt = now();
      ready.push(session.id);
    }
    return ready;
  }
  observe(request: string, goalId?: string) {
    const original = this.status(request);
    const { session } = original;
    const goal = goalId && session.goal?.id === goalId ? session.goal : undefined;
    // An active goal may be between turns, including during an independent check.
    // Follow the same goal only, even if it gets cleared or replaced by another client.
    const latest = goal && session.turns.findLast(item => item.goalId === goal.id);
    const next = goal?.pendingRequestId ?? (latest ? turnRequestId(latest) : undefined);
    const { receipt, turn } = next && next !== request ? this.status(next) : original;
    const tools = turn ? toolsIn(turn) : [];
    const call = tools.find(tool => tool.state === 'running' || tool.state === 'permission')
      ?? tools.find(tool => tool.state === 'pending');
    // A queued receipt can be blocked by a decision on the preceding turn.
    // Identify the review without transferring tool inputs on every progress poll.
    const active = current(session);
    const review = active && (active === turn ? tools : toolsIn(active)).find(tool =>
      tool.state === 'permission' || tool.state === 'running' && tool.name === 'external_terminal_connect');
    const finished = tools.flatMap((tool, index) => {
      const result = tool.completion ?? tool.result;
      if (tool.state !== 'done' || !result) return [];
      return [{ index, name: tool.name, ok: result.ok, status: result.summary?.status, code: result.summary?.code }];
    });
    const stream = this.streams.get(session.id);
    const thinking = stream && stream.turnId === turn?.id && stream.reasoning && !stream.text && stream.reasoningDurationMs === undefined;
    return { receipt, status: turn?.status, stage: turn?.stage, toolName: call?.name,
      ...(active?.status === 'waiting' && toolsIn(active).some(pendingGrowth) ? { waitingForRestart: true } : {}),
      ...(session.queuePaused && receipt.state === 'queued' && session.queue.some(input =>
        input.requestId === receipt.requestId && queuedUserInput(input)) ? { queuePaused: true } : {}),
      ...(thinking ? { thinking: true } : {}), startedAt: turn?.startedAt, finished,
      ...(review ? { reviewId: review.authorization?.id ?? active.id + ':' + review.id } : {}),
      questionIds: pendingQuestions(session).map(batch => batch.requestId),
      ...(goalId ? { goal: goal ?? null } : {}),
      diagnostic: this.recentDiagnostic(receipt.requestId),
      blocked: active?.status === 'waiting' };
  }
  progress(request: string) {
    const { receipt, session } = this.status(request);
    const output = this.streams.get(session.id);
    const tool = this.toolStreams.get(session.id);
    return { output: output?.turnId === receipt.turnId ? output : undefined, tool: tool?.turnId === receipt.turnId ? tool : undefined };
  }
  receipt(id: string, optional: boolean) {
    if (optional && !receipt(this.store.read(), id)) return null;
    return publicReceipt(this.status(id));
  }

  get(reference: string, archived = false): Session {
    return named(this.store.read().sessions.filter(session => !session.goalChecker && Boolean(session.archive) === archived), reference, '会话');
  }
  private live(id: string): Session {
    const session = this.store.read().sessions.find(item => item.id === id && !item.archive);
    if (!session) throw new Error('会话不存在');
    return session;
  }
  create(args: unknown): Session {
    return this.store.write(next => {
      const session = newSession(record(args), next, (ref, language) => this.catalog.template(ref, language));
      next.sessions.push(session);
      return session;
    });
  }
  rename(reference: string, name: string): Session {
    const id = this.get(reference).id;
    const renamed = this.store.write(next => {
      const session = named(next.sessions, id, '会话');
      session.name = name;
      session.updatedAt = now();
      return session;
    });
    this.titleJobs.get(id)?.controller.abort();
    return renamed;
  }
  associate(reference: string, workspace: string): Session {
    const id = this.get(reference).id;
    return this.store.write(next => {
      const session = named(next.sessions, id, '会话');
      if (!canAssociateWorkspace(session)) {
        throw new Error('此会话当前无法更改工作区关联');
      }
      session.workspaceId = workspaceByReference(next, workspace).id;
      session.updatedAt = now();
      return session;
    });
  }

  async validateReferences(args: unknown, signal = new AbortController().signal) {
    const data = record(args);
    const next = this.store.read();
    const workspace = optionalString(data.workspace, '工作区');
    const context = this.context({ ...data, workspace: workspace ?? data.homeWorkspace ?? next.defaultWorkspace?.id }, signal);
    if (context.homeWorkspaceId && context.homeWorkspaceId !== context.session.workspaceId) throw new Error('首页引用不属于当前工作区');
    const { references } = await resolveInputReferences(this, next, context.session, undefined,
      data.references, signal, false, context.homeWorkspaceId ? context : undefined);
    return references;
  }

  async submit(args: unknown, source: Source = { kind: 'user' }, delegation = false, model?: ModelSelection,
    signal = new AbortController().signal): Promise<Receipt> {
    const data = record(args);
    const requestId = optionalString(data.requestId, '请求 ID') ?? randomUUID();
    const submissionId = optionalString(data.submissionId, '草稿提交标识');
    const existing = receipt(this.store.read(), requestId);
    if (existing) return existing;
    if (!model && source.kind === 'user' && data.model !== undefined) model = this.models.validateSelection(data.model);
    if (data.text !== undefined && typeof data.text !== 'string') throw new Error('消息正文必须是文本');
    const text = typeof data.text === 'string' ? data.text : '';
    const reference = optionalString(data.session, '会话');
    const mode = data.mode ?? 'send';
    if (!['send', 'steer', 'replace'].includes(String(mode))) throw new Error('未知发送方式');
    const directive = data.directive;
    if (directive !== undefined && (directive !== 'goal' || source.kind !== 'user' || mode !== 'send' || !text.trim())) {
      throw new Error('设置目标需要用新消息发送非空的目标正文');
    }
    if (mode !== 'send' && !reference) throw new Error('需要指定已有会话');
    const selectTarget = (next: State) => {
      const sender = source.kind === 'session' && next.sessions.find(item => item.id === source.sessionId && !item.archive);
      const originating = sender ? current(sender) : undefined;
      if (source.kind === 'session' && (!sender || sender.parentId || !originating || originating.id !== source.turnId || originating.status !== 'running')) {
        throw new Error('只有正在执行的普通会话可以发起协作或子任务');
      }
      const session = reference ? named(next.sessions.filter(entry => !entry.archive && !entry.goalChecker), reference, '会话') : undefined;
      if (directive && session?.goal) throw new Error('当前会话已有目标，请编辑或先清除已有目标');
      return { session, sender: sender || undefined, originating };
    };
    const initial = this.store.read();
    const selected = selectTarget(initial);
    const created = selected.session ? undefined
      : newSession(selected.sender ? { ...data, language: selected.sender.promptLanguage } : data, initial,
        (ref, language) => this.catalog.template(ref, language), delegation ? selected.sender : undefined);
    const target = selected.session ?? created;
    if (!target) throw new Error('找不到目标会话');
    const pendingUser = source.kind === 'user' && selected.session?.id;
    if (pendingUser) this.submittingUsers.set(pendingUser, (this.submittingUsers.get(pendingUser) ?? 0) + 1);
    try {
      // Only the first user message can carry selections from its own workspace home.
      // Validate them as their original editor owner before the new turn exists.
      let home: ToolContext | undefined;
      if (data.homeWorkspace !== undefined) {
        if (!created || source.kind !== 'user') throw new Error('仅新会话的首条用户消息可以使用首页引用');
        home = this.context({ homeWorkspace: data.homeWorkspace }, signal);
        if (home.homeWorkspaceId !== target.workspaceId) throw new Error('首页引用不属于当前工作区');
      }
      const { references, contents } = await resolveInputReferences(this, initial, target, selected.sender,
        data.references, signal, true, home);
      signal.throwIfAborted();
      const repeated = receipt(this.store.read(), requestId);
      if (repeated) return repeated;
      const outcome = this.store.write(next => {
        const { session: live, sender, originating } = selectTarget(next);
        const session = live ?? created;
        if (!session || session.id !== target.id || session.workspaceId !== target.workspaceId || sender?.workspaceId !== selected.sender?.workspaceId) {
          throw new Error('会话工作区已变化，请重新发送');
        }
        for (const item of references) if (item.kind === 'document') {
          const document = next.documents?.find(entry => entry.id === item.documentId);
          if (document?.revision !== item.revision) throw new Error('文档选区已变化，请重新选择：' + (item.name ?? item.documentId));
        }
        if (delegation && (!sender || session.parentId !== sender.id || !originating)) throw new Error('目标必须是自己的直属子会话');
        if (source.kind === 'session' && !delegation && session.parentId) throw new Error('平级协作的目标必须是普通会话');
        if (directive && session.parentId) throw new Error('目标只能在主会话中设置');
        if (!text.trim() && !references.length) throw new Error('需要消息正文或引用');
        const nameFromFirstInput = mode === 'send' && !session.parentId && session.name === unnamedSession
          && !session.turns.length && !session.queue.length && !next.receipts.some(item => item.sessionId === session.id);
        const titleSelection = nameFromFirstInput ? model ?? selectedModel(next, session.model) : undefined;
        const input: Input = { requestId, text, references, referenceText: contents, at: now(), source, ...optionalField('model', model ?? titleSelection),
          ...(directive !== undefined && { directive }),
          ...optionalField('entry', source.kind === 'user' ? executionEntry(data.clientEntry) : originating && turnEntry(originating)),
          prompt: userPrompt({ text, references, referenceText: contents, source }) };
        const titleText = text.trim() || references.map(referenceLabel).join('\n');
        if (nameFromFirstInput) session.name = firstTitle(titleText);
        if (!reference) next.sessions.push(session);
        session.updatedAt = now();
        const queued: Receipt = { sessionId: session.id, requestId, ...(submissionId !== undefined && { submissionId }), state: 'queued' };
        const turn = current(session);
        if (source.kind === 'user' && !directive && mode !== 'replace' &&
          (turn || session.queuePaused || session.queue.length || session.replacement || data.queueOnly)) {
          input.pendingId = queued.pendingId = nextHandle(session, mode === 'steer');
        }
        if (turn?.status === 'waiting' && mode !== 'replace' && !(source.kind === 'session' && mode === 'send')) {
          if (toolsIn(turn).some(pendingGrowth)) throw new Error('扩展变更已保存，重启运行端后继续。也可以停止当前轮次。');
          throw new Error('请先处理当前会话的授权请求');
        }
        if (mode === 'steer') {
          if (!turn || data.turnId !== turn.id || turn.status !== 'running' || session.replacement) {
            throw new Error('目标轮次已变化或正在停止');
          }
          if (input.entry === 'peer') turn.executionEntry = 'peer';
          turn.supplements.push(input);
          queued.state = 'supplement';
          queued.turnId = turn.id;
        } else if (mode === 'replace') {
          const target = lastUser(session);
          if (!target) throw new Error('没有可替换的开轮用户消息');
          if (target.input.directive === 'goal') throw new Error('目标消息不可替换，请在目标栏中编辑当前目标');
          if (session.replacement) throw new Error('此会话已有待提交的替换');
          if (data.expectedTurnId !== undefined && (data.expectedTurnId !== target.id || data.expectedInputId !== target.input.requestId)) {
            throw new Error('复制来源已经变化，草稿仍可编辑');
          }
          session.replacement = { targetTurnId: target.id, input };
        } else {
          if (source.kind === 'user') cancelGoalInputs(next, session);
          if (directive === 'goal') {
            session.goal = reserveGoal(input);
            queued.goalId = session.goal.id;
          }
          session.queue.push(input);
        }
        if (model) session.model = model;
        next.receipts.push(queued);
        if (data.composer !== undefined) {
          const submitted = record(data.composer);
          setOptionalField(next, 'workbench', next.workbench?.filter(draft => draft.kind !== 'composer'
            || draft.key !== submitted.key || draft.revision !== submitted.revision
            || draft.sessionId !== (reference ? session.id : undefined) || draft.workspaceId !== session.workspaceId));
        }
        if (data.commandDraft !== undefined) {
          const submitted = record(data.commandDraft);
          const target = reference ? session.id : optionalString(data.workspace, '工作区') ? 'workspace:' + session.workspaceId : 'new';
          next.drafts = next.drafts.filter(draft => draft.kind !== 'message' || draft.target !== target || draft.slot !== submitted.slot
            || draft.version !== submitted.version || draft.submission?.requestId !== requestId);
        }
        if (delegation && originating) originating.children.push({ sessionId: session.id, requestId });
        const interrupted = source.kind === 'user' ? detachGoalCheck(session) : undefined;
        return { receipt: queued, interrupted, title: titleSelection
          ? { selection: titleSelection, requestId, fallback: session.name, text: Array.from(titleText).slice(0, 2000).join('') } : undefined };
      });
      const session = this.get(outcome.receipt.sessionId);
      if (outcome.interrupted) void this.stop(outcome.interrupted.sessionId, '停用', outcome.interrupted.turnId);
      if (mode === 'replace' && session.activeTurnId === session.replacement?.targetTurnId) {
        void this.stop(session.id, '替换');
      } else {
        this.kick(session.id);
      }
      if (outcome.title) this.summarizeTitle(session.id, outcome.title);
      return outcome.receipt;
    } finally {
      if (pendingUser) {
        const count = this.submittingUsers.get(pendingUser) ?? 1;
        if (count > 1) this.submittingUsers.set(pendingUser, count - 1);
        else {
          this.submittingUsers.delete(pendingUser);
          this.finishDeferredGoalCheck(pendingUser);
        }
        this.kick(pendingUser);
      }
    }
  }

  retry(args: Record<string, unknown>, signal: AbortSignal): Receipt {
    const sessionId = this.get(reference(args)).id;
    const turnId = string(args.turnId, '轮次 ID');
    const requestId = string(args.requestId, '请求 ID');
    signal.throwIfAborted();
    const accepted = receipt(this.store.read(), requestId);
    if (accepted) {
      if (accepted.sessionId !== sessionId || accepted.turnId !== turnId) throw new Error('请求 ID 已用于其他操作');
      return accepted;
    }
    const session = this.get(sessionId);
    const previous = resumableTurn(session);
    if (previous?.id !== turnId || this.stopping.has(sessionId)) throw new Error('轮次已变化，无法继续生成');
    const selection = args.model === undefined ? undefined : this.models.validateSelection(args.model);
    const outcome = this.store.write(next => {
      const live = named(next.sessions, sessionId, '会话');
      const turn = resumableTurn(live);
      if (turn?.id !== turnId) throw new Error('轮次已变化，无法继续生成');
      const model = selection ?? selectedModel(next, live.model);
      if (!model) throw new DiagnosticError('model-configuration', '请先选择可用模型');
      for (const step of turn.steps) {
        if (step.kind === 'assistant' && step.continuation && turn.model) step.continuationModel ??= turn.model;
      }
      turn.model = model;
      if (selection) live.model = selection;
      turn.status = 'running';
      delete turn.failureCode;
      delete turn.interruptedText;
      turn.retryRequestId = requestId;
      setOptionalField(turn, 'executionEntry', turnEntry(turn) === 'peer' ? 'peer' : executionEntry(args.clientEntry) ?? turnEntry(turn));
      if (live.goal && live.goal.id === turn.goalId && (live.goal.blockedTurnId === turn.id ||
        live.goal.status === 'blocked' && live.goal.reason === mainTurnFailure(live))) activateGoal(live);
      delete turn.endedAt;
      live.activeTurnId = turn.id;
      live.updatedAt = now();
      const resumed: Receipt = { sessionId, turnId, requestId, state: 'active' };
      next.receipts.push(resumed);
      return resumed;
    });
    this.diagnostics.clear(this.diagnosticScope(session, previous));
    this.kick(sessionId);
    return outcome;
  }

  private summarizeTitle(id: string, { selection, requestId, fallback, text }: {
    selection: ModelSelection; requestId: string; fallback: string; text: string;
  }): void {
    if (this.closing || this.titleJobs.has(id)) return;
    const controller = new AbortController();
    const timeout = AbortSignal.timeout(titleTimeoutMs);
    const signal = AbortSignal.any([controller.signal, timeout]);
    const currentTitle = () => this.store.read().sessions.find(item => item.id === id && !item.archive && item.name === fallback);
    const done = Promise.resolve().then(() => {
      signal.throwIfAborted();
      return this.agent.title(text, selection, titleLimits, signal);
    }).then(reply => {
      signal.throwIfAborted();
      const session = currentTitle();
      if (!session) return;
      const name = modelTitle(reply);
      if (!name) throw new DiagnosticError('title-empty', session.promptLanguage === 'en-US'
        ? 'The model returned no usable title.' : '模型未返回可用标题。');
      if (name === fallback) return;
      this.store.write(next => { named(next.sessions, id, '会话').name = name });
    }).catch((error: unknown) => {
      if (this.closing || controller.signal.aborted) return;
      const session = currentTitle();
      if (!session) return;
      const turnId = session.turns.find(turn => turn.input.requestId === requestId)?.id;
      const english = session.promptLanguage === 'en-US';
      const prefix = english ? 'Automatic title generation failed.' : '自动生成标题失败。';
      const reason = timeout.aborted ? (english ? 'The title request timed out.' : '标题请求超时。') : diagnosticMessage(error);
      this.diagnostics.publish({ scope: { sessionId: id, ...(turnId !== undefined && { turnId }) }, level: 'warning', code: 'session-title-failed', message: prefix + ' ' + reason });
    }).finally(() => { this.titleJobs.delete(id) });
    this.titleJobs.set(id, { controller, done });
  }

  private change<T>(sessionId: string, turnId: string, update: (next: State, session: Session, turn: Turn) => T): T {
    return this.store.write(next => {
      const session = next.sessions.find(entry => entry.id === sessionId);
      const turn = session ? current(session) : undefined;
      if (!session || !turn || turn.id !== turnId) throw new Error('轮次已变化');
      session.updatedAt = now();
      return update(next, session, turn);
    });
  }

  private startTurn(sessionId: string): Turn | undefined {
    const snapshot = this.live(sessionId);
    if (snapshot.activeTurnId || (!snapshot.replacement && nextInputIndex(snapshot) < 0)) return current(snapshot);
    return this.store.write(next => {
      const session = named(next.sessions, sessionId, '会话');
      let input: Input;
      if (session.replacement) {
        const replacing = session.replacement;
        const index = session.turns.findIndex(turn => turn.id === replacing.targetTurnId);
        if (index < 0) throw new Error('替换目标不存在');
        input = replacing.input;
        session.turns.splice(index, 1);
        delete session.replacement;
      } else input = itemAt(session.queue.splice(nextInputIndex(session), 1), 0);
      if (session.goal?.pendingRequestId === input.requestId) delete session.goal.pendingRequestId;
      if (input.source.kind === 'user' && session.goal?.status === 'blocked') activateGoal(session);
      if (session.workspaceId === undefined && session.parentId) {
        setOptionalField(session, 'workspaceId', next.sessions.find(entry => entry.id === session.parentId)?.workspaceId);
      }
      const turn = freshTurn(session, input, next);
      if (session.goal?.status === 'active' && !session.goal.pendingRequestId) {
        turn.goalId = session.goal.id;
        turn.goalRevisionAtStart = session.goal.revision ?? 0;
      }
      session.activeTurnId = turn.id;
      session.turns.push(turn);
      setReceipt(next, input.requestId, 'active', turn.id);
      session.updatedAt = now();
      return turn;
    });
  }

  async recover(growths: readonly { id: string; evidence: string }[]): Promise<void> {
    this.recovering = true;
    try { await this.recoverActiveTurns(growths) } finally { this.recovering = false }
    for (const session of this.store.read().sessions) this.kick(session.id);
  }
  private async recoverActiveTurns(growths: readonly { id: string; evidence: string }[]): Promise<void> {
    this.catalog.refresh();
    if (this.store.read().sessions.some(session => session.turns.some(turn => toolsIn(turn).some(pendingTerminalId)))) {
      this.store.write(next => { for (const session of next.sessions) recoverTerminalCalls(session) });
    }
    const stopping: Promise<Session>[] = [];
    for (const session of this.store.read().sessions) {
      const turn = current(session);
      if (!turn || session.archive || this.jobs.has(session.id)) continue;
      if (turn.status === 'stopping' || session.replacement?.targetTurnId === turn.id) {
        stopping.push(this.stop(session.id, session.replacement ? '替换' : '停用'));
        continue;
      }
      if (turn.pendingMedia && turn.stage === 'model') {
        this.change(session.id, turn.id, (next, live, active) => {
          active.steps.push({ kind: 'assistant', text: '媒体生成已中断，结果未知。为避免重复计费未自动重试。', tools: [] });
          this.finish(next, live, active, 'failed');
        });
        continue;
      }
      const calls = toolsIn(turn);
      if (turn.status !== 'waiting' && calls.every(call => call.state === 'done' || call.state === 'pending')) continue;
      this.change(session.id, turn.id, (next, live, active) => {
        let unknown: ToolResult | undefined;
        let waiting = false;
        for (const call of toolsIn(active)) {
          // The install was committed before suspension. Resume at the next tool or model
          // step, even after a manual restart. Never replay an installation on recovery.
          const expected = pendingGrowth(call);
          if (expected) {
            this.resumedGrowthSession ??= live.id;
            const loaded = growths.find(item => item.id === expected.id)?.evidence;
            const ok = loaded === expected.evidence;
            call.result = { ok, value: { ...expected, live: loaded }, text: expected.id + (ok
              ? ' 已在重启后加载，摘要已核对。请继续验证功能。'
              : ' 重启后未加载所选版本，请先用 growth_status 核对状态和错误，不要自行重新安装。') };
            continue;
          }
          const request = call.authorization;
          if (call.state === 'permission') {
            const mode = sessionPermissionMode(live);
            if (!request) completeCall(call, interruptedTurn);
            else if (mode === 'read-only') completeCall(call, readOnlyApproval);
            else if (!request.once && (mode === 'full' || approved(next, live, call.name, request.targets))) call.state = 'pending';
            else waiting = true;
          } else if (call.state === 'uncertain') {
            unknown = unknownEffect(next, live, active, call, call.uncertainty ?? 'interrupted');
          } else if (call.state === 'running') {
            if (call.readOnly || (call.mediaJob && (call.name === 'image_generate' || call.name === 'audio_generate'))) {
              call.state = 'pending';
              delete call.readOnly;
            }
            else unknown = unknownEffect(next, live, active, call, 'interrupted');
          }
        }
        if (unknown) {
          for (const call of toolsIn(active)) if (call.state !== 'done') completeCall(call, interruptedTurn);
          this.finish(next, live, active, 'failed');
        } else active.status = waiting ? 'waiting' : 'running';
      });
    }
    await Promise.all(stopping);
  }

  private goalCandidate(session: Session, sessions = this.store.read().sessions): Turn | undefined {
    const { goal } = session;
    const turn = session.turns.at(-1);
    if (!goal || goal.status !== 'active' || goal.pendingRequestId || goal.checkingTurnId || session.activeTurnId || session.queue.length || session.replacement ||
      this.submittingUsers.has(session.id) ||
      turn?.status !== 'complete' || turn.goalId !== goal.id || turn.goalCheck) return;
    const checker = sessions.find(item => item.id === goal.checkSessionId);
    if (checker?.activeTurnId || checker && this.jobs.has(checker.id)) return;
    return turn;
  }

  private startGoalCheck(id: string): void {
    const checkerId = this.store.write(next => {
      const parent = named(next.sessions, id, '会话');
      const turn = this.goalCandidate(parent, next.sessions);
      const goal = parent.goal;
      if (!turn || !goal || parent.archive) return;
      let checker = next.sessions.find(item => item.id === goal.checkSessionId);
      if (!checker) {
        const instant = now();
        checker = { id: randomUUID(), parentId: parent.id, goalChecker: goal.id, ...optionalField('workspaceId', parent.workspaceId),
          name: parent.promptLanguage === 'en-US' ? 'Goal check' : '目标检查', createdAt: instant, updatedAt: instant,
          systemPrompt: goalPrompt(parent), ...optionalField('promptLanguage', parent.promptLanguage), permissionMode: 'read-only', queue: [], turns: [] };
        next.sessions.push(checker);
        goal.checkSessionId = checker.id;
      }
      // Existing hidden sessions may predate the current verification rules.
      checker.systemPrompt = goalPrompt(parent);
      const input = goalInput(randomUUID(), goalCheckMessage(parent, turn, goal.objective),
        { kind: 'goal-check', sessionId: parent.id, turnId: turn.id }, turnEntry(turn));
      setOptionalField(input, 'model', turn.model);
      const check = freshTurn(checker, input, next);
      checker.activeTurnId = check.id;
      checker.turns.push(check);
      checker.updatedAt = now();
      turn.goalCheck = { sessionId: checker.id, turnId: check.id, goalRevision: goal.revision ?? 0, status: 'running' };
      goal.checkingTurnId = turn.id;
      return checker.id;
    });
    if (checkerId) this.kick(checkerId);
  }

  private queueGoal(next: State, session: Session, gaps: string[], turn?: Turn): void {
    if (!session.goal) throw new Error('会话没有目标');
    const input = goalInput(randomUUID(), goalContinuation(session, session.goal.objective, gaps), { kind: 'goal', ...optionalField('turnId', turn?.id) },
      turn && turnEntry(turn));
    session.queue.push(input);
    next.receipts.push({ sessionId: session.id, requestId: input.requestId, state: 'queued' });
  }

  private finishGoalCheck(next: State, checker: Session, checkTurn: Turn, state: 'complete' | 'failed' | 'stopped'): void {
    const parent = next.sessions.find(item => item.id === checker.parentId);
    const turn = parent?.turns.find(item => item.id === checkTurn.input.source.turnId);
    const check = turn?.goalCheck;
    if (!parent || !turn || !check || check.turnId !== checkTurn.id) return;
    const goal = parent.goal;
    const isCurrent = goal && goal.id === checker.goalChecker && goal.checkingTurnId === turn.id
      && (check.goalRevision ?? 0) === (goal.revision ?? 0);
    if (isCurrent && this.submittingUsers.has(parent.id)) return;
    if (isCurrent) delete goal.checkingTurnId;
    if (!isCurrent || goal.status !== 'active' || parent.archive || parent.activeTurnId ||
      parent.queue.length || parent.replacement || parent.turns.at(-1)?.id !== turn.id) {
      check.status = 'stopped';
      return;
    }
    parent.updatedAt = now();
    check.status = state;
    const call = toolsIn(checkTurn).find(item => item.name === 'goal_check_result' && item.result?.ok);
    const value = call?.result?.value;
    const result = isGoalCheckResult(value) ? value : undefined;
    if (state === 'stopped') {
      goal.status = 'paused';
    } else if (!result || state === 'failed') {
      check.status = 'failed';
      goal.status = 'paused';
      goal.reason = parent.promptLanguage === 'en-US' ? 'The check ended without a result.' : '目标检查未能提交结论。';
    } else {
      if (result.skipped?.length) goal.skipped = mergeSkipped(goal.skipped, result.skipped);
      check.result = result;
      if (result.outcome === 'continue') {
        this.queueGoal(next, parent, result.gaps, turn);
      } else {
        goal.status = result.outcome;
        if (goal.skipped?.length) check.result = { ...result, skipped: goal.skipped };
        if (goal.status === 'blocked') goal.reason = goal.skipped?.map(entry => entry.item + ' · ' + entry.reason).join('\n') || result.gaps.join('\n');
      }
    }
  }

  private finishDeferredGoalCheck(id: string): void {
    const sessions = this.store.read().sessions;
    const parent = sessions.find(item => item.id === id);
    const check = parent && currentCheck(parent);
    if (check?.status !== 'running') return;
    const checker = sessions.find(item => item.id === check.sessionId);
    const turn = checker?.turns.find(item => item.id === check.turnId);
    if (!checker || !turn || !['complete', 'failed', 'stopped'].includes(turn.status)) return;
    this.store.write(next => {
      const live = named(next.sessions, checker.id, '目标检查');
      const finished = live.turns.find(item => item.id === turn.id);
      if (finished?.status === 'complete' || finished?.status === 'failed' || finished?.status === 'stopped') {
        this.finishGoalCheck(next, live, finished, finished.status);
      }
    });
  }

  async editGoal(reference: string, args: Record<string, unknown>): Promise<Session> {
    const id = this.get(reference).id;
    const objective = string(args.text, '目标正文').trim();
    const goalId = string(args.goalId, '目标 ID');
    const check = this.store.write(next => {
      const session = named(next.sessions, id, '会话');
      const { goal } = session;
      if (!goal || goal.id !== goalId || (goal.revision ?? 0) !== args.revision) {
        throw new Error('目标已变化，请重新查看后编辑');
      }
      if (goal.objective === objective) return;
      goal.objective = objective;
      goal.revision = (goal.revision ?? 0) + 1;
      session.updatedAt = now();
      if (goal.pendingRequestId) {
        const pending = session.queue.find(input => input.requestId === goal.pendingRequestId);
        if (!pending) throw new Error('待执行的目标消息不存在');
        if (args.clientEntry === 'peer') pending.entry = 'peer';
        pending.text = objective;
        pending.prompt = userPrompt(pending);
        return;
      }
      const last = session.turns.at(-1);
      if (args.clientEntry === 'peer' && last) last.executionEntry = 'peer';
      const checking = detachGoalCheck(session);
      cancelGoalInputs(next, session);
      delete goal.skipped;
      delete goal.reason;
      delete goal.blockedTurnId;
      if (goal.status === 'paused') return;
      activateGoal(session);
      if (checking && last?.goalCheck === checking) {
        // Recheck the same turn. The detached checker can no longer publish a verdict.
        delete last.goalCheck;
      } else if (current(session)?.goalId !== goal.id && !session.queue.length && !session.replacement) {
        this.queueGoal(next, session, [], last);
      }
      return checking;
    });
    if (check) await this.stop(check.sessionId, '停用', check.turnId);
    this.kick(id);
    return this.view(this.get(id));
  }

  async controlGoal(reference: string, action: 'pause' | 'resume' | 'clear', expectedId?: string, signal?: AbortSignal, peer = false): Promise<Session> {
    const source = this.get(reference);
    const sessionId = source.id;
    if (expectedId && expectedId !== source.goal?.id) return this.view(source);
    const stopping = this.stopping.get(sessionId);
    if (action === 'resume' && stopping && source.goal) {
      // Another client can resume while pause is still stopping the main turn.
      await stopping;
      return this.controlGoal(sessionId, action, source.goal.id, signal, peer);
    }
    if (action === 'resume' && source.goal?.blockedTurnId && source.goal.blockedTurnId === resumableTurn(source)?.id) {
      this.retry({ session: sessionId, turnId: source.goal.blockedTurnId, requestId: randomUUID(), clientEntry: peer ? 'peer' : undefined }, signal ?? new AbortController().signal);
      return this.view(this.get(sessionId));
    }
    const stopped = this.store.write(next => {
      const session = named(next.sessions, sessionId, '会话');
      const { goal } = session;
      if (!goal) return;
      if (action === 'resume') {
        if (goal.status !== 'paused' && goal.status !== 'blocked') return;
        const blocked = goal.status === 'blocked';
        activateGoal(session);
        const last = session.turns.at(-1);
        if (peer && last) last.executionEntry = 'peer';
        if (!session.queue.length && !session.replacement) {
          if (blocked && last?.goalId === goal.id && last.goalCheck?.result?.outcome === 'blocked') {
            this.queueGoal(next, session, [session.promptLanguage === 'en-US'
              ? 'Re-evaluate the previously blocked requirements and continue all available work.'
              : '重新核实此前无法完成的事项，继续推进能做的工作。'], last);
          } else if (last?.goalId === goal.id && last.status === 'complete') delete last.goalCheck;
          else if (current(session)?.goalId !== goal.id) this.queueGoal(next, session, [], last);
        }
        return;
      }
      const turn = current(session);
      if (action === 'pause' && goal.status !== 'active' && (!turn || goal.blockedTurnId !== turn.id)) return;
      const check = detachGoalCheck(session);
      if (action === 'clear') delete session.goal;
      else goal.status = 'paused';
      cancelGoalInputs(next, session, action === 'clear' ? goal.pendingRequestId : undefined);
      return { check, turnId: turn?.goalId === goal.id ? turn.id : undefined };
    });
    if (stopped?.check) await this.stop(stopped.check.sessionId, '停用', stopped.check.turnId);
    if (stopped?.turnId) await this.stop(sessionId, '停用', stopped.turnId);
    this.kick(sessionId);
    return this.view(this.get(sessionId));
  }
  setGoal(args: Record<string, unknown>, signal: AbortSignal): Promise<Receipt> {
    const model = args.model === undefined ? undefined : this.models.validateSelection(args.model);
    return this.submit({ ...args, directive: 'goal', mode: 'send' }, undefined, false, model, signal);
  }

  async stopSession(reference: string, turnId?: string, pauseQueue = false): Promise<Session> {
    const session = this.get(reference);
    if (turnId && turnId !== session.activeTurnId && turnId !== session.goal?.checkingTurnId) return session;
    if (pauseQueue && session.queue.some(queuedUserInput)) {
      this.store.write(next => { named(next.sessions, session.id, '会话').queuePaused = true });
    }
    if ((session.goal?.status === 'active' && !session.goal.pendingRequestId) ||
      (session.goal?.blockedTurnId && session.goal.blockedTurnId === session.activeTurnId)) {
      await this.controlGoal(session.id, 'pause');
    }
    return session.activeTurnId ? this.stop(session.id, '停用', session.activeTurnId) : this.get(session.id);
  }

  private runnable(id: string): boolean {
    if (this.closing || this.recovering || this.held.has(id) || this.stopping.has(id)) return false;
    const session = this.store.read().sessions.find(entry => entry.id === id);
    if (!session || session.archive) return false;
    const turn = current(session);
    if (turn) return turn.status === 'running';
    const input = session.queue[nextInputIndex(session)];
    if (input?.source.kind === 'goal' && this.submittingUsers.has(id)) return false;
    return Boolean(input || session.replacement || this.goalCandidate(session));
  }
  kick(id: string): void {
    if (this.jobs.has(id) || !this.runnable(id)) return;
    const controller = new AbortController();
    const done = Promise.resolve()
      .then(() => this.run(id, controller.signal))
      .catch((error: unknown) => {
        if (this.closing) return;
        const session = this.store.read().sessions.find(entry => entry.id === id);
        const turn = session ? current(session) : undefined;
        if (!session || !turn) return;
        if (turn.status === 'stopping') this.finalizeStop(id, turn.id);
        else {
          const code = error instanceof DiagnosticError ? error.code : 'round-failed';
          this.change(id, turn.id, (next, live, active) => {
            // Retain only known categories. Raw provider messages belong to live diagnostics.
            if (code === 'model-configuration' || code === 'model-network' || code === 'model-timeout'
              || code === 'model-rate-limit' || code === 'model-http' || code === 'system-prompt') active.failureCode = code;
            this.finish(next, live, active, 'failed');
          });
          this.diagnostics.clear(this.diagnosticScope(session, turn), 'model-retrying');
          this.notify(session, turn, { level: 'error', code, message: diagnosticMessage(error),
            ...optionalField('action', code === 'model-configuration' ? 'configure-model'
              : turn.stage === 'model' ? 'retry-generation' : undefined) });
        }
      })
      .finally(() => {
        this.jobs.delete(id);
        this.streams.delete(id);
        this.toolStreams.delete(id);
        this.emit();
        this.kick(id);
        const checker = this.store.read().sessions.find(item => item.id === id && item.goalChecker);
        if (checker?.parentId) this.kick(checker.parentId);
      });
    this.jobs.set(id, { controller, done });
  }

  private async run(id: string, signal: AbortSignal): Promise<void> {
    const started = this.startTurn(id);
    if (!started) { this.startGoalCheck(id); return }
    const turnId = started.id;
    for (;;) {
      signal.throwIfAborted();
      const session = this.live(id);
      const turn = current(session);
      if (!turn || turn.id !== turnId || turn.status !== 'running') return;
      if (turn.stage === 'model') await this.requestModel(session, turn, signal);
      else if (!await this.executeTools(session, turn, signal)) return;
    }
  }

  private async requestModel(session: Session, turn: Turn, signal: AbortSignal): Promise<void> {
    const selection = turn.model;
    if (!selection) throw new DiagnosticError('model-configuration', '请先选择可用模型');
    if (turn.supplements.length) {
      this.change(session.id, turn.id, (next, _live, active) => {
        for (const input of active.supplements.splice(0)) {
          active.steps.push({ kind: 'supplement', input });
          setReceipt(next, input.requestId, 'applied', active.id);
        }
      });
    }
    const stream: ModelOutput = { turnId: turn.id, text: '' };
    let reasoningStartedAt: number | undefined;
    const finishReasoning = () => {
      if (reasoningStartedAt === undefined) return;
      stream.reasoningDurationMs = Math.round(performance.now() - reasoningStartedAt);
      reasoningStartedAt = undefined;
    };
    const reply = await this.agent.request(() => this.live(session.id), selection, signal, context => {
      stream.text = '';
      delete stream.reasoning;
      reasoningStartedAt = undefined;
      delete stream.reasoningDurationMs;
      this.streams.set(session.id, stream);
      this.change(session.id, turn.id, (_next, live, active) => {
        live.summaries = context.summaries;
        active.estimate = context.estimate;
        active.inputBudget = context.inputBudget;
      });
      for (const warning of context.warnings) this.notify(session, turn, warning);
    }, {
      onImage: image => {
        if (signal.aborted || this.streams.get(session.id) !== stream) return;
        finishReasoning();
        const [block] = saveBlocks(this, { sessionId: session.id, ...optionalField('workspaceId', session.workspaceId) }, [image]);
        if (!block || block.type !== 'image') return;
        this.change(session.id, turn.id, (_next, _live, active) => {
          (active.receivedMedia ??= []).push({ offset: stream.text.length, block });
        });
      },
      onMedia: media => {
        if (signal.aborted || this.streams.get(session.id) !== stream) return;
        if (!stream.media) this.change(session.id, turn.id, (_next, _live, active) => { active.pendingMedia = media.type });
        stream.media = omitUndefined({ ...media, preview: media.preview ?? (media.type === stream.media?.type ? stream.media.preview : undefined) });
        this.emit();
      },
      onDelta: delta => {
        if (signal.aborted || !delta) return;
        finishReasoning();
        stream.text += delta;
        this.emit();
      },
      onReasoning: reasoning => {
        if (signal.aborted) return;
        if (reasoning && !stream.reasoning && !stream.text) reasoningStartedAt = performance.now();
        stream.reasoning = reasoning;
        this.emit();
      },
    }, (code, delayMs) => {
      finishReasoning();
      const reason = code === 'model-rate-limit' ? '模型服务限流' : code === 'model-timeout' ? '模型响应超时'
        : code === 'model-network' ? '模型连接中断' : '模型请求中断';
      const wait = delayMs && delayMs >= 1000 ? '（等待 ' + Math.ceil(delayMs / 1000) + ' 秒）' : '';
      this.notify(session, turn, { code: 'model-retrying', message: reason + '，正在重试' + wait + '。', level: 'info', untilCleared: true });
    },
    attempt => this.recordUsage(session.id, turn.id, attempt)).finally(finishReasoning);
    signal.throwIfAborted();
    if (!reply.text && !reply.content?.length && !reply.calls.length) throw new Error('模型未返回文本、媒体或工具调用');
    const received = current(this.live(session.id))?.receivedMedia?.map(entry => entry.block) ?? [];
    const content = reply.content && saveBlocks(this, { sessionId: session.id, ...optionalField('workspaceId', session.workspaceId) }, reply.content, received);
    if (received.length) content?.push(...received);
    this.diagnostics.clear(this.diagnosticScope(session, turn), 'model-retrying');
    this.streams.delete(session.id);
    this.change(session.id, turn.id, (next, live, active) => {
      delete active.pendingMedia;
      delete active.receivedMedia;
      const step: AssistantStep = {
        kind: 'assistant', ...(content !== undefined && { content }), text: content?.flatMap(b => b.type === 'text' ? [b.text] : []).join('') ?? reply.text, ...optionalField('reasoning', reply.reasoning),
        ...optionalField('reasoningDurationMs', stream.reasoningDurationMs), ...optionalField('continuation', reply.continuation),
        ...(reply.continuation ? { continuationModel: selection } : {}),
        tools: reply.calls.map(call => ({ ...call, state: 'pending' })),
      };
      active.steps.push(step);
      if (step.tools.length) active.stage = 'tools';
      else if (!active.supplements.length) this.finish(next, live, active, 'complete');
    });
  }

  private recordUsage(sessionId: string, turnId: string, attempt: ModelUsageAttempt): void {
    const find = (state: State) => state.sessions.find(session => session.id === sessionId)?.turns.find(turn => turn.id === turnId);
    const existing = find(this.store.read());
    if (!existing || existing.usageAttempts?.some(item => item.id === attempt.id)) return;
    this.store.write(next => {
      const turn = find(next);
      if (!turn) return;
      const reported = attempt.usage;
      const total = reported?.total ?? (reported?.input !== undefined && reported.output !== undefined ? reported.input + reported.output : undefined);
      const usage = reported && { ...reported, ...optionalField('total', total) };
      (turn.usageAttempts ??= []).push(omitUndefined({ ...attempt, usage }));
      if (!usage) return;
      const cumulative = turn.usage ??= {};
      for (const field of ['input', 'output', 'total'] as const) {
        if (usage[field] !== undefined) cumulative[field] = (cumulative[field] ?? 0) + usage[field];
      }
    });
  }

  private async executeTools(session: Session, turn: Turn, signal: AbortSignal): Promise<boolean> {
    const step = turn.steps.findLast(item => item.kind === 'assistant');
    if (!step || step.kind !== 'assistant') throw new Error('工具阶段缺少已提交的调用');
    for (let index = 0; index < step.tools.length; index += 1) {
      signal.throwIfAborted();
      const live = this.live(session.id);
      const snapshot = current(live);
      const currentStep = snapshot?.steps.findLast(item => item.kind === 'assistant');
      if (!snapshot || snapshot.id !== turn.id || snapshot.status !== 'running' || currentStep?.kind !== 'assistant') return false;
      const call = itemAt(currentStep.tools, index);
      if (call.state === 'done') continue;
      if (call.state !== 'pending') throw new Error('工具调用状态无效');
      const callIndex = toolsIn(snapshot).indexOf(call);
      let completion: Promise<ToolResult> | undefined;
      const context: ToolContext = { session: live, ...optionalField('entry', turnEntry(snapshot)), turnId: turn.id, callId: call.id,
        onTerminalCompletion: outcome => { completion = outcome },
        callIndex, ...optionalField('binding', call.binding), ...optionalField('authorization', call.authorization), signal };
      let planned: PreparedTool | undefined;
      let planningError: string | undefined;
      let planningDetail: ToolResult | undefined;
      let targets: ReturnType<typeof approvalTargets> | undefined;
      try {
        planned = await this.agent.tool(call.name, call.input, context);
        if (planned.confirmOnce || (sessionPermissionMode(live) === 'approval' && !planned.readOnly)) {
          targets = approvalTargets(planned);
        }
      } catch (error) {
        planningError = errorText(error);
        if (error instanceof ToolExecutionError) planningDetail = error.result;
      }
      signal.throwIfAborted();
      const latest = this.live(session.id);
      const active = current(latest);
      if (active?.id !== turn.id || active.status !== 'running') return false;
      const latestCall = this.lastCall(active, index);
      if (latestCall.id !== call.id || latestCall.state !== 'pending') return false;
      if (sessionPermissionMode(latest) !== sessionPermissionMode(live) || latest.workspaceId !== live.workspaceId) {
        index -= 1;
        continue;
      }
      if (!planned || planningError !== undefined) {
        this.recordResult(session.id, turn.id, index, { ...planningDetail, ok: false, failure: 'failed', text: planningError ?? '工具未返回执行计划' });
        continue;
      }
      const execution = planned;
      const canExecute = this.change(session.id, turn.id, (next, owner, active) => {
        const item = this.lastCall(active, index);
        const recorded = item.authorization;
        const allowed = !targets || (execution.confirmOnce
          ? recorded?.once === true && recorded.decision === 'allow' && sameApprovalTargets(recorded.targets, targets)
          : approved(next, owner, call.name, targets));
        if (!allowed && targets) {
          item.state = 'permission';
          item.authorization = newAuthorization(targets, execution.confirmOnce);
          active.status = 'waiting';
          return false;
        }
        item.state = 'running';
        item.readOnly = execution.readOnly === true;
        return true;
      });
      if (!canExecute) return false;
      let result: ToolResult;
      try {
        result = await planned.execute();
      } catch (error) {
        if (this.closing) return false;
        const timedOut = error instanceof Error && error.name === 'TimeoutError';
        const partial = error instanceof ToolExecutionError ? error.result : undefined;
        const failure = { ...partial, ok: false, failure: timedOut ? 'timed-out' : signal.aborted ? 'cancelled' : 'failed',
          text: [errorText(error), partial?.text].filter(Boolean).join('\n') } as const;
        const bounded = this.toolkit.compactResult(failure, context);
        const interrupted = error instanceof UncertainToolError;
        if ((signal.aborted || timedOut || interrupted) && (!planned.readOnly || !planned.canRetry)) {
          this.change(session.id, turn.id, (next, live, active) => {
            const outcome = timedOut ? 'timed-out' : signal.aborted ? 'cancelled' : 'interrupted';
            unknownEffect(next, live, active, this.lastCall(active, index), outcome,
              interrupted || partial || bounded.detailResource ? bounded : undefined);
            if (!signal.aborted) {
              for (const entry of toolsIn(active)) if (entry.state !== 'done') completeCall(entry, interruptedTurn);
              this.finish(next, live, active, 'failed');
            }
          });
          if (!signal.aborted) return false;
          throw error;
        }
        result = bounded;
      }
      if (this.closing) return false;
      if (live.goalChecker && call.name === 'goal_check_result' && result.ok) {
        signal.throwIfAborted();
        this.change(session.id, turn.id, (next, checker, active) => {
          completeCall(this.lastCall(active, index), result);
          for (const pending of toolsIn(active)) if (pending.state !== 'done') completeCall(pending, interruptedTurn);
          this.finish(next, checker, active, 'complete');
        });
        return false;
      }
      if (this.recordResult(session.id, turn.id, index, result, planned.question) === 'waiting') return false;
      if (completion && result.ok) this.trackTerminalCompletion(session.id, turn.id, callIndex, call.id, completion);
    }
    signal.throwIfAborted();
    this.change(session.id, turn.id, (_next, _live, active) => { active.stage = 'model' });
    return true;
  }

  private trackTerminalCompletion(sessionId: string, turnId: string, index: number, callId: string,
    completion: Promise<ToolResult>): void {
    void completion.then(result => {
      const runId = result.summary?.runId;
      if (this.closing || typeof runId !== 'string') return;
      const session = this.store.read().sessions.find(item => item.id === sessionId);
      const turn = session?.turns.find(item => item.id === turnId);
      const call = turn && toolsIn(turn)[index];
      if (!session || !call || call.id !== callId || pendingTerminalId(call) !== runId) return;
      const bounded = this.toolkit.compactResult(result, { session, turnId, callId, signal: new AbortController().signal });
      // A job can have many pending reads. Publish all its cards in one
      // revision and reuse the same output resource for every observation.
      this.store.write(next => {
        const owner = next.sessions.find(item => item.id === sessionId);
        if (!owner) return;
        for (const turn of owner.turns) {
          for (const item of toolsIn(turn)) if (pendingTerminalId(item) === runId) item.completion = bounded;
        }
      });
    }).catch((error: unknown) => {
      if (!this.closing) this.diagnostics.publish({ scope: { sessionId, turnId }, level: 'error',
        code: 'tool.completion', message: diagnosticMessage(error) });
    });
  }

  private lastCall(turn: Turn, index: number): ToolCall {
    const step = turn.steps.findLast(item => item.kind === 'assistant');
    if (step?.kind !== 'assistant' || !step.tools[index]) throw new Error('调用位置无效');
    return step.tools[index];
  }
  private recordResult(sessionId: string, turnId: string, index: number, result: ToolResult, question?: ToolCall['question']) {
    return this.change(sessionId, turnId, (_next, _live, active) => {
      const call = this.lastCall(active, index);
      completeCall(call, result);
      if (active.status === 'running' && pendingGrowth(call)) active.status = 'waiting';
      if (question && result.ok) call.question = question;
      if (call.name === 'image_generate' || call.name === 'audio_generate') {
        const blocks = isObject(result.value) ? result.value.blocks : undefined;
        const step = active.steps.findLast(s => s.kind === 'assistant');
        if (step && isList(blocks) && blocks.every(isReplyBlock) && mediaIds(blocks).length) {
          (step.content ??= step.text ? [{ type: 'text', text: step.text }] : []).push(...blocks);
          step.text = step.content.flatMap(b => b.type === 'text' ? [b.text] : []).join('');
        }
      }
      return active.status;
    });
  }

  private finish(next: State, session: Session, turn: Turn, state: 'complete' | 'failed' | 'stopped'): void {
    const output = this.streams.get(session.id);
    if (state === 'stopped' && turn.stage === 'model' && output?.turnId === turn.id && output.text) {
      turn.interruptedText = output.text;
    }
    if (state === 'stopped' && turn.stage === 'model' && output?.turnId === turn.id && output.reasoning?.trim()) {
      turn.steps.push({ kind: 'assistant', text: '', reasoning: output.reasoning, ...optionalField('reasoningDurationMs', output.reasoningDurationMs), tools: [] });
    }
    if (turn.receivedMedia?.length) {
      turn.steps.push({ kind: 'assistant', text: '', tools: [], content: turn.receivedMedia.map(entry => entry.block) });
      delete turn.receivedMedia;
    }
    delete turn.pendingMedia;
    turn.status = state;
    if (state === 'stopped') {
      for (const { question } of toolsIn(turn)) {
        if (question && !question.answers) question.answers = question.questions.map(() => null);
      }
    }
    turn.endedAt = now();
    delete session.activeTurnId;
    setReceipt(next, turnRequestId(turn), state === 'stopped' ? 'cancelled' : state, turn.id);
    for (const input of turn.supplements.splice(0)) {
      setReceipt(next, input.requestId, 'cancelled', turn.id);
      turn.cancelledSupplements.push(input);
    }
    if (session.goalChecker) this.finishGoalCheck(next, session, turn, state);
    else if (session.goal && session.goal.id === turn.goalId) {
      const goal = session.goal;
      if (goal.status === 'active' && state === 'failed' && !session.queue.length) {
        goal.status = 'paused';
        goal.blockedTurnId = turn.id;
        goal.reason = mainTurnFailure(session);
      }
    }
  }
  private finalizeStop(id: string, turnId: string): void {
    const { scope, supplements } = this.change(id, turnId, (next, session, turn) => {
      for (const call of toolsIn(turn)) {
        if (call.state === 'uncertain' || (call.state === 'running' && !call.readOnly)) {
          unknownEffect(next, session, turn, call, call.uncertainty ?? 'cancelled');
        } else if (call.state !== 'done') {
          completeCall(call, { ok: false, failure: 'cancelled', text: '轮次已停止' });
        }
      }
      this.finish(next, session, turn, 'stopped');
      return { scope: this.diagnosticScope(session, turn), supplements: turn.cancelledSupplements.length };
    });
    this.diagnostics.clear(scope, 'model-retrying');
    if (supplements) this.diagnostics.publish({ scope, code: 'supplement-cancelled', level: 'warning', message: '补充消息未送达模型。' });
  }
  stop(id: string, reason: PendingStop = '停用', turnId?: string): Promise<Session> {
    const session = this.live(id);
    const existing = this.stopping.get(session.id);
    if (existing) return existing;
    const stopped = Promise.resolve().then(() => this.stopActive(session.id, reason, turnId)).finally(() => {
      this.stopping.delete(session.id);
      this.kick(session.id);
    });
    this.stopping.set(session.id, stopped);
    return stopped;
  }

  private async stopActive(id: string, reason: PendingStop, turnId?: string): Promise<Session> {
    const session = this.live(id);
    const turn = current(session);
    if (!turn || (turnId && turn.id !== turnId)) return session;
    const calls = this.change(session.id, turn.id, (next, _live, active) => {
      active.status = 'stopping';
      for (const input of active.supplements.splice(0)) {
        setReceipt(next, input.requestId, 'cancelled', active.id);
        active.cancelledSupplements.push(input);
      }
      return active.children;
    });
    const job = this.jobs.get(session.id);
    job?.controller.abort(new Error('轮次已' + reason));
    await Promise.all(calls.map(child => this.cancelRequest(id, child.sessionId, child.requestId)));
    if (job) await job.done;
    if (current(this.live(session.id))?.id === turn.id) this.finalizeStop(session.id, turn.id);
    return this.live(session.id);
  }
  private async cancelRequest(parent: string, id: string, requestId: string): Promise<void> {
    const session = this.store.read().sessions.find(entry => entry.id === id && entry.parentId === parent && !entry.archive);
    if (!session) return;
    if (current(session)?.input.requestId === requestId) { await this.stop(id); return }
    if (session.queue.some(entry => entry.requestId === requestId)) {
      this.store.write(next => {
        const target = named(next.sessions, id, '会话');
        target.queue = target.queue.filter(entry => entry.requestId !== requestId);
        setReceipt(next, requestId, 'cancelled');
      });
    }
  }

  async archive(reference: string): Promise<Session> {
    const session = this.get(reference);
    this.titleJobs.get(session.id)?.controller.abort();
    this.held.add(session.id);
    try {
      await this.stopSession(session.id);
      return this.store.write(next => {
        const item = named(next.sessions, session.id, '会话');
        const workspace = next.workspaces.find(entry => entry.id === item.workspaceId);
        item.archive = { at: now(), ...optionalField('workspaceId', workspace?.id), ...optionalField('workspaceName', workspace?.name) };
        delete item.workspaceId;
        return item;
      });
    } finally {
      this.held.delete(session.id);
    }
  }
  restore(reference: string): Session {
    const id = this.get(reference, true).id;
    this.catalog.refresh();
    return this.store.write(next => {
      const session = named(next.sessions, id, '归档会话');
      const archive = session.archive;
      if (!archive) throw new Error('会话未归档');
      if (archive.workspaceId) {
        const workspace = this.catalog.restoreIn(next, archive.workspaceId, archive.workspaceName);
        session.workspaceId = workspace.id;
      } else setOptionalField(session, 'workspaceId', next.defaultWorkspace?.id);
      delete session.archive;
      return session;
    });
  }
  deleteArchived(reference: string): Session {
    const session = this.get(reference, true);
    return this.store.write(next => {
      next.sessions = next.sessions.filter(entry => entry.id !== session.id && !(entry.goalChecker && entry.parentId === session.id));
      next.receipts = next.receipts.filter(entry => entry.sessionId !== session.id);
      if (next.approvals) next.approvals = next.approvals.filter(rule => rule.scope !== 'session' || rule.sessionId !== session.id);
      return session;
    });
  }

  status(requestId: string): { receipt: Receipt; session: Session; turn?: Turn } {
    const value = receipt(this.store.read(), requestId);
    if (!value) throw new Error('未找到请求 ' + requestId);
    const session = this.store.read().sessions.find(entry => entry.id === value.sessionId);
    if (!session) throw new Error('请求的会话已删除');
    return { receipt: value, session, ...optionalField('turn', session.turns.find(turn => turn.id === value.turnId)) };
  }

  async waitRequest(requestId: string, signal: AbortSignal): Promise<ReturnType<Sessions['status']>> {
    const settled = (state: ReturnType<Sessions['status']>): boolean => ['complete', 'failed', 'cancelled', 'applied'].includes(state.receipt.state);
    return new Promise((resolve, reject) => {
      const cleanup = () => {
        this.store.listeners.delete(check);
        signal.removeEventListener('abort', abort);
      };
      const abort = () => { cleanup(); rejectIfAborted(signal,reject) };
      const check = () => {
        try {
          const state = this.status(requestId);
          if (settled(state)) { cleanup(); resolve(state) }
        } catch (error) { cleanup(); reject(error) }
      };
      this.store.listeners.add(check);
      signal.addEventListener('abort', abort, { once: true });
      if (signal.aborted) abort();
      else check();
    });
  }

  async idle(): Promise<void> {
    while (this.jobs.size || this.titleJobs.size) {
      await Promise.allSettled([...this.jobs.values(), ...this.titleJobs.values()].map(job => job.done));
    }
  }
  referenceShared(id: string, sessionId?: string): boolean {
    const { sessions } = this.store.read();
    const session = sessions.find(item => item.id === sessionId);
    if (!session) return false;
    const shares = (input: Input) => resourceReferenceIds(input.references).includes(id);
    const inputShared = (turn: Turn) => shares(turn.input)
        || turn.supplements.some(shares)
      || turn.steps.some(step => step.kind === 'supplement' && shares(step.input));
    const outputShared = (turn: Turn) => turn.steps.some(step => step.kind === 'assistant' && mediaIds(step.content).includes(id))
      || toolsIn(turn).some(call => outputResources(call).includes(id));
    if (session.goalChecker) {
      const check = current(session);
      const parent = sessions.find(item => item.id === session.parentId);
      const bound = parent?.turns.findIndex(turn => turn.id === check?.input.source.turnId) ?? -1;
      if (parent && bound >= 0 && parent.turns.slice(0, bound + 1).some(turn => inputShared(turn) || outputShared(turn))) return true;
    }
    return session.queue.some(shares) || session.turns.some(turn => {
      if (inputShared(turn)) return true;
      const check = turn.goalCheck;
      if (!check) return false;
      const child = sessions.find(item => item.id === check.sessionId && item.goalChecker && item.parentId === session.id);
      const details = child?.turns.find(item => item.id === check.turnId);
      return details ? outputShared(details) : false;
    });
  }
  quiesce(): void {
    if (this.closing) return;
    this.closing = true;
    for (const job of [...this.jobs.values(), ...this.titleJobs.values()]) job.controller.abort(new Error('运行端退出'));
    this.toolkit.setOutput(undefined);
  }
  async close(): Promise<void> {
    this.quiesce();
    await this.idle();
    await Promise.allSettled(this.stopping.values());
  }

  private installLibraryTools(): void {
    const register = (name: string, description: string, fields: Record<string, unknown>, required: string[],
      action: (args: Record<string, unknown>, context: ToolContext) => ToolResult, readOnly = true) => {
      this.toolkit.register(tool(name, description, fields, required, (args, context) => ({
        canRetry: readOnly,
        execute: () => { context.signal.throwIfAborted(); return action(args, context) },
      }), readOnly));
    };
    const report = (value: unknown, text = JSON.stringify(value)): ToolResult => ({ ok: true, text, value });
    const readSkill = (args: Record<string, unknown>, context: ToolContext): ToolResult => {
      const id = string(args.id, '技能');
      const path = optionalString(args.path, '技能文件');
      if (!path) {
        const { body, ...value } = this.catalog.readSkill(id);
        return report(value, body);
      }
      const file = this.catalog.readSkillFile(id, path);
      const value = { id, path: file.path, version: versionOf(file.bytes) };
      if(documentFormat(file.path,file.bytes)==='pdf') {
        const resource=this.resources.create(file.path,file.bytes,this.toolkit.scope(context),'application/pdf');
        return {ok:true,text:resource.name,value,resources:[resource.id]};
      }
      try { return report(value, decoded(file.bytes).text) } catch {
        const resource = this.resources.create(file.path, file.bytes, this.toolkit.scope(context), mimeOf(file.path));
        return { ok: true, text: resource.name, value, resources: [resource.id] };
      }
    };
    const item = { id: textField, path: textField };
    const skillFields = { ...item, name: textField, description: textField, body: textField, version: textField };
    register('skill_list', '列出本机技能目录、来源和正文路径。', {}, [], () => report(this.catalog.skills()));
    register('skill_read', '读取技能正文或包内相对路径对应的文件，返回版本。', item, ['id'], readSkill);
    register('skill_create', '在本机自定义技能目录中创建技能及 SKILL.md。', skillFields, ['id', 'body'], args => {
      const { body: _body, ...value } = this.catalog.createSkill(args);
      return report(value, value.path);
    }, false);
    register('skill_edit', '编辑自定义技能正文或包内文件。替换现有内容须提交读取版本。', skillFields, ['id'], args => {
      const value = this.catalog.editSkill(args);
      return report(value, value.path);
    }, false);
    register('skill_delete', '删除明确指定的自定义技能或包内文件。', { ...item, version: textField }, ['id'], args => {
      const value = this.catalog.deleteSkill(args);
      return report(value, value.path);
    }, false);
    const prompt = {
      id: { ...textField, description: '提示词条目 ID。可用 prompt_list 查找。' },
      language: { ...textField, description: '语言标签，如 en 或 zh-CN。创建和修改会使用该语言。' },
    };
    const promptFields = { ...prompt,
      name: { ...textField, description: '提示词目录名。' }, category: textField, purpose: textField,
      body: { ...textField, description: '完整的 Markdown 模板正文。用 prompt_variables 查询可用变量。' },
      tags: { type: 'array', items: textField },
    };
    register('prompt_list', '列出内置和自定义系统提示词、条目 ID 和语言文件。返回用于整条删除或更新条目信息的 entryVersion。', {}, [],
      () => report(this.catalog.templates()));
    register('prompt_read', '读取系统提示词模板正文，返回实际语言、文件路径和版本。', {
      ...prompt, exact: { type: 'boolean', description: '指定 language 时仅匹配该语言版本。编辑前建议开启。' },
    }, ['id'], args => {
      const { body, ...value } = this.catalog.template(string(args.id, '提示词'), optionalString(args.language, '语言'), args.exact === true);
      return report(value, body);
    });
    register('prompt_variables', '列出系统提示词模板可用的变量、类型、说明和示例。使用 {{ variable }} 插值，使用 {{#if variable}}、{{else}}、{{/if}} 写条件。',
      { language: { ...textField, description: '变量说明的语言，例如 zh-CN 或 en。' } }, [],
      args => report(this.catalog.variables(optionalString(args.language, '语言'))));
    const savePrompt = (args: Record<string, unknown>, intent: 'create' | 'edit') => {
      const { body: _body, ...value } = this.catalog.saveTemplate(args, intent);
      return report(value, value.path);
    };
    register('prompt_create', '用新 ID 创建一个自定义系统提示词目录和首个语言版本。保存时校验模板语法。',
      promptFields, ['id', 'language', 'body'], args => savePrompt(args, 'create'), false);
    register('prompt_edit', '添加自定义提示词的语言版本，或编辑现有版本和条目信息。新增语言需要 body。修改现有版本需要 prompt_read 返回的 version，省略 body 可仅修改条目信息。', {
      ...promptFields,
      version: { ...textField, description: '现有语言文件的读取版本。' },
      entryVersion: { ...textField, description: '条目的读取版本，可用于避免覆盖已经变化的条目信息。' },
    }, ['id', 'language'], args => savePrompt(args, 'edit'), false);
    register('prompt_delete', '删除指定的自定义提示词语言版本。省略 language 时删除整个自定义条目。',
      { ...prompt, version: { ...textField, description: '删除语言版本用 prompt_read 返回的 version。删除整个条目用 entryVersion。' } },
      ['id'], args => {
        const language = optionalString(args.language, '语言');
        const value = this.catalog.removeTemplate(string(args.id, '提示词'), language, optionalString(args.version, '版本'));
        return report({ ...value, language }, '已删除 ' + [value.directoryName, language].filter(Boolean).join(' · '));
      }, false);
  }
}

export const sessionOperations = {
  'session.list': owner => owner.list(),
  'session.tree': owner => owner.tree(),
  'session.show': (owner, args) => owner.show(reference(args)),
  'session.new': (owner, args) => publicSession(owner.create(args)),
  'session.rename': (owner, args) => publicSession(owner.rename(reference(args), string(args.name, '新会话名'))),
  'session.associate': (owner, args) => publicSession(owner.associate(reference(args), string(args.workspace, '工作区'))),
  'session.permissionMode': async (owner, args) => publicSession(await owner.setPermissionMode(reference(args), args.mode)),
  'approval.resolve': (owner, args, signal) => owner.resolveApproval(args, signal),
  'question.answer': (owner, args, signal) => owner.answerQuestion(args, signal),
  'approval.revoke': (owner, args) => owner.revokeApproval(string(args.id, '授权条目 ID'), optionalString(args.sessionId, '会话 ID')),
  'session.stop': async (owner, args) => publicSession(await owner.stopSession(reference(args), optionalString(args.turnId, '轮次 ID'), true)),
  'goal.set': (owner, args, signal) => owner.setGoal(args, signal),
  'goal.edit': (owner, args) => owner.editGoal(reference(args), args),
  'goal.show': (owner, args) => owner.get(reference(args)).goal ?? null,
  'goal.pause': (owner, args) => owner.controlGoal(reference(args), 'pause', optionalString(args.goalId, '目标 ID')),
  'goal.resume': (owner, args, signal) => owner.controlGoal(reference(args), 'resume', optionalString(args.goalId, '目标 ID'), signal, args.clientEntry === 'peer'),
  'goal.clear': (owner, args) => owner.controlGoal(reference(args), 'clear', optionalString(args.goalId, '目标 ID')),
  'session.archive.add': async (owner, args) => publicSession(await owner.archive(reference(args))),
  'session.archive.list': owner => owner.list(true),
  'session.archive.show': (owner, args) => owner.show(reference(args), true),
  'session.archive.restore': (owner, args) => publicSession(owner.restore(reference(args))),
  'session.archive.delete': (owner, args) => publicSession(owner.deleteArchived(reference(args))),
  'reference.validate': (owner, args, signal) => owner.validateReferences(args, signal),
  'message.queue': changeQueue,
  'message.send': (owner, args, signal) => owner.submit(args, undefined, false, undefined, signal),
  'message.retry': (owner, args, signal) => owner.retry(args, signal),
  'message.progress': (owner, args) => owner.progress(string(args.id, '请求 ID')),
  'message.observe': (owner, args) => owner.observe(string(args.id, '请求 ID'), optionalString(args.goalId, '目标 ID')),
  'message.receipt': (owner, args) => owner.receipt(string(args.requestId, '请求 ID'), args.optional === true),
  'message.wait': async (owner, args, signal) => {
    const id = string(args.requestId, '请求 ID');
    return { ...publicReceipt(await owner.waitRequest(id, signal)), diagnostic: owner.recentDiagnostic(id) };
  },
} satisfies Operations<Sessions>;
