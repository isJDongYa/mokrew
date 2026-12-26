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
import { optionalField, isObject } from '@mokrew/contracts/field-values';
import { byteChunks } from '@mokrew/contracts/streams';
import { isProvider, isSessionGoal, readDraft, readMessageQueue, readMessageReceipt, readPathListing, readProviderCatalog, readReceipt, readSession, readTemplate, readToolResult, readWorkspace } from '@mokrew/contracts/action-results';
import { list as listOf, nullable, reader, shape, text } from '@mokrew/contracts/response-checks';
import { parseJson } from '@mokrew/contracts/json-values';
import { createInterface } from 'node:readline/promises';
import { pendingMessages, queueCommand, type PendingAction } from '@mokrew/contracts/pending';
import { resolve } from 'node:path';
import { randomUUID } from 'node:crypto';
import { readFile } from 'node:fs/promises';
import { referenceKey, referenceLabel } from '@mokrew/contracts/references';
import type { ConversationReference } from '@mokrew/contracts/references';
import { approvalTargetLabel, canAssociateWorkspace, checkingGoal, named, resumableTurn, turnRequestId } from '@mokrew/contracts/schema';
import type { PermissionMode, Receipt, Session, SessionGoal, Thinking, Turn, Workspace } from '@mokrew/contracts/schema';
import { say, thinkingChoices } from '@mokrew/workbench/workbench-ui';
import { connectionInterrupted } from '@mokrew/tree/transport';
import { confirmSubmission, readSystemPrompt, sessionInputs, selectedSystemPrompt, systemPromptOption, terminalReply, turnOutcomeLabel } from '@mokrew/workbench/session-ui';
import { approvalForSession } from '@mokrew/workbench/approval-ui';
import { describeTool } from '@mokrew/workbench/tool-ui';
import { diagnosticMessage } from '@mokrew/contracts/diagnostics';
import { Context } from './context.js';
import { answerQuestions, listQuestions } from './questions.js';
import { pendingQuestions, questionHistory } from '@mokrew/contracts/questions';
import { activeTurn, approvalTarget, interactiveTerminal, pendingApprovals, progressLabels, readProgress, replyText,
  safeTerminal, sessionStatus, terminalTurnText, turnOutcome, waitForReply } from './conversation.js';
import type { Result } from './conversation.js';
import { selectNumber } from './profile.js';

interface Option {
  name: string;
  value?: string;
  description: string;
}

export interface Input {
  positional: string[];
  flags: Map<string, string | true>;
  json: boolean;
}

export const option = (name: string, description: string, value?: string): Option => ({ name, description, ...(value !== undefined && { value }) });
export const value = (input: Input, option: string) => {
  const selected = input.flags.get(option);
  return typeof selected === 'string' ? selected : undefined;
};

interface Command {
  path: string[];
  usage: string;
  description: string;
  arity: readonly [number, number];
  options: readonly Option[];
  run?: (context: Context, input: Input) => Result | Promise<Result>;
}

function command(path: string, usage: string, description: string, arity: Command['arity'] = [0, 0],
  run?: Command['run'], options: Command['options'] = []): Command {
  return { path: path.split(' '), usage, description, arity, ...(run !== undefined && { run }), options };
}

const noArgs = [0, 0] as const;
const one = [1, 1] as const;
const many = Infinity;
const show = (data: unknown, text: string): Result => ({ data, text });
const firstLine = (text: string) => Array.from(text.replace(/\s+/gu, ' ').trim()).slice(0, 90).join('');
const identified = (entry: { name: string; id: string }) => entry.name + ' (' + entry.id + ')';
const workspaceLabel = (entry: Workspace) => identified(entry) + (entry.path ? '  ' + entry.path : '');
const stateLabel = (state: string) => progressLabels[state] ?? state;
const turnLabel = (turn: Turn) => firstLine(turn.input.text) || turn.input.references.map(referenceLabel).join('、');
function availableSessions(context: Context) {
  const workspace = context.needWorkspace();
  return context.snapshot.sessions.filter(session => session.workspaceId === workspace.id && !session.archive);
}

function sessionList(context: Context, input: Input, tree = false) {
  const search = input.positional.join(' ').trim().toLowerCase();
  const active = context.session?.id;
  const rows = availableSessions(context);
  const parents = new Map(rows.map(item => [item.id, item]));
  const entries = rows.filter(item => !search || item.name.toLowerCase().includes(search)
    || item.id === search || item.turns.some(turn => turn.input.text.toLowerCase().includes(search)));
  const ordered: { session: Session; depth: number }[] = [];
  const visited = new Set<string>();
  function add(session: Session, depth: number) {
    if (visited.has(session.id)) return;
    visited.add(session.id);
    ordered.push({ session, depth });
    if (tree) for (const child of entries) if (child.parentId === session.id) add(child, depth + 1);
  }
  if (tree) for (const item of entries) if (!item.parentId || !parents.has(item.parentId)) add(item, 0);
  for (const item of entries) add(item, 0);
  const key = 'sessions:' + context.needWorkspace().id;
  return list(context.numbered(key, ordered.map(({ session, depth }) => ({
    id: session.id, name: session.name, current: session.id === active, parentId: session.parentId, depth,
    goal: session.goal?.status, inputs: sessionInputs(context.snapshot, session).length,
    approvals: pendingApprovals(session, context.snapshot).length, ...sessionStatus(session, context.snapshot),
  }))), item => [
    '  '.repeat(item.depth) + (item.depth ? '└ ' : '') + (item.current ? '● ' : '') + identified(item), stateLabel(item.state),
    item.turn && '第 ' + item.turn + ' 轮', item.queued && '排队 ' + item.queued, item.goal && '目标 ' + item.goal,
    item.approvals && '授权 ' + item.approvals, item.inputs && '待输入 ' + item.inputs, item.questions && '提问 ' + item.questions,
  ].filter(Boolean).join(' · '), search ? '没有匹配的会话' : '当前工作区没有会话');
}

function archivedSessions(context: Context) {
  const workspaces = new Map(context.snapshot.workspaces.map(workspace => [workspace.id, workspace.name]));
  return context.snapshot.sessions.flatMap(({ id, name, archive }) => archive ? [{
    id, name, archivedAt: archive.at, workspaceId: archive.workspaceId,
    workspaceName: workspaces.get(archive.workspaceId ?? '') ?? archive.workspaceName,
  }] : []).sort((left, right) => right.archivedAt.localeCompare(left.archivedAt));
}

async function changeArchive(context: Context, input: Input, action: 'restore' | 'delete') {
  const session = chosen(context, archivedSessions(context), 'archives', firstArgument(input), 'archive list', '归档会话', () => false);
  const { id, name, workspaceId } = await context.call('session.archive.' + action, { id: session.id }).then(readSession);
  if (action === 'delete') context.profile.clearSession(context.snapshot.tree, id);
  return show({ id, name, workspaceId }, (action === 'restore' ? '已还原会话  ' : '已永久删除归档会话  ') + identified({ id, name }));
}

function list<T extends { number: number }>(entries: readonly T[], label: (entry: T) => string, empty: string) {
  return show(entries, entries.map(entry => entry.number + '. ' + label(entry)).join('\n') || empty);
}

function chosen<T extends { id: string; name: string }>(context: Context, entries: readonly T[], key: string,
  input: string, listCommand: string, label: string, nameMatch?: (item: T, reference: string) => boolean) {
  const { id, exact } = context.selector(key, input, listCommand);
  return named(entries, id, label, item => !exact && (nameMatch ? nameMatch(item, id) : item.name === id));
}

function firstArgument(input: Input): string {
  const value = input.positional[0];
  if (value === undefined) throw new Error('缺少必需的命令参数');
  return value;
}

function requirePage(context: Context): string {
  context.needWorkspace();
  if (!context.page) throw new Error('当前工作区没有可用页面');
  return context.page;
}

function draftReferences(context: Context, references: readonly ConversationReference[]) {
  return context.numbered('references:' + requirePage(context), references.map(reference => ({ id: referenceKey(reference), reference })));
}

function referenceDescription(reference: ConversationReference) {
  return reference.kind + '  ' + ('path' in reference && reference.path ? reference.path : referenceLabel(reference));
}

async function attachReference(context: Context, reference: ConversationReference) {
  await context.call('draft.attach', { ...context.draftTarget(), references: [reference] });
  return show(reference, '已添加引用  ' + referenceDescription(reference));
}

async function skillCatalog(context: Context) {
  const skills = await context.call('skill.list').then(reader(listOf(shape({ id: text, name: text, description: text }))));
  return skills.map(({ id, name, description }) => ({ id, name, description }));
}

async function resolveReference(context: Context, input: string) {
  const workspace = context.needWorkspace();
  const listing = await context.call('workspace.browse', { path: input, base: workspace.path }).then(readPathListing);
  const path = listing.file ?? listing.path;
  return { kind: listing.file ? 'file' : 'directory', path, workspaceId: workspace.id,
    ...optionalField('name', path.split(listing.separator).filter(Boolean).at(-1)) } satisfies ConversationReference;
}

async function readStdin(): Promise<string> {
  const pieces: Buffer[] = [];
  for await (const part of byteChunks(process.stdin)) pieces.push(part);
  return Buffer.concat(pieces).toString('utf8');
}

function workspaceName(context: Context, input: string) {
  const { id, exact } = context.selector('workspaces', input, 'workspace list');
  if (exact) return Promise.resolve(named(context.snapshot.workspaces, id, '工作区', () => false));
  const match = context.snapshot.workspaces.find(workspace => workspace.path === id);
  return match ? Promise.resolve(match) : context.call('workspace.show', { id }).then(readWorkspace);
}

function parsePermission(text: string): PermissionMode {
  if (text === 'read-only' || text === 'ro') return 'read-only';
  if (text === 'approval' || text === 'ask') return 'approval';
  if (text === 'full') return 'full';
  throw new Error('权限模式可选 read-only（ro）、approval（ask）或 full');
}

async function sessionContent(context: Context, input: Input, archive?: Session) {
  const session = archive ?? context.needSession();
  const full = input.flags.has('full');
  const { turns } = session;
  const key = archive ? 'archive:' + session.id : 'turns:' + requirePage(context);
  const recent = turns.at(-1);
  if (!recent) {
    if (input.positional.length) throw new Error('当前会话还没有轮次');
    return show([], '当前会话还没有轮次');
  }
  const displayed = context.state.numbers[key] ?? [];
  const ordinals = [...displayed, ...turns.slice(displayed.length).map(turn => turn.id)];
  const requested = input.positional.flatMap(part => /^\d+(?:\/\d+)+$/u.test(part) ? part.split('/') : [part]);
  const selected = archive ? turns : requested.length ? [...new Set(requested.map(part => selectNumber(part, ordinals, 'session content list')))]
    .map(id => {
      const turn = turns.find(item => item.id === id);
      if (!turn) throw new Error('找不到轮次 ' + id);
      return turn;
    }) : [recent];
  if (!input.json) {
    const transcript = selected.map(turn => {
      const lines = ['第 ' + (turns.indexOf(turn) + 1) + ' 轮'];
      const request = (title: string, message: Turn['input']) => {
        lines.push(title, message.text, ...message.references.map(ref => '引用  ' + referenceDescription(ref)));
      };
      if (turn.input.source.kind === 'goal') lines.push('目标续跑');
      else request('请求', turn.input);
      for (const step of turn.steps) {
        if (step.kind === 'supplement') { request('补充请求', step.input); continue }
        const reply = terminalReply(step);
        if (reply) lines.push('回复', reply);
        for (const call of step.tools) if (call.question?.answers) lines.push(questionHistory(call.question));
      }
      for (const message of turn.supplements) request('补充请求 · 待并入', message);
      for (const message of turn.cancelledSupplements) request('已取消的补充请求', message);
      if (turn.interruptedText) lines.push('已停止的部分回复', turn.interruptedText);
      const outcome = turnOutcome(turn);
      if (outcome) lines.push(outcome);
      if (turn.goalCheck?.status === 'failed') lines.push(say('zh-CN', 'goalCheckUnavailable'));
      return terminalTurnText(lines.filter(Boolean).join('\n'), turn, input.json);
    });
    return show(undefined, transcript.join('\n\n'));
  }
  // Keep machine-readable records independent of the terminal transcript.
  const content = selected.map(turn => ({
    tools: turn.steps.flatMap(step => step.kind !== 'assistant' ? [] : step.tools.map(tool => {
      const { title, target, statusText } = describeTool(context.snapshot, session, tool, (key, args) => say('zh-CN', key, args));
      const result = tool.completion ?? tool.result;
      const code = result?.summary?.code ?? (isObject(result?.value) ? result.value.code : undefined);
      return { id: tool.id, name: tool.name, title, target: diagnosticMessage(target).replace(/(https?:\/\/)[^/\s@]+@/giu, '$1••••@'),
        state: tool.state, statusText, ok: result?.ok, failure: result?.failure, uncertainty: tool.uncertainty,
        exitCode: typeof code === 'number' ? code : undefined, detailResource: result?.detailResource,
        outputFiles: result?.outputFiles?.map(({ name, resource, bytes }) => ({ name, resource, bytes })),
        output: tool.question ? questionHistory(tool.question) : (full || input.flags.has('tools')) && result?.text ? diagnosticMessage(result.text) : undefined };
    })),
    steps: full ? turn.steps.map(step => step.kind === 'assistant'
      ? { kind: step.kind, text: step.text, reasoning: step.reasoning, tools: step.tools.map(tool => tool.id) }
      : { kind: step.kind, text: step.input.text, references: step.input.references }) : undefined,
    outcome: turnOutcome(turn),
    interruptedText: turn.interruptedText,
    id: turn.id, number: turns.indexOf(turn) + 1, state: turn.status, input: turn.input.text, references: turn.input.references,
    supplements: turn.steps.flatMap(step => step.kind === 'supplement'
      ? [{ input: step.input.text, references: step.input.references }] : []),
    reply: replyText(turn), goalCheck: turn.goalCheck, source: turn.input.source.kind,
    usage: turn.usage, usageAttempts: turn.usageAttempts,
  }));
  return { data: content };
}

function requireObservation(context: Context) {
  if (!context.snapshot.available.actions.includes('message.observe')) throw new Error('运行端需要更新才能使用当前的 CLI 发送和等待');
}

async function waitForSession(context: Context, input: Input, session: Session): Promise<Result> {
  const active = activeTurn(session);
  const goal = session.goal?.status === 'active' ? session.goal : undefined;
  const latest = goal && session.turns.findLast(turn => turn.goalId === goal.id);
  const requestId = goal?.pendingRequestId ?? (active ? turnRequestId(active) : undefined)
    ?? session.replacement?.input.requestId ?? session.queue[0]?.requestId ?? (latest && turnRequestId(latest));
  if (!requestId) return { data: sessionStatus(session), notice: '当前会话没有运行中的轮次。用 mk ss ct 查看最近一轮。' };
  requireObservation(context);
  return waitForReply(context.client, { sessionId: session.id, requestId, state: active ? 'active' : 'queued' },
    input.json, context.signal, goal?.id);
}

function reviewPending(context: Context, input: Input, session = context.session, notice = '请先处理当前会话的授权。本次操作未执行，草稿已保留。') {
  if (!interactiveTerminal(input.json) || !session || !approvalForSession(context.snapshot, session)) return;
  process.stderr.write(safeTerminal(notice) + '\n');
  return waitForSession(context, input, session);
}

// An approval resolves the existing turn. Never replay the attempted edit or send afterwards.
function composerCommand(path: string, usage: string, description: string, arity: Command['arity'], run: NonNullable<Command['run']>) {
  return command(path, usage, description, arity, (context, input) => reviewPending(context, input) ?? run(context, input));
}

async function submitOnce(context: Context, requestId: string, send: (signal: AbortSignal) => Promise<Receipt>): Promise<Receipt> {
  try {
    return await confirmSubmission(send, async signal => {
      const result = await readProgress(s =>
        context.client.call('message.receipt', { requestId, optional: true }, s).then(readMessageReceipt), signal);
      return result?.receipt;
    }, { signal: context.signal });
  } catch (error) {
    if (!connectionInterrupted(error) || context.signal.aborted) throw error;
    throw new Error('发送未确认，消息可能已送达。恢复连接后请先用 mk ss st 或 mk ss ct 核对，请勿重复提交。');
  }
}

function pendingReceipt(receipt: Receipt, steer: boolean) {
  const status = receipt.state === 'supplement' ? '等待并入本轮' : receipt.state === 'queued' ? '已排队'
    : receipt.state === 'applied' ? '已并入本轮' : stateLabel(receipt.state);
  return show(receipt, [receipt.pendingId, status, steer ? '用 mk ss wait 继续查看本轮进度' : '用 mk ss queue 查看队列'].filter(Boolean).join(' · '));
}

async function changePending(context: Context, input: Input, action: PendingAction) {
  const session = context.needSession();
  const [id, ...rest] = input.positional;
  const items = pendingMessages(session);
  const item = id ? items.find(row => row.id === id || row.input.requestId === id) : undefined;
  if (id && !item) throw new Error('找不到该消息，请用 mk ss queue 查询最新编号');
  const command = queueCommand(session, action, item, action === 'move' ? Number(rest[0]) : undefined);
  let text: string | undefined;
  if (action === 'edit') {
    if (item?.kind !== 'queued') throw new Error('只能编辑待执行的普通排队消息');
    if (rest.length) text = rest.join(' ');
    else if (!process.stdin.isTTY) text = await readStdin();
    else {
      if (input.json) throw new Error('请提供修改后的正文');
      const line = createInterface({ input: process.stdin, output: process.stderr });
      try {
        const pending = line.question('修改正文  ', { signal: context.signal });
        line.write(safeTerminal(item.input.text).replace(/[\r\n]+/gu, ' '));
        text = await pending;
      } finally { line.close() }
    }
    if (!text.trim() && !rest.length) throw new Error('请提供修改后的正文');
  }
  const draft = action === 'withdraw' ? await context.draft() : undefined;
  const response = await context.call('message.queue', { ...command, text,
    destination: draft && 'cli', draftRevision: draft?.version }).then(readMessageQueue);
  const labels = { pause: '队列已暂停', resume: '队列已继续', clear: '已清空普通排队消息', move: '已调整排队位置',
    edit: '修改已保存', steer: '等待并入本轮', withdraw: '已撤回到草稿', remove: '已移除', recover: '已重新排队' };
  return show({ action, id, ...response }, [id, labels[action]].filter(Boolean).join(' · '));
}

async function send(context: Context, input: Input, steer = false, enqueue = false) {
  requireObservation(context);
  const draft = await context.draft();
  const active = activeTurn(context.session);
  if (steer && (active?.status !== 'running' || context.session?.replacement)) throw new Error('当前没有可补充消息的运行中轮次');
  if ((steer || enqueue) && input.positional.length) {
    const id = randomUUID();
    const session = context.needSession();
    const { selection } = context.modelContext();
    if (!selection) throw new Error('请先选择可用模型');
    const receipt = await submitOnce(context, id, signal => context.client.call('message.send', {
      requestId: id, session: session.id, model: selection, text: input.positional.join(' '), queueOnly: enqueue,
      mode: steer ? 'steer' : 'send', turnId: steer ? active?.id : undefined,
    }, signal).then(readReceipt));
    return pendingReceipt(receipt, steer);
  }
  if (enqueue && (draft.copyFrom || draft.directive)) throw new Error('替换和目标草稿请用 mk msg send 发送');
  if (steer && (draft.copyFrom || draft.directive)) throw new Error('补充消息不能使用替换或目标草稿');
  if (draft.directive === 'goal' && !draft.body.trim()) throw new Error('目标草稿需要正文，请先用 mk msg 输入目标');
  if (!draft.body.trim() && !draft.references.length) throw new Error('草稿为空，请先录入消息正文或添加引用');
  if (!context.session && draft.template && !selectedSystemPrompt(context.snapshot, undefined, draft.template).available) {
    throw new Error('所选系统提示词已不可用，请用 mk sp use 重新选择，或用 mk sp reset 恢复默认');
  }
  const { selection } = context.modelContext();
  if (!selection) throw new Error('请先用 mk prov link 连接提供商，再用 mk ss mdl ls 查看模型，mk ss mdl use <序号> 选择模型。');
  const workspace = context.needWorkspace();
  const page = requirePage(context);
  const tree = context.snapshot.tree;
  const id = context.profile.begin(tree, page, draft.version, draft.submission?.requestId ?? draft.pendingRequestId, context.state.focus);
  let receipt: Receipt;
  try {
    receipt = await submitOnce(context, id, signal => context.client.call('draft.submit', {
      ...context.draftTarget(), version: draft.version, requestId: id, model: selection,
      replace: Boolean(draft.copyFrom), steer: steer ? active?.id : undefined, queueOnly: enqueue,
      permissionMode: context.session ? undefined : context.permission(), language: 'zh-CN',
    }, signal).then(readReceipt));
  } catch (error) {
    if (context.signal.aborted) return { data: { requestId: id, state: 'detached' } };
    throw error;
  }
  const edited = Boolean(draft.pendingRequestId && receipt.submissionId !== String(draft.version));
  context.profile.accept(tree, workspace, page, receipt, !context.session && !edited);
  if (edited) return { data: { ...receipt, draftKept: true }, notice: '上一条消息已送达，当前草稿已保留。' };
  if (steer || enqueue) return pendingReceipt(receipt, steer);
  return waitForReply(context.client, receipt, input.json, context.signal, receipt.goalId);
}

const providerList = (context: Context) => context.snapshot.providers;
const providerKey = 'providers';
const modelKey = (providerId: string) => 'models:' + providerId;
const thinkingKey = (providerId: string, modelId: string) => 'thinking:' + JSON.stringify([providerId, modelId]);

async function link(context: Context, input: Input) {
  const reference = firstArgument(input), apiKey = input.positional[1];
  const stdin = input.flags.has('key-stdin');
  if (stdin && apiKey !== undefined) throw new Error('API Key 可用参数或 --key-stdin 提供一次');
  const idOrName = context.selector(providerKey, reference, 'provider list');
  const providers = providerList(context);
  const existing = providers.find(item => item.id === idOrName.id);
  const byName = idOrName.exact ? [] : providers.filter(item => item.name === idOrName.id || item.presetId === idOrName.id);
  if (!existing && byName.length > 1) throw new Error('提供商名称重复，请使用 ID');
  const saved = existing ?? byName[0];
  const id = saved?.id ?? idOrName.id;
  const key = stdin ? (await readStdin()).trim() : apiKey;
  const url = value(input, 'url');
  const protocol = value(input, 'protocol');
  let presetId: string | undefined;
  if (!saved && !(url && protocol)) {
    const { presets } = await context.call('provider.catalog').then(readProviderCatalog);
    presetId = presets.find(item => item.id === id || (!idOrName.exact && item.name === id))?.id;
    if (!presetId && /^\d+$/u.test(reference)) throw new Error('列表中的提供商已经移除，请重新列出提供商');
    if (!presetId) throw new Error('自定义提供商需要 --url、--protocol 和用于连接测试的 --model');
  }
  const result = await context.call('provider.link', {
    id: presetId ?? id, presetId, key, url, protocol, modelId: value(input, 'model'), name: value(input, 'name'),
  }).then(reader(shape({ provider: isProvider, modelId: text })));
  return show(result, '已验证并保存连接  ' + identified(result.provider) + ' · ' + result.modelId);
}

function currentProvider(context: Context) {
  const current = context.modelContext();
  if (!current.provider) throw new Error('请先用 mk prov ls 查看提供商，再用 mk prov use <序号> 选择。');
  return { ...current, provider: current.provider };
}

function currentModel(context: Context) {
  const current = currentProvider(context);
  if (!current.model) throw new Error('请先用 mk ss mdl ls 查看模型，再用 mk ss mdl use <序号> 选择。');
  return { ...current, model: current.model };
}

function effortChoices(context: Context) {
  const { provider, model, selection } = currentModel(context);
  const choices = thinkingChoices(model.thinking);
  if (!choices.some(choice => choice.label === 'default')) choices.unshift({ label: 'default' });
  return { provider, model, selection, choices: choices.map(item => ({ id: item.label, ...item })) };
}

function sameThinking(a?: Thinking | null, b?: Thinking | null) {
  return a?.level === b?.level && a?.mode === b?.mode && a?.budget === b?.budget;
}

const approvalScopeOption = option('scope', '适用范围，默认当前会话', 'session|workspace');
function approvalScope(input: Input) {
  const scope = value(input, 'scope') ?? 'session';
  if (scope !== 'session' && scope !== 'workspace') throw new Error('授权范围可选 session 或 workspace');
  return scope;
}

export function savedApprovals(context: Context, scope: 'session' | 'workspace' = 'session') {
  const owner = scope === 'workspace' ? context.workspace?.id : context.session?.id;
  return owner ? context.snapshot.approvals.filter(rule => rule.scope === scope
    && (scope === 'workspace' ? rule.workspaceId : rule.sessionId) === owner) : [];
}

async function decide(context: Context, input: Input, decision: 'allow' | 'deny') {
  const session = context.needSession();
  const pending = pendingApprovals(session, context.snapshot);
  const { id } = context.selector('pending:' + requirePage(context), firstArgument(input), 'approval pending');
  const request = pending.find(item => item.id === id);
  if (!request) throw new Error('当前会话没有该待授权请求，请重新运行 mk ap pend');
  if (request.connection) {
    if (value(input, 'target') || value(input, 'scope')) throw new Error('外部终端连接不支持保存授权范围');
    const state = await context.call('terminal.external.resolve', { id, allow: decision === 'allow' });
    return show(state, (decision === 'allow' ? '已连接' : '已拒绝') + ' · ' + request.application);
  }
  const target = decision === 'allow' && !request.once ? approvalTarget(request, value(input, 'target')) : undefined;
  if (request.once && (value(input, 'target') || value(input, 'scope'))) throw new Error('此请求只适用于本次工具调用');
  const scope = target && approvalScope(input);
  const result = await context.call('approval.resolve', {
    sessionId: session.id, turnId: request.turnId, callId: request.callId, approvalId: request.id,
    decision, target, scope,
  });
  const text = decision === 'deny' ? '已拒绝' : request.once ? '已批准本次调用'
    : scope === 'workspace' ? '已批准并保存到当前工作区' : '已批准并保存到当前会话';
  return show(result, text + ' · ' + request.tool);
}

const readJsonInput = async (input: Input) => {
  const path = value(input, 'from');
  if (!path) throw new Error('需要 --from <JSON 文件> 或 --from -');
  return parseJson(path === '-' ? await readStdin() : await readFile(path, 'utf8'));
};
async function resolveSessionInput(context: Context, input: Input, action: 'accept' | 'decline') {
  const requests = sessionInputs(context.snapshot, context.needSession());
  const { id } = context.selector('inputs:' + requirePage(context), firstArgument(input), 'session input list');
  const request = requests.find(item => item.id === id);
  if (!request) throw new Error('当前会话没有该输入请求，请重新运行 mk ss in ls');
  const content = value(input, 'from') ? await readJsonInput(input) : undefined;
  if (request.kind === 'url' && content !== undefined) throw new Error('网页确认无需表单内容');
  const result = await context.call('mcp.input.resolve', { id, action, content });
  return show(result, (action === 'accept' ? '已提交' : '已拒绝') + ' · ' + request.server + '，用 mk ss wait 继续查看进度');
}

async function currentPrompt(context: Context) {
  const home = context.session ? undefined : await context.draft();
  return selectedSystemPrompt(context.snapshot, context.session, home?.template);
}

async function selectPrompt(context: Context, reference?: string): Promise<Result> {
  if (context.session) throw new Error('已有会话只能查看系统提示词。请用 mk ss new 回到会话首页再选择。');
  if (!context.snapshot.available.actions.includes('draft.template')) throw new Error('请更新运行端以选择系统提示词');
  const template = reference === undefined ? null : chosen(context, context.snapshot.templates, 'sysprompts',
    reference, 'sysprompt list', '系统提示词').id;
  const draft = await context.call('draft.template', { ...context.draftTarget(), template, language: 'zh-CN' }).then(readDraft);
  const prompt = selectedSystemPrompt(context.snapshot, undefined, draft.template);
  return show(prompt, (prompt.isDefault ? '已恢复默认系统提示词  ' : '新会话系统提示词  ') + identified(prompt));
}

async function showPrompt(context: Context, input: Input): Promise<Result> {
  const prompt = await currentPrompt(context);
  const value = await readSystemPrompt(prompt, context.session?.promptLanguage ?? 'zh-CN', args => context.call('template.show', args).then(readTemplate));
  if (!value) throw new Error('系统提示词不可用  ' + identified(prompt) + (context.session ? '' : '。用 mk sp reset 恢复默认。'));
  const full = input.flags.has('body');
  const instructions = context.session && !context.session.template ? context.session.systemPrompt : undefined;
  return show({ ...prompt, language: value.language, purpose: value.purpose, readOnly: Boolean(context.session),
    ...(full && { body: value.body, instructions }) }, [
    '系统提示词  ' + identified(prompt) + (prompt.isDefault ? ' · 默认' : '') + (context.session ? ' · 只读' : ' · 新会话'),
    ...(value.language ? ['语言  ' + value.language] : []),
    ...(value.purpose ? ['用途  ' + value.purpose] : []),
    ...(full ? ['', value.body, ...(instructions ? ['', '会话指令', instructions] : [])] : ['查看原文  mk sp show --body']),
  ].join('\n'));
}

async function markGoal(context: Context, directive: 'goal' | null): Promise<Result> {
  if (!context.snapshot.available.actions.includes('draft.directive')) throw new Error('请更新运行端以使用目标草稿');
  const draft = await context.call('draft.directive', { ...context.draftTarget(), directive }).then(readDraft);
  return show({ directive: draft.directive ?? null, version: draft.version }, draft.directive
    ? '已标记 ^goal，运行 mk msg send 提交目标'
    : '当前草稿未标记 ^goal，将按普通消息发送');
}

function showGoal(goal: SessionGoal | null | undefined): Result {
  if (!goal) return show(null, '当前会话没有目标');
  const status = goal.checkingTurnId ? '正在检查目标'
    : goal.pendingRequestId && goal.status === 'active' ? '等待执行'
    : { active: '执行中', paused: '已暂停', blocked: '已阻塞', complete: '已完成', partial: '部分完成' }[goal.status];
  const skipped = goal.skipped?.map(entry => '已跳过  ' + entry.item + ' · ' + entry.reason);
  return show(goal, ['目标 · ' + status, goal.objective, ...(skipped?.length ? skipped : [goal.reason])].filter(Boolean).join('\n'));
}

export const commands = [
  command('status', '', '显示运行端和当前工作区、会话、草稿、授权、模型状态'),
  command('login', '', '在官网授权登录墨伴账号', noArgs, undefined, [option('no-browser', '打印网址和短码，手动打开网页')]),
  command('logout', '', '退出本机运行端的墨伴账号'),
  composerCommand('goal set', '', '将草稿标为目标，运行 mk msg send 时提交',
    noArgs, context => markGoal(context, 'goal')),
  composerCommand('goal unset', '', '去掉草稿的 ^goal 标记，保留正文和引用，已提交的目标不受影响',
    noArgs, context => markGoal(context, null)),
  composerCommand('goal edit', '<目标>', '编辑当前会话的已有目标', [1, many], async (context, input) => {
    const session = context.needSession().id;
    const goal = await context.call('goal.show', { session }).then(reader(nullable(isSessionGoal)));
    if (!goal) throw new Error('当前会话没有目标');
    return showGoal((await context.call('goal.edit', { session, goalId: goal.id,
      revision: goal.revision ?? 0, text: input.positional.join(' ') }).then(readSession)).goal);
  }),
  command('goal show', '', '查看当前会话的目标及状态', noArgs, async context =>
    showGoal(await context.call('goal.show', { session: context.needSession().id }).then(reader(nullable(isSessionGoal))))),
  ...([['pause', '暂停目标'], ['resume', '继续目标'], ['clear', '清除当前会话已提交的目标']] as const).map(([action, label]) =>
    composerCommand('goal ' + action, '', label, noArgs, async context =>
      showGoal((await context.call('goal.' + action, { session: context.needSession().id }).then(readSession)).goal))),
  command('version', '', '显示 Mokrew 版本', noArgs, undefined, [option('diagnostic', '显示含内部构建号的版本')]),
  command('license', '', '查看 Mokrew License 全文、声明和源码', noArgs, undefined, [
    option('lang', 'zh-CN 或 en', '语言'), option('third-party','第三方声明'),
    option('components','第三方组件、许可及对应源码'), option('sbom','CycloneDX 软件物料清单'), option('source','源码及发行信息'),
    option('notice','版权与来源'), option('document','Commercial-Grants、MCCALA、Notices、Guide 或 Examples','文档')]),
  command('license status', '', '本机确认记录与授权状态'),
  command('license accept', '<条款摘要> <签署人> <本人或代表权限>', '确认已阅读并接受指定版本，独立于启动导览', [3,3], undefined, [option('lang','zh-CN 或 en','语言')]),
  command('license quote', '<全球总流水美元> <内部席位数>', '预估免费及付费席位，不授予商业权利', [2,2]),
  command('license verify', '<凭证文件>', '离线核验授权凭证', one),
  command('license import', '<凭证文件>', '导入已签发的商业订单', one),
  command('license seat add', '<订单号> <internal|special> <人员标识>', '分配席位', [3,3]),
  command('license seat remove', '<订单号> <internal|special> <人员标识>', '撤销人员访问', [3,3]),
  command('license seat replace', '<订单号> <internal|special> <原人员> <接替者> <原因>', '真实人员变更，同席承接', [5,5]),
  command('license check', '<订单号> <internal|special> <人员标识> <部署> [专项权利]', '核验具体授权，无权则返回错误', [4,5]),
  command('session input list', '', '查看本会话和子任务等待处理的工具输入', noArgs, context => {
    const requests = sessionInputs(context.snapshot, context.needSession());
    return list(context.numbered('inputs:' + requirePage(context), requests),
      item => [item.server, item.message, item.url ?? JSON.stringify(item.schema)].join('  '), '当前会话没有等待输入的工具');
  }),
  command('session input accept', '<ID|序号>', '提交工具表单或确认已完成网页操作', one,
    (context, input) => resolveSessionInput(context, input, 'accept'), [option('from', '读取本机 JSON 文件，使用 - 从标准输入读取', '文件')]),
  command('session input decline', '<ID|序号>', '拒绝工具输入请求', one, (context, input) => resolveSessionInput(context, input, 'decline')),
  command('workspace list', '', '列出工作区', noArgs, context =>
    list(context.numbered('workspaces', context.snapshot.workspaces), workspaceLabel, '没有工作区')),
  command('workspace add', '<目录>', '添加目录为工作区', one, async (context, input) => {
    const path = firstArgument(input);
    const base = context.workspace?.path;
    const directory = context.remote
      ? await context.call('workspace.browse', { path, base }).then(readPathListing)
      : { path: resolve(path), file: undefined };
    if (directory.file) throw new Error('工作区必须指向目录');
    const workspace = await context.call('workspace.add', { path: directory.path, name: value(input, 'name') }).then(readWorkspace);
    return show(workspace, '工作区  ' + workspaceLabel(workspace));
  }, [option('name', '工作区别名', '名称')]),
  command('workspace use', '<名称|ID|序号>', '切换当前工作区', one, async (context, input) => {
    const workspace = await workspaceName(context, firstArgument(input));
    context.focus(workspace, workspace.id === context.workspace?.id ? context.session : undefined);
    return show(workspace, '当前工作区  ' + workspaceLabel(workspace));
  }),
  command('session list', '[关键词]', '列出当前工作区会话，可按名称、ID 或用户消息搜索', [0, many], sessionList),
  command('session tree', '', '按主会话和子任务列出会话，可用同一序号切换', noArgs, (context, input) => sessionList(context, input, true)),
  command('session rename', '<新名称>', '重命名当前会话', [1, many], async (context, input) => {
    const session = await context.call('session.rename', { id: context.needSession().id, name: input.positional.join(' ') }).then(readSession);
    context.focus(context.needWorkspace(), session);
    return show({ id: session.id, name: session.name }, '已重命名  ' + identified(session));
  }),
  command('session move', '<工作区名称|ID|序号>', '将空闲且尚无轮次的主会话关联到其他工作区', one, async (context, input) => {
    const current = context.needSession();
    if (!canAssociateWorkspace(current)) throw new Error('只有未开始对话的空闲主会话可以更换工作区');
    const workspace = await workspaceName(context, firstArgument(input));
    const session = await context.call('session.associate', { id: current.id, workspace: workspace.id }).then(readSession);
    context.focus(workspace, session);
    return show({ id: session.id, name: session.name, workspaceId: workspace.id }, '已关联工作区  ' + workspace.name);
  }),
  command('session queue', '', '查看排队、待补充、未送达和待替换的消息', noArgs, context => {
    const session = context.needSession();
    const labels = { replacement: '替换', supplement: '补充', queued: '排队', goal: '目标', peer: '协作或提问', undelivered: '未送达' };
    const entries = pendingMessages(session).map(({ kind, id, position, input }, index) => ({
      number: index + 1, kind: labels[kind], id, position, requestId: input.requestId, paused: !!session.queuePaused,
      text: input.text, references: input.references }));
    const lines = entries.map(item => item.id + '  ' + item.kind + (item.position ? ' ' + item.position : '')
      + '  ' + [item.text, ...item.references.map(referenceLabel)].filter(Boolean).join(' · '));
    return show(entries, [session.queuePaused && '队列已暂停', lines.join('\n') || '当前没有排队消息'].filter(Boolean).join('\n'));
  }),
  command('session queue edit', '<消息ID> [新正文…]', '修改排队消息，保留引用和原位置，也可从标准输入读取', [1, many], (c, i) => changePending(c, i, 'edit')),
  command('session queue move', '<消息ID> <位置>', '移动到指定排队位置，从 1 开始', [2, 2], (c, i) => changePending(c, i, 'move')),
  command('session queue steer', '<消息ID>', '转为本轮补充', one, (c, i) => changePending(c, i, 'steer')),
  command('session queue withdraw', '<消息ID>', '撤回到草稿并保留已有内容', one, (c, i) => changePending(c, i, 'withdraw')),
  command('session queue remove', '<消息ID>', '移除指定消息', one, (c, i) => changePending(c, i, 'remove')),
  command('session queue recover', '<消息ID>', '将未送达的补充重新排队', one, (c, i) => changePending(c, i, 'recover')),
  command('session queue pause', '', '暂停后续消息，保留当前执行', noArgs, (c, i) => changePending(c, i, 'pause')),
  command('session queue resume', '', '继续处理排队消息', noArgs, (c, i) => changePending(c, i, 'resume')),
  command('session queue clear', '', '清空普通排队消息，保留本轮补充与目标', noArgs, (c, i) => changePending(c, i, 'clear')),
  command('session new', '', '切换到当前工作区的会话首页，首条发送时创建会话', noArgs, context => {
    const workspace = context.needWorkspace();
    context.focus(workspace);
    return show({ state: 'home', workspaceId: workspace.id }, '已回到会话首页 · ' + workspace.name);
  }),
  command('session use', '<名称|ID|序号>', '切换到当前工作区的指定会话', one, (context, input) => {
    const workspace = context.needWorkspace();
    const session = chosen(context, availableSessions(context), 'sessions:' + workspace.id,
      firstArgument(input), 'session list', '会话');
    context.focus(workspace, session);
    const count = pendingQuestions(session).length;
    const inputs = sessionInputs(context.snapshot, session).length;
    const label = '当前会话  ' + identified(session) + (count ? ' · ' + count + ' 组可回答 · mk que ls' : '')
      + (inputs ? ' · ' + inputs + ' 个工具等待输入 · mk ss in ls' : '');
    return reviewPending(context, input, session, label) ?? show({ id: session.id, name: session.name, workspaceId: workspace.id }, label);
  }),
  command('session shelve', '[名称|ID|序号]', '归档当前会话或当前工作区的指定会话', [0, 1], async (context, input) => {
    const workspace = context.needWorkspace();
    const [target] = input.positional;
    const session = target === undefined ? context.needSession()
      : chosen(context, availableSessions(context), 'sessions:' + workspace.id, target, 'session list', '会话');
    const { id, name } = await context.call('session.archive.add', { id: session.id }).then(readSession);
    context.profile.clearSession(context.snapshot.tree, id);
    return show({ id, name }, '已归档会话  ' + identified({ id, name }));
  }),
  command('session content list', '', '列出当前会话的轮次', noArgs, context => {
    const key = 'turns:' + requirePage(context);
    const turns = context.needSession().turns.map(turn => ({ id: turn.id, state: turn.status, input: turnLabel(turn) }));
    return list(context.numbered(key, turns), turn => stateLabel(turn.state) + '  ' + turn.input, '当前会话还没有轮次');
  }),
  command('session content', '[轮次…]', '默认查看最后一轮的对话和回复。可指定轮次，例如 mk ss ct 1。', [0, many], sessionContent,
    [option('tools', '仅用于 --json，附带工具输出预览'), option('full', '仅用于 --json，包含完整步骤、思考和工具记录')]),
  command('session output', '<资源ID>', '分页查看本会话的工具详细结果或输出文件', one, async (context, input) => {
    const session = context.needSession();
    const resource = firstArgument(input);
    const known = session.turns.some(turn => turn.steps.some(step => step.kind === 'assistant' && step.tools.some(({ result }) =>
      result?.detailResource === resource || result?.resources?.includes(resource) || result?.outputFiles?.some(file => file.resource === resource))));
    if (!known) throw new Error('找不到当前会话的工具输出，请用 mk ss ct --full --json 核对资源 ID');
    const result = await context.call('tool.invoke', { name: 'file_read', session: session.id,
      input: { resource, cursor: value(input, 'cursor'), maxBytes: 16_384 } }).then(readToolResult);
    if (!result.ok) throw new Error(result.text);
    const next = result.page?.nextCursor;
    return show(result, result.text + (next ? '\n下一页  mk ss output ' + resource + ' --cursor ' + next : ''));
  }, [option('cursor', '读取下一页', '游标')]),
  command('session status', '', '查询当前会话是否运行及所在轮次', noArgs, context => {
    const status = sessionStatus(context.session, context.snapshot);
    return show({ ...status, permission: context.permission() },
      stateLabel(status.state) + (status.turn ? ' · 第 ' + status.turn + ' 轮' : '') + (status.queued ? ' · 排队 ' + status.queued : '')
      + (status.queuePaused && status.state !== 'queue-paused' ? ' · 已暂停排队' : '')
      + (status.pendingSupplements ? ' · 待并入 ' + status.pendingSupplements : '')
      + (status.undelivered ? ' · 未送达 ' + status.undelivered : '')
      + (status.questions ? ' · ' + status.questions + ' 组可回答 · mk que ls' : ''));
  }),
  command('session wait', '', '等待当前轮次，目标执行中则跟随检查与自动续跑直到结束或需要处理', noArgs,
    (context, input) => waitForSession(context, input, context.needSession())),
  composerCommand('session retry', '', '从当前会话最后一个失败的模型步骤继续生成', noArgs, async (context, input) => {
    requireObservation(context);
    const session = context.needSession();
    const turn = resumableTurn(session);
    if (!turn) {
      const last = session.turns.at(-1);
      if (last && turnOutcomeLabel(last) === 'turnUncertain') throw new Error('工具操作结果无法确认，已阻止重跑。请先检查文件和执行结果。');
      throw new Error('当前会话没有可继续生成的轮次');
    }
    const { selection } = context.modelContext();
    const requestId = randomUUID();
    const receipt = await submitOnce(context, requestId, signal => context.client.call('message.retry',
      { session: session.id, turnId: turn.id, requestId, model: selection }, signal).then(readReceipt));
    return waitForReply(context.client, receipt, input.json, context.signal);
  }),
  command('session stop', '', '停止当前会话的活动轮次', noArgs, async context => {
    const session = context.needSession();
    if (!session.activeTurnId && !checkingGoal(session)) return show(sessionStatus(session), '当前会话没有活动轮次');
    const updated = await context.call('session.stop', { session: session.id, turnId: session.activeTurnId }).then(readSession);
    const status = sessionStatus(updated);
    return show(status, stateLabel(status.state));
  }),
  command('session permission', '[read-only|approval|full]',
    '省略参数时查看权限模式。ro 为只读，ask 为授权，full 为完全。', [0, 1], async (context, input) => {
    const [selected] = input.positional;
    if (!selected) return show({ permission: context.permission() }, '权限模式  ' + context.permission());
    const review = reviewPending(context, input);
    if (review) return review;
    const mode = parsePermission(selected);
    if (context.session) await context.call('session.permissionMode', { session: context.session.id, mode });
    else {
      const page = requirePage(context);
      context.profile.update(context.snapshot.tree, next => { next.permissions[page] = mode });
    }
    return show({ permission: mode }, '权限模式  ' + mode);
  }),
  command('session model list', '', '列出当前提供商的模型', noArgs, context => {
    const { provider, models, model } = currentProvider(context);
    return list(context.numbered(modelKey(provider.id), models), item =>
      item.id + (item.label !== item.id ? ' · ' + item.label : '') + (item.id === model?.id ? ' · 当前' : ''), '当前提供商没有模型');
  }),
  composerCommand('session model use', '<模型ID|序号>', '为当前会话页选择模型', one, (context, input) => {
    const page = requirePage(context);
    const { models, provider, selection } = currentProvider(context);
    const model = chosen(context, models.map(item => ({ ...item, name: item.label })), modelKey(provider.id),
      firstArgument(input), 'session model list', '模型');
    context.profile.update(context.snapshot.tree, next => {
      const prior = next.choices[page];
      const thinking = prior?.providerId === provider.id && prior.modelId === model.id ? prior.thinking
        : selection?.modelId === model.id ? selection.thinking : null;
      next.choices[page] = { providerId: provider.id, modelId: model.id, ...(thinking !== undefined && { thinking }) };
    });
    return show({ providerId: provider.id, modelId: model.id }, '当前模型  ' + model.id);
  }),
  command('session thinking list', '', '列出当前模型可用的思考档位', noArgs, context => {
    const { provider, model, selection, choices } = effortChoices(context);
    const selected = choices.find(item => item.thinking && sameThinking(item.thinking, selection?.thinking))?.id ?? 'default';
    return list(context.numbered(thinkingKey(provider.id, model.id), choices), item =>
      item.label + (item.id === 'default' && model.thinking.defaultLevel ? ' (' + model.thinking.defaultLevel + ')' : '')
      + (item.id === selected ? ' · 当前' : ''), '当前模型使用默认思考档位');
  }),
  composerCommand('session thinking use', '<档位|序号>', '为当前会话页选择思考档位', one, (context, input) => {
    const page = requirePage(context);
    const { provider, model, choices } = effortChoices(context);
    const { id } = context.selector(thinkingKey(provider.id, model.id), firstArgument(input), 'session thinking list');
    const effort = choices.find(item => item.id === id);
    if (!effort) throw new Error('当前模型不支持思考档位 ' + id);
    context.profile.update(context.snapshot.tree, next => {
      next.choices[page] = { providerId: provider.id, modelId: model.id, thinking: effort.thinking ?? null };
    });
    return show({ thinking: effort.thinking ?? null }, '当前思考档位  ' + effort.label);
  }),
  command('sysprompt list', '', '列出系统提示词，标出当前选择和默认项', noArgs, async context => {
    const current = await currentPrompt(context);
    const entries = context.snapshot.templates.map(item => {
      const selected = item.id === current.id;
      return { ...(selected ? current : systemPromptOption(item)), purpose: item.purpose, category: item.category, current: selected };
    });
    return list(context.numbered('sysprompts', entries), entry => identified(entry)
      + (entry.isDefault ? ' · 默认' : '') + (entry.current ? ' · 当前' : '')
      + (!entry.available ? ' · 当前语言不可用' : entry.purpose ? '  ' + firstLine(entry.purpose) : ''), '没有可用的系统提示词');
  }),
  command('sysprompt use', '<名称|ID|序号>', '在会话首页为新会话选择系统提示词', one,
    (context, input) => selectPrompt(context, firstArgument(input))),
  command('sysprompt show', '', '查看当前系统提示词', noArgs, showPrompt, [option('body', '同时显示提示词原文')]),
  command('sysprompt reset', '', '在会话首页恢复默认系统提示词', noArgs, context => selectPrompt(context)),
  command('archive list', '', '列出归档会话及其工作区和归档时间', noArgs, context => {
    const clock = new Intl.DateTimeFormat('zh-CN', {
      year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', hourCycle: 'h23',
    });
    return list(context.numbered('archives', archivedSessions(context)), entry => {
      const at = Date.parse(entry.archivedAt);
      return identified(entry) + ' · ' + (entry.workspaceName ?? '未分配工作区')
        + ' · ' + (Number.isFinite(at) ? clock.format(at) : entry.archivedAt);
    }, '没有归档会话');
  }),
  command('archive show', '<ID|序号>', '只读查看归档会话的全部轮次', one, async (context, input) => {
    const item = chosen(context, archivedSessions(context), 'archives', firstArgument(input), 'archive list', '归档会话', () => false);
    return sessionContent(context, { ...input, positional: [] }, await context.call('session.archive.show', { id: item.id }).then(readSession));
  }, [option('full', '显示思考和工具输出')]),
  command('archive restore', '<ID|序号>', '还原到原工作区', one, (context, input) => changeArchive(context, input, 'restore')),
  command('archive delete', '<ID|序号>', '永久删除归档会话', one, (context, input) => changeArchive(context, input, 'delete')),
  composerCommand('message edit', '', '将上一条开轮用户消息及引用载入草稿。发送时替换原轮次，清空草稿可取消', noArgs, async context => {
    context.needSession();
    const draft = await context.call('draft.copy', context.draftTarget()).then(readDraft);
    return show(draft, ['正在编辑上一条消息 · mk msg send 替换原轮次 · mk msg clear 取消', draft.body,
      ...draft.references.map(referenceDescription)].join('\n'));
  }),
  composerCommand('message steer', '[正文…]', '补充当前轮并立即返回，省略正文时使用草稿', [0, many], (context, input) => send(context, input, true)),
  composerCommand('message queue', '[正文…]', '添加到队尾并立即返回，省略正文时使用草稿', [0, many], (context, input) => send(context, input, false, true)),
  composerCommand('message send', '', '发送当前草稿并等待回复，带 ^goal 标记时等待目标检查和自动续跑', noArgs, send),
  composerCommand('message clear', '', '清空草稿及其引用、^goal 标记和首页系统提示词选择', noArgs, async context =>
    show(await context.call('draft.clear', context.draftTarget()), '已清空草稿')),
  command('message', '[正文…]', '输入或查看当前消息草稿', [0, many], async (context, input) => {
    const fromStdin = input.flags.has('from-stdin');
    if (fromStdin && input.positional.length) throw new Error('正文可用参数或 --from-stdin 提供一次');
    if (fromStdin || input.positional.length) {
      const review = reviewPending(context, input);
      if (review) return review;
      const body = fromStdin ? await readStdin() : input.positional.join(' ');
      const result = await context.call('draft.edit', { ...context.draftTarget(), body }).then(readDraft);
      return show({ body: result.body, directive: result.directive, version: result.version, copyFrom: result.copyFrom },
        result.copyFrom ? '已保存草稿正文 · 发送将替换上一轮' :
        result.directive ? '已保存草稿正文 · ^goal' : '已保存草稿正文');
    }
    const draft = await context.draft();
    const references = draftReferences(context, draft.references);
    const text = (draft.copyFrom ? '编辑上一条消息 · 发送时替换原轮次\n' : '') + (draft.directive ? '^goal\n' : '') + (draft.body || '草稿正文为空');
    const systemPrompt = draft.template ? selectedSystemPrompt(context.snapshot, context.session, draft.template) : undefined;
    return show({ body: draft.body, directive: draft.directive, references, version: draft.version, copyFrom: draft.copyFrom, systemPrompt },
      [text, ...(systemPrompt ? ['系统提示词  ' + systemPrompt.name + (systemPrompt.available ? '' : ' · 不可用')] : []),
        ...(references.length ? ['引用\n' + references.map(item => item.number + '. ' + referenceDescription(item.reference)).join('\n')] : [])].join('\n\n'));
  }, [option('from-stdin', '从标准输入读取正文')]),
  command('reference list', '', '列出当前草稿的引用', noArgs, async context =>
    list(draftReferences(context, (await context.draft()).references), item => referenceDescription(item.reference), '当前草稿没有引用')),
  composerCommand('reference skill', '<技能ID|序号>', '在当前草稿中使用技能', one, async (context, input) => {
    const skill = chosen(context, await skillCatalog(context), 'skills', firstArgument(input), 'skill list', '技能', () => false);
    return attachReference(context, { kind: 'skill', id: skill.id, name: skill.name });
  }),
  composerCommand('reference remove', '<路径|ID|序号>', '从当前草稿移除指定引用', one, async (context, input) => {
    const draft = await context.draft();
    const { id, exact } = context.selector('references:' + requirePage(context), firstArgument(input), 'reference list');
    let matches = draft.references.filter(ref => referenceKey(ref) === id
      || (!exact && (('id' in ref && ref.id === id) || ('path' in ref && ref.path === id))));
    if (!exact && !matches.length) {
      const { path } = await resolveReference(context, id).catch(() => ({ path: undefined }));
      matches = draft.references.filter(ref => path && 'path' in ref && ref.path === path);
    }
    const reference = matches[0];
    if (!reference || matches.length !== 1) throw new Error(matches.length ? '有多个匹配引用，请使用列表序号' : '当前草稿没有该引用');
    await context.call('draft.detach', { ...context.draftTarget(), keys: [referenceKey(reference)], version: draft.version });
    return show({ removed: referenceKey(reference) }, '已移除引用');
  }),
  composerCommand('reference', '<文件或目录>', '向当前草稿添加引用，相对路径以工作区为准', one, async (context, input) =>
    attachReference(context, await resolveReference(context, firstArgument(input)))),
  ...(['list', 'inspect', 'scan', 'install', 'enable', 'disable', 'uninstall', 'invoke'] as const).map(operation => {
    const fromPath = ['inspect', 'install', 'scan'].includes(operation);
    const descriptions = {
      list: '列出各版本、依赖、权限和生效状态', inspect: '检查目录、.growth 归档或 HTTPS 来源',
      scan: '扫描目录和已挂载的开发目录', install: '安装已核对摘要的 Growth', enable: '启用指定版本',
      disable: '停用指定版本', uninstall: '卸载已停用的版本', invoke: '调用 Growth 公开的操作或视图',
    };
    const usage = operation === 'list' ? '' : operation === 'scan' ? '[目录]' : fromPath ? '<来源>'
      : operation === 'invoke' ? '<Growth ID> <动作> [JSON]' : '<制品摘要>';
    return command('growth ' + operation, usage, descriptions[operation],
      operation === 'list' ? noArgs : operation === 'scan' ? [0,1] : operation === 'invoke' ? [2,3] : one, async (context, input) => {
        const [first, action, body] = input.positional;
        const path = fromPath && first ? context.remote || /^https:\/\//iu.test(first) ? first : resolve(first) : undefined;
        const data = await context.call('growth.' + operation, operation === 'invoke'
          ? { growth: first, action, input: body && parseJson(body) }
          : { path, evidence: fromPath ? value(input, 'digest') : first, replace: value(input, 'replace'),
            development: input.flags.has('dev'), trust: input.flags.has('trust'), grant: input.flags.has('grant'), enable: !input.flags.has('inactive') });
        return show(data, JSON.stringify(data, null, 2));
      }, [
        ...(operation === 'install' ? [option('digest', '经核对的制品摘要', 'SHA-256'), option('trust', '允许同进程执行和完整宿主访问'),
          option('grant', '授予已检查的受限进程环境权限'), option('inactive', '仅安装，不启用')] : []),
        ...(['install','inspect'].includes(operation) ? [option('dev', '挂载本地开发目录')] : []),
        ...(['enable','install'].includes(operation) ? [option('replace', '允许替换当前选中版本', '原摘要')] : []),
      ]);
  }),
  command('skill list', '', '列出技能。用 mk ref sk <序号> 加入当前草稿。', noArgs, async context =>
    list(context.numbered('skills', await skillCatalog(context)), skill =>
      identified(skill) + (skill.description ? ' · ' + firstLine(skill.description) : ''), '没有可用技能')),
  command('provider list', '', '列出已保存的提供商连接', noArgs, async (context, input) => {
    const connected = providerList(context);
    const current = context.modelContext().providerId;
    const presets = input.flags.has('all') ? (await context.call('provider.catalog').then(readProviderCatalog)).presets
      .filter(preset => !connected.some(item => item.id === preset.id || item.presetId === preset.id)) : [];
    const entries = [...connected.map(item => ({ ...item, connected: true })), ...presets.map(({ id, name, protocol }) =>
      ({ id, name, protocol, connected: false }))];
    return list(context.numbered(providerKey, entries), item => (current === item.id ? '● ' : '') + identified(item) + ' · ' + item.protocol
      + (item.connected ? ' · 已连接' : ' · 未连接'), '没有已连接的提供商，用 mk prov ls --all 查看内置选项');
  }, [option('all', '同时列出尚未连接的内置提供商，可按序号用 mk prov link 连接')]),
  command('provider test', '[名称|ID|序号]', '测试已保存的连接，默认当前提供商', [0, 1], async (context, input) => {
    const provider = input.positional.length ? chosen(context, providerList(context), providerKey, firstArgument(input),
      'provider list', '提供商') : currentProvider(context).provider;
    const current = context.modelContext();
    const result = await context.call('provider.test', { id: provider.id,
      modelId: provider.id === current.providerId ? current.model?.id : undefined }).then(reader(shape({ modelId: text })));
    return show({ id: provider.id, ...result }, '连接测试通过  ' + provider.name + ' · ' + result.modelId);
  }),
  command('provider use', '<名称|ID|序号>', '为当前会话页切换提供商', one, (context, input) => {
    const page = requirePage(context);
    const provider = chosen(context, providerList(context), providerKey, firstArgument(input), 'provider list', '提供商',
      (item, reference) => item.name === reference || item.presetId === reference);
    const previous = context.modelContext().provider;
    context.profile.update(context.snapshot.tree, next => {
      if (previous?.id !== provider.id || !next.choices[page]) next.choices[page] = { providerId: provider.id };
    });
    return show({ providerId: provider.id }, '当前提供商  ' + identified(provider));
  }),
  command('provider link', '<提供商> [API-Key]', '验证并保存提供商连接，支持自定义地址和协议', [1, 2], link, [
    option('key-stdin', '从标准输入读取 API Key'),
    option('url', '自定义 API 地址', 'URL'),
    option('protocol', '请求协议', '协议'),
    option('model', '用于验证连接的模型', '模型ID'),
    option('name', '显示名称', '名称'),
  ]),
  command('question list', '', '列出本会话可回答的提问组', noArgs, listQuestions),
  composerCommand('question skip', '<ID|序号>', '跳过一整组提问', one, (context, input) =>
    answerQuestions(context, input.json, input.positional[0], true)),
  command('question answer', '[ID|序号]', '逐题回答或跳过后整组提交。省略序号时从第一组开始。', [0, 1], async (context, input) =>
    reviewPending(context, input) ?? answerQuestions(context, input.json, input.positional[0], false,
      input.flags.has('from') ? { answers: await readJsonInput(input) } : undefined),
    [option('from', '按题目顺序提供 JSON 回答数组，null 表示跳过该题', 'JSON 文件或 -')]),
  command('approval pending', '', '列出当前会话待处理的授权', noArgs, context => {
    context.needSession();
    const entries = context.numbered('pending:' + requirePage(context), [...pendingApprovals(context.session, context.snapshot)]);
    return list(entries, item => item.connection ? '连接外部终端 · ' + item.application : item.tool + '  ' + item.targets.map(target => approvalTargetLabel(target)).join(' · '), '当前会话没有待授权请求');
  }),
  command('approval allow', '<ID|序号>', '批准当前会话的授权请求', one, (context, input) => decide(context, input, 'allow'),
    [option('target', '授权目标', 'file|directory|operation'), approvalScopeOption]),
  command('approval deny', '<ID|序号>', '拒绝当前会话的授权请求', one, (context, input) => decide(context, input, 'deny')),
  command('approval list', '', '列出已保存的授权', noArgs, (context, input) => {
    const scope = approvalScope(input);
    if (scope === 'session') context.needSession();
    const key = scope === 'workspace' ? 'workspace-approvals:' + context.needWorkspace().id : 'approvals:' + requirePage(context);
    return list(context.numbered(key, savedApprovals(context, scope)), item =>
      item.tool + '  ' + item.target.kind + '  ' + (item.target.label ?? item.target.value),
      scope === 'workspace' ? '当前工作区没有已保存的授权' : '当前会话没有已保存的授权');
  }, [approvalScopeOption]),
  command('approval revoke', '<ID|序号>', '撤销已保存的授权', one, async (context, input) => {
    const scope = approvalScope(input);
    const sessionId = scope === 'session' ? context.needSession().id : undefined;
    const key = scope === 'workspace' ? 'workspace-approvals:' + context.needWorkspace().id : 'approvals:' + requirePage(context);
    const { id } = context.selector(key, firstArgument(input), scope === 'workspace' ? 'approval list --scope workspace' : 'approval list');
    if (!savedApprovals(context, scope).some(rule => rule.id === id)) {
      throw new Error(scope === 'workspace' ? '当前工作区没有该授权条目' : '当前会话没有该授权条目');
    }
    const result = await context.call('approval.revoke', { id, sessionId });
    return show(result, '已撤销授权');
  }, [approvalScopeOption]),
  command('start', '', '在后台启动本机运行端，或将运行中的服务转为常驻', noArgs, undefined, [
    option('host', '监听地址，默认 127.0.0.1', '地址'),
    option('port', '默认 4321，0 表示分配端口', '端口'),
    option('cert', 'TLS 证书', '路径'),
    option('tls-key', 'TLS 私钥', '路径'),
  ]),
  command('stop', '', '停止本机运行端并等待它退出'),
  command('connect', '[SSH 主机]', '为当前终端连接远端，省略主机时列出已保存的主机', [0, 1]),
  command('disconnect', '', '断开当前终端的远程连接并切回本机'),
  command('tui', '', '打开交互式终端工作台'),
];
