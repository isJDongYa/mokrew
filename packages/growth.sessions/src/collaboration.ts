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
import { positive } from '@mokrew/contracts/file-text';
import type { AssistantStep, Session, Source, ToolResult, Turn } from '@mokrew/contracts/schema';
import { optionalString, string, turnRequestId } from '@mokrew/contracts/schema';
import type { PreparedTool, ToolContext } from '@mokrew/contracts/tool';
import { StaleToolError, tool } from '@mokrew/contracts/tool';
import { searchSessions } from './session-search.js';
import type { Sessions } from './sessions.js';

type Args = Record<string, unknown>;
type Target = (reference: unknown, context: ToolContext) => Session;
type Prepare = (args: Args, context: ToolContext) => PreparedTool;
type Action = (args: Args, context: ToolContext) => ToolResult | Promise<ToolResult>;

const text = { type: 'string' };
const integer = { type: 'integer', minimum: 1 };
const references = { type: 'array', items: { type: 'object', properties: {
  kind: { type: 'string', enum: ['resource', 'file', 'directory', 'skill'] }, id: text, path: text,
}, required: ['kind'], additionalProperties: false } };
const transcriptFields = { session: text, turnId: text, start: integer, limit: { ...integer, maximum: 20 } };
const waitFields = { session: text, request: text, turnId: text, timeoutMs: { ...integer, maximum: 300_000 } };

function result(value: unknown): ToolResult {
  return { ok: true, text: JSON.stringify(value), value };
}

function source(context: ToolContext): Source {
  return { kind: 'session', sessionId: context.session.id, turnId: context.turnId };
}

function renderAssistant(step: AssistantStep) {
  return step.content?.map(block => block.type === 'text' ? block.text : '[' + block.name + ' · resource=' + block.resource + ']'
    + (block.transcript ? ' ' + block.transcript : '')).join('\n') ?? step.text;
}

function transcript(target: Session, args: Args) {
  const exact = optionalString(args.turnId, '轮次 ID');
  const limit = Math.min(positive(args.limit, 5, '轮次数量'), 20);
  const start = exact ? target.turns.findIndex(turn => turn.id === exact) : positive(args.start,
    Math.max(1, target.turns.length - limit + 1), '起始轮次') - 1;
  if (start < 0) throw new Error('找不到指定轮次');
  const selected = target.turns.slice(start, start + (exact ? 1 : limit));
  const turns = selected.map((turn, index) => ({
    id: turn.id, number: start + index + 1, status: turn.status,
    startedAt: turn.startedAt, endedAt: turn.endedAt, input: turn.input,
    steps: turn.steps.flatMap<{ role: string; text: string }>(step => step.kind === 'supplement' ? [{ role: 'input', ...step.input }]
      : step.text || step.content?.length ? [{ role: 'assistant', text: renderAssistant(step) }] : []),
  }));
  return { sessionId: target.id, name: target.name, total: target.turns.length,
    nextStart: !exact && start + turns.length < target.turns.length ? start + turns.length + 1 : undefined, turns };
}

function replies(turn?: Turn) {
  return turn?.steps.flatMap(step => step.kind === 'assistant' && (step.text || step.content?.length) ? [renderAssistant(step)] : []) ?? [];
}

export function installSessionTools(owner: Sessions): void {
  const waitingFor = new Map<string, string>();
  const add = (name: string, description: string, fields: Args, required: string[], prepare: Prepare, readOnly = false) => {
    owner.toolkit.register({ ...tool(name, description, fields, required, (args, context) => {
      if (Object.keys(args).some(key => !Object.hasOwn(fields, key))) throw new Error('调用包含未定义的参数');
      return prepare(args, context);
    }, readOnly), rootSessionOnly: true, enabled: context => context?.entry !== 'peer' });
  };
  const register = (name: string, description: string, fields: Args, required: string[], action: Action, readOnly = false) => {
    add(name, description, fields, required, (args, context) => ({
      canRetry: readOnly,
      execute: () => { context.signal.throwIfAborted(); return action(args, context) },
    }), readOnly);
  };
  const get = (reference: unknown) => {
    const name = string(reference, '目标会话');
    try { return owner.get(name) }
    catch (cause) {
      throw new Error('未找到唯一目标会话，请用 session_search 查询并核对候选后使用返回的 id，不要要求用户提供 ID', { cause });
    }
  };
  const peer: Target = (reference, context) => {
    const target = get(reference);
    if (target.parentId || target.id === context.session.id) throw new Error('平级操作需要指定另一个普通会话');
    return target;
  };
  const child: Target = (reference, context) => {
    const target = get(reference);
    if (target.parentId !== context.session.id) throw new Error('只能操作自己的直属子会话');
    return target;
  };
  const overview = (row: ReturnType<Sessions['tree']>[number]) => ({
    ...row, status: row.active ? row.status ?? 'running' : row.queued ? 'queued' : row.status ?? 'idle',
  });

  const send = (targetFor: Target, delegation: boolean): Action => async (args, context) => {
    const target = targetFor(args.session, context);
    const receipt = await owner.submit({ session: target.id, text: args.text, references: args.references }, source(context),
      delegation, undefined, context.signal);
    return result({ ...receipt, name: target.name });
  };

  const waitFor = (targetFor: Target): Action => async (args, context) => {
    const request = optionalString(args.request, '请求 ID');
    const turnId = optionalString(args.turnId, '轮次 ID');
    const session = optionalString(args.session, '目标会话');
    if (request && turnId) throw new Error('请选择请求 ID 或轮次 ID');
    const receipt = request ? owner.status(request) : undefined;
    const target = targetFor(session ?? receipt?.session.id, context);
    if (receipt && receipt.session.id !== target.id) throw new Error('请求不属于指定会话');
    const turn = turnId ? target.turns.find(item => item.id === turnId) : target.turns.find(item => item.id === target.activeTurnId);
    if (turnId && !turn) throw new Error('找不到指定轮次');
    const latest = target.turns.at(-1);
    const requestId = request ?? (turn ? turnRequestId(turn) : undefined) ?? target.queue[0]?.requestId ?? (latest ? turnRequestId(latest) : undefined);
    if (!requestId) return result({ sessionId: target.id, status: 'idle', replies: [] });

    const read = (state: ReturnType<Sessions['status']>) => ({
      sessionId: target.id, requestId, turnId: state.turn?.id, status: state.receipt.state,
      turnStatus: state.turn?.status, replies: replies(state.turn),
    });
    const initial = receipt ?? owner.status(requestId);
    if (['complete', 'failed', 'cancelled', 'applied'].includes(initial.receipt.state)) return result(read(initial));
    for (let cursor: string | undefined = target.id; cursor; cursor = waitingFor.get(cursor)) {
      if (cursor === context.session.id) throw new Error('会话等待形成循环');
    }
    const timeout = new AbortController();
    const duration = Math.min(positive(args.timeoutMs, 60_000, '等待毫秒数'), 300_000);
    const timer = setTimeout(() => timeout.abort(new Error('等待超时')), duration);
    waitingFor.set(context.session.id, target.id);
    try {
      return result(read(await owner.waitRequest(requestId, AbortSignal.any([context.signal, timeout.signal]))));
    } catch (error) {
      context.signal.throwIfAborted();
      if (!timeout.signal.aborted) throw error;
      return result({ ...read(owner.status(requestId)), timedOut: true });
    } finally {
      clearTimeout(timer);
      waitingFor.delete(context.session.id);
    }
  };

  const stopTurn = (targetFor: Target): Prepare => (args, context) => {
    const turnId = string(args.turnId, '要停止的轮次 ID');
    // Preparation also runs when an approval is accepted. Never save a rule
    // for a turn that has ended while the user was reviewing the request.
    const activeTarget = (reference: unknown) => {
      const target = targetFor(reference, context);
      if (target.activeTurnId !== turnId) throw new StaleToolError('目标轮次已结束或变化');
      return target;
    };
    const target = activeTarget(args.session);
    const workspace = owner.store.read().workspaces.find(item => item.id === target.workspaceId);
    return {
      canRetry: false,
      approvalTargets: [{ kind: 'operation', value: target.id + ':' + turnId,
        label: workspace ? workspace.name + ' · ' + target.name : target.name }],
      execute: async () => {
        context.signal.throwIfAborted();
        activeTarget(target.id);
        const session = await owner.stop(target.id, '停用', turnId);
        const stopped = session.turns.find(turn => turn.id === turnId)?.status === 'stopped';
        return result({ sessionId: target.id, turnId, name: target.name, stopped });
      },
    };
  };

  register('session_search', '按名称、片段或关键词查找其他未归档会话，可按工作区名称或 ID 筛选。核对工作区、更新时间和摘要后，用返回的 id 读取会话。重名不确定时请用户用名称或上下文区分。',
    { query: text, workspace: text, start: integer, limit: { ...integer, maximum: 12 } }, ['query'],
    (args, context) => result(searchSessions(owner.store.read(), context.session, args)), true);
  register('session_tree', '查看所有工作区中普通会话和子会话的状态、父会话 ID 和当前轮次。', {}, [], () => result({
    workspaces: owner.store.read().workspaces.map(({ id, name }) => ({ id, name })),
    sessions: owner.tree().map(overview),
  }), true);
  register('session_read_turns', '按轮次读取任意当前会话的聊天内容，包括跨工作区和子会话。可传轮次 ID 或从 1 开始的序号。',
    transcriptFields, ['session'], args => result(transcript(get(args.session), args)), true);
  register('session_send', '向其他普通会话（可跨工作区）发送协作消息并返回请求 ID。按接收方的队列及权限执行。',
    { session: text, text, references }, ['session'], send(peer, false));
  register('session_wait', '等待另一普通会话的指定请求、指定轮次或当前轮次。返回状态与回复，超时可继续等待。',
    waitFields, [], waitFor(peer), true);
  register('session_create', '在指定工作区创建独立普通会话，可提交首条协作消息。使用默认系统提示词，只有用户明确指定模板时才传模板名或 ID。',
    { name: text, workspace: text, text, references, template: text }, [], async (args, context) => {
      const template = optionalString(args.template, '模板');
      const turn = context.session.turns.find(item => item.id === context.turnId);
      if (template && turn?.input.source.kind !== 'user' && !turn?.steps.some(step => step.kind === 'supplement' && step.input.source.kind === 'user')) {
        throw new Error('模板选择须来自本轮用户的明确要求');
      }
      const options = { name: args.name, workspace: args.workspace, template, language: context.session.promptLanguage };
      if (args.text !== undefined || args.references !== undefined) {
        return result(await owner.submit({ ...options, text: args.text, references: args.references }, source(context),
          false, undefined, context.signal));
      }
      if (!turn || turn.id !== owner.get(context.session.id).activeTurnId) throw new Error('发起轮次已结束');
      const session = owner.create(options);
      return result({ sessionId: session.id, name: session.name, workspaceId: session.workspaceId });
    });
  add('session_stop', '仅在用户明确要求时，停止另一普通会话的指定活动轮次。',
    { session: text, turnId: text }, ['session', 'turnId'], stopTurn(peer));

  register('subtask_list', '查看自己委派的直属子会话和各自的执行状态。', {}, [],
    (_args, context) => result(owner.tree().filter(row => row.parentId === context.session.id).map(overview)), true);
  register('subtask_read_turns', '按轮次查看自己直属子会话的任务与回复。', transcriptFields, ['session'],
    (args, context) => result(transcript(child(args.session, context), args)), true);
  register('subtask_create', '把一个具体任务交给自己的子会话。为该任务提供简明标题、专用系统提示词和任务正文，需要时传入引用。',
    { name: text, systemPrompt: text, text, references }, ['name', 'systemPrompt', 'text'], async (args, context) => result(await owner.submit({
      name: args.name, systemPrompt: string(args.systemPrompt, '子任务系统提示词'), text: string(args.text, '子任务正文'),
      references: args.references,
    }, source(context), true, undefined, context.signal)));
  register('subtask_send', '给自己的直属子会话补充同一任务需要的资料，返回请求 ID。',
    { session: text, text, references }, ['session'], send(child, true));
  register('subtask_wait', '等待自己的直属子会话完成，返回状态与回复。超时可继续等待。', waitFields, [], waitFor(child), true);
  add('subtask_stop', '停止自己的直属子会话的指定活动轮次。', { session: text, turnId: text }, ['session', 'turnId'], stopTurn(child));
}
