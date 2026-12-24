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
import { isMessageReceipt, isReceipt, isSessionGoal } from '@mokrew/contracts/action-results';
import { choice, finite, flag, nullable, optional, reader, shape, strings, text } from '@mokrew/contracts/response-checks';
import { readSnapshot } from '@mokrew/workbench/action-results';
import { setTimeout as delay } from 'node:timers/promises';
import type { ApprovalTarget, Receipt, Session, SessionGoal, ToolAuthorization, Turn } from '@mokrew/contracts/schema';
import type { LiveDiagnostic } from '@mokrew/contracts/diagnostics';
import { diagnosticMessage, sendConfirmationMs } from '@mokrew/contracts/diagnostics';
import { pendingMessages } from '@mokrew/contracts/pending';
import { checkingGoal, sessionPermissionMode } from '@mokrew/contracts/schema';
import { executionElapsed, executionLabel } from '@mokrew/workbench/tool-ui';
import { sessionInputs, terminalReply, turnEndTime, turnOutcomeLabel } from '@mokrew/workbench/session-ui';
import { approvalForSession } from '@mokrew/workbench/approval-ui';
import { say, type Label, type Snapshot } from '@mokrew/workbench/workbench-ui';
import { connectionInterrupted, type Client } from '@mokrew/tree/transport';
import { ApprovalPrompt } from './approval-prompt.js';
import { pendingQuestions } from '@mokrew/contracts/questions';

export interface Result {
  data: unknown;
  text?: string;
  notice?: string;
  exit?: number;
}

export interface RequestState {
  receipt: Receipt;
  sessionId: string;
  turn?: Turn;
}

interface Progress {
  receipt: Receipt;
  status?: Turn['status'];
  stage?: Turn['stage'];
  startedAt?: string;
  thinking?: boolean;
  toolName?: string;
  reviewId?: string;
  questionIds?: string[];
  blocked?: boolean;
  waitingForRestart?: boolean;
  queuePaused?: boolean;
  diagnostic?: LiveDiagnostic;
  goal?: SessionGoal | null;
}

const readRequest = reader(isMessageReceipt, 'message receipt');
const readUpdate = reader(shape<Progress>({
  receipt: isReceipt, status: optional(choice('running', 'waiting', 'stopping', 'stopped', 'failed', 'complete')),
  stage: optional(choice('model', 'tools')), startedAt: optional(text), thinking: optional(flag), toolName: optional(text),
  reviewId: optional(text), questionIds: optional(strings), blocked: optional(flag), waitingForRestart: optional(flag), queuePaused: optional(flag),
  diagnostic: optional(shape({
    scope: shape({ sessionId: text, turnId: optional(text), requestId: optional(text) }),
    level: choice('error', 'warning', 'info'), code: text, message: text, sequence: finite, expiresAt: optional(finite),
    action: optional(choice('retry-generation', 'configure-model')), untilCleared: optional(choice(true)),
  })),
  goal: optional(nullable(isSessionGoal)),
}), 'message progress');

export function turnOutcome(turn?: Turn) {
  const key = turn && turnOutcomeLabel(turn);
  return key && say('zh-CN', key);
}

export function activeTurn(session?: Session) {
  return session?.turns.find(turn => turn.id === session.activeTurnId);
}

export function sessionStatus(session?: Session, snapshot?: Snapshot) {
  const active = activeTurn(session);
  const latest = active ?? session?.turns.at(-1);
  const goalActive = session?.goal?.status === 'active';
  const pending = session ? pendingMessages(session) : [];
  return {
    state: !session ? 'home' : approvalForSession(snapshot, session) ? 'waiting' : checkingGoal(session) ? 'checking-goal'
      : active?.status ?? (session.queuePaused && !session.replacement ? 'queue-paused' : session.queue.length || session.replacement ? 'queued' : goalActive ? 'running' : latest?.status ?? 'idle'),
    running: Boolean(active || session?.queue.length && !session.queuePaused || session?.replacement || goalActive && !session?.queuePaused),
    queuePaused: Boolean(session?.queuePaused),
    pendingSupplements: pending.filter(item => item.kind === 'supplement').length,
    undelivered: pending.filter(item => item.kind === 'undelivered').length,
    turn: session && latest ? session.turns.indexOf(latest) + 1 : null,
    turnId: latest?.id ?? null,
    queued: (session?.queue.length ?? 0) + Number(Boolean(session?.replacement)),
    permission: sessionPermissionMode(session ?? {}),
    activeModel: active?.model ?? null,
    questions: pendingQuestions(session).length,
  };
}

export function pendingApprovals(session?: Session, snapshot?: Snapshot) {
  const connection = approvalForSession(snapshot, session)?.connection;
  if (connection) return [{ id: connection.id, once: true, tool: 'external_terminal_connect',
    application: connection.application.name, targets: [], connection: true as const }];
  const turn = activeTurn(session);
  if (turn?.status !== 'waiting' || session?.replacement) return [];
  return turn.steps.flatMap(step => step.kind === 'assistant' ? step.tools.flatMap(call => {
    const request = call.authorization;
    return call.state === 'permission' && request && !request.decision ? [{
      ...request, connection: false as const, turnId: turn.id, callId: call.id, tool: call.name,
    }] : [];
  }) : []);
}

export function approvalTarget(request: ToolAuthorization, target?: string): ApprovalTarget['kind'] {
  if (target === 'file' || target === 'directory' || target === 'operation') return target;
  if (target !== undefined) throw new Error('授权目标可选 file、directory 或 operation');
  if (request.targets.some(item => item.kind === 'file')) return 'file';
  return request.targets.some(item => item.kind === 'directory') ? 'directory' : 'operation';
}

export function replyText(turn?: Turn): string {
  const last = turn?.steps.findLast(step => step.kind === 'assistant' && !step.tools.length && step.text.trim());
  const media = turn?.steps.flatMap(step => step.kind !== 'assistant' ? [] : step.content?.flatMap(part => part.type === 'text'
    ? [] : [`[${part.name} · resource=${part.resource}]${part.transcript ? ' ' + part.transcript : ''}`]) ?? []) ?? [];
  return [...media, last?.kind === 'assistant' ? last.text : ''].filter(Boolean).join('\n');
}

export const progressLabels: Record<string, string> = {
  'checking-goal': '正在检查目标', 'queue-paused': '队列已暂停',
  home: '会话首页', idle: '空闲', queued: '排队中', running: '运行中', waiting: '等待授权',
  stopping: '正在停止', stopped: '已停止', failed: '失败', complete: '已完成', cancelled: '已取消',
};

export function safeTerminal(text: string): string {
  return text.replace(/[\u0000-\u0008\u000b-\u001f\u007f-\u009f]/gu, '');
}

const tr = (key: Label, args?: Record<string, string | number>) => say('zh-CN', key, args);

function progressLine(update: Progress): string {
  if (update.diagnostic?.code === 'model-retrying') return update.diagnostic.message;
  return executionLabel({ ...update, checking: !!update.goal?.checkingTurnId, queued: update.receipt.state === 'queued' }, tr);
}

function deliveredReply(turn?: Turn): string {
  return turn?.steps.map(step => step.kind === 'assistant' ? terminalReply(step) : '').filter(Boolean).join('\n\n') ?? '';
}

export function interactiveTerminal(json: boolean) {
  return !json && Boolean(process.stdin.isTTY && process.stdout.isTTY && process.stderr.isTTY);
}

export function terminalTurnText(text: string, turn: Turn | undefined, json: boolean): string {
  if (!turn || !interactiveTerminal(json)) return text;
  const end = turnEndTime(turn);
  return end ? [text, tr('turnEndedAt', { time: end.short })].filter(Boolean).join('\n') : text;
}

function liveDisplay(controller: AbortController, json: boolean) {
  const input = process.stdin;
  const output = process.stderr;
  const terminal = !json && Boolean(output.isTTY);
  const keyboard = interactiveTerminal(json);
  let prompt: ApprovalPrompt | undefined;
  const raw = input.isRaw;
  const flowing = input.readableFlowing;
  const onKey = (key: Buffer | string) => {
    const bytes = Buffer.isBuffer(key) ? key : Buffer.from(key);
    if (bytes.includes(3) || (bytes.length === 1 && (bytes[0] === 27 || bytes[0] === 4))) controller.abort();
    else if (prompt && /^[ynts]\r?$/iu.test(bytes.toString())) prompt.input(itemAt(bytes.toString(), 0).toLowerCase());
  };
  if (keyboard) {
    input.setRawMode(true);
    input.on('data', onKey);
    input.resume();
  }
  let current = '';
  const clear = () => {
    if (current) output.write('\r\x1b[2K');
    current = '';
  };
  return {
    keyboard,
    get prompt() { return prompt },
    question(text: string) {
      clear();
      output.write(safeTerminal(text) + '\n');
    },
    review(snapshot: Snapshot, sessionId: string, key: string) {
      clear();
      prompt = ApprovalPrompt.open(snapshot, sessionId, key);
    },
    finish(accepted?: boolean) {
      clear();
      prompt?.finish(accepted);
      prompt = undefined;
    },
    show(phase: string) {
      if (!terminal) return;
      const label = safeTerminal(phase).replace(/\s+/gu, ' ');
      const hint = keyboard ? ' · Esc / Ctrl+C 退出等待' : '';
      // Drop the whole keyboard hint before shortening the activity. Leave the last
      // column free so an auto-wrapping terminal never keeps a stale second row.
      let available = Math.max((output.columns ?? 80) - 1, 1);
      let line = '';
      for (const char of label) {
        const cells = char.charCodeAt(0) < 128 ? 1 : 2;
        if (cells > available) break;
        line += char;
        available -= cells;
      }
      if (line === label && hint.replace(/[^\x00-\x7f]/gu, '  ').length <= available) line += hint;
      if (line === current) return;
      output.write('\r\x1b[2K' + line);
      current = line;
    },
    close() {
      clear();
      if (prompt && controller.signal.aborted) output.write('已退出等待。运行 mk ss wait 可继续处理。\n');
      if (keyboard) {
        input.removeListener('data', onKey);
        input.setRawMode(Boolean(raw));
        if (!flowing) input.pause();
      }
    },
  };
}

// Retry observation only. The original submission may already have caused side effects.
export async function readProgress<T>(read: (signal: AbortSignal) => Promise<T>, signal: AbortSignal,
  reconnecting?: () => void): Promise<T> {
  const until = Date.now() + 30_000;
  let backoff = 250;
  for (;;) {
    signal.throwIfAborted();
    const remaining = Math.max(1, until - Date.now());
    try { return await read(AbortSignal.any([signal, AbortSignal.timeout(Math.min(sendConfirmationMs, remaining))])) }
    catch (error) {
      if (signal.aborted || !connectionInterrupted(error) || Date.now() + backoff >= until) throw error;
      reconnecting?.();
      await delay(backoff, undefined, { signal });
      backoff = Math.min(backoff * 2, 2000);
    }
  }
}

export async function waitForReply(client: Client, receipt: Receipt, json: boolean, interrupted: AbortSignal, goalId?: string): Promise<Result> {
  const detach = new AbortController();
  const signal = AbortSignal.any([interrupted, detach.signal]);
  const display = liveDisplay(detach, json);
  const read = (action: string, args: Record<string, unknown>) =>
    readProgress(s => client.call(action, args, s), signal, () => display.show('运行端连接中断，正在重连'));
  try {
    display.show(receipt.state === 'queued' ? '排队中' : '正在生成回复');
    const args = { id: receipt.requestId, goalId };
    const announced = new Set<string>();
    for (;;) {
      const progress = await read('message.observe', args).then(readUpdate);
      const { state, requestId } = progress.receipt;
      if (progress.waitingForRestart && (state === 'active' || state === 'queued')) {
        return { data: { ...progress.receipt, state: 'waiting-restart' },
          notice: '扩展变更已保存，请从启动运行端的入口重启。原会话会继续验证，之后可用 mk ss wait 查看结果。' };
      }
      if (progress.queuePaused && state === 'queued') return { data: { ...progress.receipt, queuePaused: true },
        notice: '消息已排队，队列已暂停。用 mk ss queue resume 继续。' };
      const waiting = progress.status === 'waiting' || progress.blocked;
      const reviewKey = progress.reviewId ?? (waiting || progress.toolName === 'external_terminal_connect' ? requestId : undefined);
      if (display.prompt && display.prompt.key !== reviewKey) display.finish();
      if (!json && !display.prompt && progress.questionIds?.some(id => !announced.has(id))) {
        const snapshot = await read('runtime.snapshot', {}).then(readSnapshot);
        const batches = pendingQuestions(snapshot.sessions.find(item => item.id === receipt.sessionId));
        for (const batch of batches) {
          if (announced.has(batch.requestId)) continue;
          announced.add(batch.requestId);
          display.question('◇ AI 提问  ' + batch.questions.map(item => item.question).join(' / ') + '\n  可选回答 · mk que ans');
        }
      }
      if (goalId) {
        const goal = progress.goal;
        if (!goal) return { data: { ...progress.receipt, state: 'detached' }, exit: 1,
          notice: goal === null ? '原目标已清除或被替换' : '请更新运行端以等待目标完成' };
        if (goal.status !== 'active') {
          const { turn } = await read('message.receipt', { requestId }).then(readRequest);
          const reply = replyText(turn);
          const label = { complete: '已完成', partial: '部分完成', paused: '已暂停', blocked: '已阻塞' }[goal.status];
          return { data: { ...progress.receipt, state: goal.status, goal, reply, diagnostic: progress.diagnostic },
            text: terminalTurnText(['目标 · ' + label, goal.reason, progress.diagnostic?.message, deliveredReply(turn)].filter(Boolean).join('\n'), turn, json),
            exit: goal.status === 'complete' ? 0 : 1 };
        }
      }
      if (!goalId && (state === 'complete' || state === 'failed' || state === 'cancelled' || state === 'applied')) {
        const result = await read('message.receipt', { requestId }).then(readRequest);
        const reply = replyText(result.turn);
        const diagnostic = progress.diagnostic;
        const outcome = turnOutcome(result.turn);
        const detail = { ...result.receipt, reply, diagnostic, outcome };
        if (state === 'failed') return { data: detail, notice: terminalTurnText(diagnostic?.message ?? outcome ?? '轮次失败', result.turn, json), exit: 1 };
        if (state === 'cancelled') return { data: detail, notice: terminalTurnText(outcome ?? '轮次已停止', result.turn, json) };
        return { data: detail, text: terminalTurnText(deliveredReply(result.turn), result.turn, json) };
      }
      if (!display.keyboard && reviewKey || progress.toolName?.startsWith('mcp_') || progress.toolName === 'subtask_wait') {
        const snapshot = await read('runtime.snapshot', {}).then(readSnapshot);
        const session = snapshot.sessions.find(item => item.id === receipt.sessionId);
        if (!display.keyboard && approvalForSession(snapshot, session)?.connection) {
          return { data: { ...progress.receipt, state: 'waiting' },
            notice: '等待外部终端授权。用 mk ap pend 查看，用 mk ap allow 或 mk ap deny 处理。' };
        }
        const [input] = sessionInputs(snapshot, session);
        if (input) return { data: { ...progress.receipt, state: 'waiting-input', input },
          notice: [input.server + ' · ' + input.message, input.url, '用 mk ss in ls 查看，用 mk ss in accept 或 mk ss in decline 处理，然后运行 mk ss wait。'].filter(Boolean).join('\n') };
      }
      if (display.keyboard && reviewKey) {
        if (!display.prompt) {
          const snapshot = await read('runtime.snapshot', {}).then(readSnapshot);
          display.review(snapshot, receipt.sessionId, reviewKey);
        }
        const prompt = display.prompt;
        if (prompt?.decision !== undefined) {
          const { action, args: decision } = prompt.review.resolve(prompt.decision);
          // Never replay a decision after a lost acknowledgement. The runtime
          // validates the request identity again, including concurrent clients.
          try {
            await client.call(action, decision, AbortSignal.any([signal, AbortSignal.timeout(sendConfirmationMs)]));
          } catch (error) {
            if (signal.aborted) throw error;
            return { data: { ...progress.receipt, state: 'detached' }, exit: 1,
              notice: '无法确认授权处理结果。请运行 mk ss wait 核对当前状态。\n' + diagnosticMessage(error) };
          }
          display.finish(prompt.decision);
          continue;
        }
        await delay(180, undefined, { signal });
        continue;
      }
      if (waiting) {
        return { data: { ...progress.receipt, state: 'waiting' },
          notice: '等待授权。运行 mokrew approval pending 或 mk ap pend 查看请求，处理后用 mk ss wait 继续等待。' };
      }
      const elapsed = executionElapsed(progress.startedAt, undefined, tr);
      display.show([progressLine(progress), elapsed].filter(Boolean).join(' · '));
      await delay(300, undefined, { signal });
    }
  } catch (error) {
    if (!signal.aborted) return { data: { ...receipt, state: 'detached' },
      notice: '已收到发送回执，但无法读取后续进度。可运行 mk ss wait 继续等待，或用 mk ss ct 查看结果。\n' + diagnosticMessage(error), exit: 1 };
    return { data: { ...receipt, state: 'detached' } };
  } finally { display.close() }
}
