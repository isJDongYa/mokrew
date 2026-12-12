import { setTimeout as delay } from 'node:timers/promises';
import type { ApprovalTarget, Receipt, Session, ToolAuthorization, Turn } from '@mokrew/contracts/schema';
import type { LiveDiagnostic } from '@mokrew/contracts/diagnostics';
import { diagnosticMessage, sendConfirmationMs } from '@mokrew/contracts/diagnostics';
import { checkingGoal, sessionPermissionMode } from '@mokrew/contracts/schema';
import type { Client } from '@mokrew/tree/transport';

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
  toolName?: string;
  blocked?: boolean;
  diagnostic?: LiveDiagnostic;
}

export function activeTurn(session?: Session) {
  return session?.turns.find(turn => turn.id === session.activeTurnId);
}

export function sessionStatus(session?: Session) {
  const active = activeTurn(session);
  const latest = active ?? session?.turns.at(-1);
  return {
    state: !session ? 'home' : checkingGoal(session) ? 'checking-goal'
      : active?.status ?? (session.queue.length || session.replacement ? 'queued' : latest?.status ?? 'idle'),
    running: Boolean(active || session?.queue.length || session?.replacement || checkingGoal(session)),
    turn: session && latest ? session.turns.indexOf(latest) + 1 : null,
    turnId: latest?.id ?? null,
    queued: (session?.queue.length ?? 0) + Number(Boolean(session?.replacement)),
    permission: sessionPermissionMode(session ?? {}),
    activeModel: active?.model ?? null,
  };
}

export function pendingApprovals(session?: Session) {
  const turn = activeTurn(session);
  if (turn?.status !== 'waiting' || session?.replacement) return [];
  return turn.steps.flatMap(step => step.kind === 'assistant' ? step.tools.flatMap(call => {
    const request = call.authorization;
    return call.state === 'permission' && request && !request.decision ? [{
      ...request, turnId: turn.id, callId: call.id, tool: call.name,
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
  'checking-goal': '正在检查目标',
  home: '会话首页', idle: '空闲', queued: '排队中', running: '运行中', waiting: '等待授权',
  stopping: '正在停止', stopped: '已停止', failed: '失败', complete: '已完成', cancelled: '已取消',
};

export function safeTerminal(text: string): string {
  return text.replace(/[\u0000-\u0008\u000b-\u001f\u007f-\u009f]/gu, '');
}

function progressLine(update: Progress) {
  if (update.diagnostic?.code === 'model-retrying') return update.diagnostic.message;
  if (update.status === 'stopping') return '正在停止';
  if (update.receipt.state === 'queued') return '排队中';
  if (update.stage === 'tools') return update.toolName ? '正在执行 ' + update.toolName : '正在处理工具调用';
  return '正在生成回复';
}

function liveDisplay(controller: AbortController, json: boolean) {
  const input = process.stdin;
  const output = process.stderr;
  const terminal = !json && Boolean(output.isTTY);
  const keyboard = terminal && Boolean(input.isTTY);
  const raw = input.isRaw;
  const flowing = input.readableFlowing;
  const onKey = (key: Buffer | string) => {
    const bytes = Buffer.isBuffer(key) ? key : Buffer.from(key);
    if (bytes.includes(3) || (bytes.length === 1 && bytes[0] === 27)) controller.abort();
  };
  if (keyboard) {
    input.setRawMode(true);
    input.on('data', onKey);
    input.resume();
  }
  let current = '';
  return {
    show(phase: string) {
      if (!terminal) return;
      const label = safeTerminal(phase);
      const hint = keyboard ? ' · Esc / Ctrl+C 退出等待' : '';
      const width = Math.max((output.columns ?? 80) - 1, 1);
      // Reserve two columns per code point to keep the status on a single terminal line.
      const line = Array.from(label + hint).slice(0, Math.floor(width / 2) || 1).join('');
      if (line === current) return;
      output.write('\r\x1b[2K' + line);
      current = line;
    },
    close() {
      if (current) output.write('\r\x1b[2K');
      if (keyboard) {
        input.removeListener('data', onKey);
        input.setRawMode(Boolean(raw));
        if (!flowing) input.pause();
      }
    },
  };
}

export async function waitForReply(client: Client, receipt: Receipt, json: boolean, interrupted: AbortSignal): Promise<Result> {
  const detach = new AbortController();
  const signal = AbortSignal.any([interrupted, detach.signal]);
  const display = liveDisplay(detach, json);
  const deadline = () => AbortSignal.any([signal, AbortSignal.timeout(sendConfirmationMs)]);
  try {
    display.show(receipt.state === 'queued' ? '排队中' : '正在生成回复');
    const args = { id: receipt.requestId };
    for (;;) {
      const progress = await client.call<Progress>('message.observe', args, deadline());
      const { state } = progress.receipt;
      if (state === 'complete' || state === 'failed' || state === 'cancelled' || state === 'applied') {
        const result = await client.call<RequestState>('message.receipt', { requestId: receipt.requestId }, deadline());
        const reply = replyText(result.turn);
        const diagnostic = progress.diagnostic;
        const detail = { ...result.receipt, reply, diagnostic };
        if (state === 'failed') return { data: detail, notice: diagnostic?.message ?? '轮次失败', exit: 1 };
        if (state === 'cancelled') return { data: detail, notice: '轮次已停止' };
        return { data: detail, text: reply };
      }
      if (progress.status === 'waiting' || progress.blocked) {
        return { data: { ...progress.receipt, state: 'waiting' },
          notice: '等待授权。运行 mokrew approval pending 查看，处理后可运行 mokrew session wait。' };
      }
      display.show(progressLine(progress));
      await delay(300, undefined, { signal });
    }
  } catch (error) {
    if (!signal.aborted) return { data: { ...receipt, state: 'detached' },
      notice: '已收到发送回执，但无法读取后续进度。可运行 mokrew session wait 继续等待。\n' + diagnosticMessage(error), exit: 1 };
    return { data: { ...receipt, state: 'detached' } };
  } finally { display.close() }
}
