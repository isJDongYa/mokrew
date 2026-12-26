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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import { randomUUID } from 'node:crypto';
import type { Input, Session, State } from '@mokrew/contracts/schema';
import { now, record, string } from '@mokrew/contracts/schema';
import { mergeReferences, parseReferences, userPrompt } from '@mokrew/contracts/references';
import type { PendingItem } from '@mokrew/contracts/pending';
import { pendingMessages, queueOrder } from '@mokrew/contracts/pending';
import type { Sessions } from './sessions.js';
import { resolveInputReferences } from './reference-input.js';

export function nextHandle(session: Session, supplement = false) {
  session.queueSerial = (session.queueSerial ?? 0) + 1;
  return (supplement ? 'S' : 'Q') + session.queueSerial;
}

function targetOf(session: Session, value: unknown): PendingItem {
  const target = record(value, '待处理消息');
  const item = pendingMessages(session).find(entry => entry.input.requestId === target.requestId);
  if (!item || item.kind !== target.kind || (item.input.pendingVersion ?? 0) !== target.version) {
    throw new Error('消息已开始执行、已并入或已被修改，请刷新后核对。');
  }
  if (item.kind !== 'queued' && item.kind !== 'supplement' && item.kind !== 'undelivered') {
    throw new Error('目标、提问、替换和协作消息不能作为普通排队消息修改');
  }
  return item;
}

function composerKey(session: Session) {
  return JSON.stringify([session.workspaceId ?? '', session.id, 'composer', session.id]);
}

function finishEdit(next: State, session: Session, input: Input, args: Record<string, unknown>) {
  const entry = next.workbench?.find(record => record.key === composerKey(session));
  if (!entry || entry.revision !== args.draftRevision) throw new Error('其他窗口已修改草稿，请核对后重试');
  const edit = record(record(entry.value).queueEdit, '编辑中的排队消息');
  const target = record(edit.target);
  if (target.requestId !== input.requestId || target.version !== (input.pendingVersion ?? 0)) throw new Error('编辑的消息已变化');
  const previous = record(edit.previous, '原草稿');
  if (typeof previous.text !== 'string' || previous.queueEdit) throw new Error('原草稿无效');
  entry.value = { ...previous, references: parseReferences(previous.references) };
  entry.revision = next.revision + 1;
  return entry;
}

// Restore into the same draft slot as its client. Cancelling a request and
// restoring its draft must commit together even when the client disconnects.
function withdraw(next: State, session: Session, input: Input, args: Record<string, unknown>) {
  const references = parseReferences(input.references);
  const conflict = () => new Error('草稿已变化或正在编辑其他消息，请先保存或取消编辑。');
  if (args.destination === 'cli') {
    const prior = next.drafts.find(d => d.kind === 'message' && d.target === session.id);
    if ((prior?.version ?? 0) !== args.draftRevision || prior?.submission || prior?.pendingRequestId || prior?.copyFrom || prior?.directive) throw conflict();
    const draft = prior ?? { kind: 'message' as const, target: session.id, version: 0, references: [], body: '' };
    draft.body = [draft.body, input.text].filter(Boolean).join('\n');
    draft.references = parseReferences(mergeReferences(draft.references, references));
    draft.version = next.revision + 1;
    if (!prior) next.drafts.push(draft);
    return { text: draft.body, references: draft.references };
  }
  if (args.destination !== 'composer') throw new Error('请选择接收草稿的输入框');
  const entries = next.workbench ??= [];
  const key = composerKey(session);
  const index = entries.findIndex(r => r.key === key);
  const prior = entries[index];
  const old = prior ? record(prior.value) : {};
  if ((prior?.revision ?? 0) !== args.draftRevision || old.queueEdit || old.submission || old.pendingRequestId || old.directive || old.replace) throw conflict();
  const value = { ...old, text: [old.text, input.text].filter(Boolean).join('\n'),
    references: parseReferences(mergeReferences(parseReferences(old.references ?? []), references)) };
  entries[index < 0 ? entries.length : index] = { key, kind: 'composer', sessionId: session.id,
    ...optionalField('workspaceId', session.workspaceId), slot: session.id, value, revision: next.revision + 1 };
  return value;
}

export async function changeQueue(owner: Sessions, args: Record<string, unknown>, signal: AbortSignal) {
  const session = owner.get(string(args.session, '会话'));
  const action = string(args.action, '队列操作');
  let prepared: Pick<Input, 'references' | 'referenceText' | 'text' | 'prompt'> | undefined;
  if (action === 'edit' || action === 'recover') {
    const item = targetOf(session, args.target);
    if (item.kind !== (action === 'edit' ? 'queued' : 'undelivered')) throw new Error('无法编辑或恢复此消息');
    const text = action === 'recover' ? item.input.text : args.text;
    if (typeof text !== 'string') throw new Error('消息正文必须是文本');
    const input = action === 'edit' && args.references !== undefined ? args.references : item.input.references;
    const { references, contents } = await resolveInputReferences(owner, owner.store.read(), session, undefined, input, signal, true);
    if (!text.trim() && !references.length) throw new Error('需要消息正文或引用');
    prepared = { text, references, referenceText: contents, prompt: userPrompt({ text, references,
      referenceText: contents, source: item.input.source }) };
  }
  signal.throwIfAborted();
  const result = owner.store.write(next => {
    const live = next.sessions.find(s => s.id === session.id && !s.archive && !s.goalChecker);
    if (!live || live.workspaceId !== session.workspaceId) throw new Error('会话或工作区已变化');
    if ((action === 'clear' || action === 'move') && args.order !== queueOrder(live)) throw new Error('排队顺序已变化，请刷新后重试');
    for (const ref of prepared?.references ?? []) if (ref.kind === 'document'
      && next.documents?.find(entry => entry.id === ref.documentId)?.revision !== ref.revision) throw new Error('文档选区已变化，请重新选择');
    const active = live.turns.find(turn => turn.id === live.activeTurnId);
    const queue = () => pendingMessages(live).filter(entry => entry.kind === 'queued');
    const remember = (input: Input, reason: 'edit' | 'remove' | 'withdraw' | 'clear') => {
      (live.queueHistory ??= []).push({ action: reason, at: now(), input: { ...input } });
    };
    const cancel = (input: Input, reason: 'remove' | 'withdraw' | 'clear') => {
      remember(input, reason);
      live.queue = live.queue.filter(item => item.requestId !== input.requestId);
      if (active) active.supplements = active.supplements.filter(item => item.requestId !== input.requestId);
      const receipt = next.receipts.find(r => r.requestId === input.requestId && r.sessionId === live.id);
      if (receipt) receipt.state = 'cancelled';
    };
    live.updatedAt = now();
    if (action === 'pause' || action === 'resume') {
      live.queuePaused = action === 'pause';
      return { paused: live.queuePaused };
    }
    if (action === 'clear') {
      const entries = queue();
      for (const item of entries) cancel(item.input, 'clear');
      return { removed: entries.length };
    }
    const item = targetOf(live, args.target);
    const input = item.input;
    const restore = () => {
      if (action !== 'withdraw') return {};
      const draft = withdraw(next, live, input, args);
      const restored = args.destination === 'composer' ? next.workbench?.find(entry => entry.key === composerKey(live)) : undefined;
      return { draft, restored };
    };
    if (item.kind === 'undelivered') {
      if (action === 'withdraw' || action === 'remove') {
        const result = restore();
        input.recoveredAs = action;
        return result;
      }
      if (!prepared || action !== 'recover') throw new Error('请将未送达的补充恢复为草稿或排队');
      const requestId = randomUUID();
      input.recoveredAs = requestId;
      const pendingId = nextHandle(live);
      live.queue.push({ ...prepared, requestId, pendingId, source: input.source, ...optionalField('entry', args.clientEntry === 'peer' ? 'peer' : input.entry), at: now() });
      next.receipts.push({ requestId, sessionId: live.id, pendingId, state: 'queued' });
      return { requestId, pendingId };
    }
    if (action === 'remove' || action === 'withdraw') {
      const result = restore();
      cancel(input, action);
      return result;
    }
    if (item.kind !== 'queued') throw new Error('已提交的补充只能在并入前撤回');
    // Restore the original draft in the same commit as the edit. A restart
    // between the reply and the next UI repaint must not reopen a saved edit.
    const restored = action === 'edit' && args.destination === 'composer' ? finishEdit(next, live, input, args) : undefined;
    if (action === 'edit' && prepared) {
      remember(input, 'edit');
      if (args.clientEntry === 'peer') input.entry = 'peer';
      Object.assign(input, prepared);
    } else if (action === 'move') {
      const ordered = queue().map(entry => entry.input);
      const to = Number(args.position);
      if (!Number.isInteger(to) || to < 1 || to > ordered.length) throw new Error('排队位置无效');
      ordered.splice(ordered.indexOf(input), 1);
      ordered.splice(to - 1, 0, input);
      const slots = new Set(ordered);
      let i = 0;
      live.queue = live.queue.map(entry => slots.has(entry) ? itemAt(ordered, i++) : entry);
    } else if (action === 'steer') {
      if (!active || active.id !== args.turnId || active.status !== 'running' || live.replacement) throw new Error('目标轮次已变化或正在停止');
      live.queue = live.queue.filter(entry => entry.requestId !== input.requestId);
      if (args.clientEntry === 'peer' || input.entry === 'peer') active.executionEntry = 'peer';
      active.supplements.push(input);
      const receipt = next.receipts.find(r => r.sessionId === live.id && r.requestId === input.requestId);
      if (!receipt || receipt.state !== 'queued') throw new Error('消息已不在队列');
      receipt.turnId = active.id;
      receipt.state = 'supplement';
    } else throw new Error('不支持的队列操作');
    input.pendingVersion = (input.pendingVersion ?? 0) + 1;
    return { pendingId: item.id, requestId: input.requestId, restored };
  });
  owner.kick(session.id);
  return result;
}
