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
import type { Input, Session } from './schema.js';

export type PendingKind = 'queued' | 'supplement' | 'undelivered' | 'replacement' | 'goal' | 'peer';
export type PendingAction = 'pause' | 'resume' | 'clear' | 'move' | 'edit' | 'steer' | 'remove' | 'withdraw' | 'recover';
export interface PendingItem {
  kind: PendingKind;
  input: Input;
  id: string;
  position?: number;
}
export interface PendingTarget {
  kind: PendingKind;
  requestId: string;
  version: number;
  id: string;
}
export function queuedUserInput(input: Input): boolean {
  return input.source.kind === 'user' && !input.questionId && !input.directive;
}

export function pendingTarget(item: PendingItem): PendingTarget {
  return { id: item.id, kind: item.kind, requestId: item.input.requestId, version: item.input.pendingVersion ?? 0 };
}

// Positions refer only to user messages. Scheduled goal work, answers to a
// question and delegated jobs have independent owners and never change slots.
export function pendingMessages(session: Session): PendingItem[] {
  const items: PendingItem[] = [];
  let position = 0;
  const add = (kind: PendingKind, input: Input) => items.push({ kind, input,
    id: input.pendingId ?? input.requestId, ...((kind === 'queued') && { position: ++position }) });
  if (session.replacement) add('replacement', session.replacement.input);
  const active = session.turns.find(turn => turn.id === session.activeTurnId);
  for (const input of active?.supplements ?? []) {
    add(input.source.kind === 'user' && !input.questionId ? 'supplement' : 'peer', input);
  }
  for (const input of session.queue) {
    add(input.directive || input.source.kind === 'goal' ? 'goal'
      : queuedUserInput(input) ? 'queued' : 'peer', input);
  }
  for (const turn of session.turns) for (const input of turn.cancelledSupplements) {
    if (input.source.kind === 'user' && !input.questionId && !input.recoveredAs) add('undelivered', input);
  }
  return items;
}

export function queueOrder(session: Session): string {
  return JSON.stringify([!!session.queuePaused, session.queue.map(item => [item.requestId, item.pendingVersion ?? 0])]);
}

export function queueCommand(session: Session, action: PendingAction, item?: PendingItem, position?: number) {
  return { session: session.id, action, target: item && pendingTarget(item), position,
    turnId: action === 'steer' ? session.activeTurnId : undefined,
    order: action === 'move' || action === 'clear' ? queueOrder(session) : undefined };
}
