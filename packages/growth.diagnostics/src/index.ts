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
import { optionalField } from '@mokrew/contracts/field-values';
import { diagnosticIsLive, diagnosticLifetimeMs, diagnosticMessage } from '@mokrew/contracts/diagnostics';
import type { DiagnosticNotice, DiagnosticPublisher, DiagnosticReader, DiagnosticScope, LiveDiagnostic } from '@mokrew/contracts/diagnostics';

const capacity = 96;

function sameScope(left: DiagnosticScope, right: DiagnosticScope): boolean {
  return left.sessionId === right.sessionId && left.turnId === right.turnId && left.requestId === right.requestId;
}

class Diagnostics implements DiagnosticPublisher, DiagnosticReader {
  private notices: LiveDiagnostic[] = [];
  private sequence = 0;
  private timer?: ReturnType<typeof setTimeout>;
  private readonly listeners = new Set<() => void>();

  publish(notice: DiagnosticNotice): void {
    const instant = Date.now();
    const message = diagnosticMessage(notice.message);
    this.notices = this.notices.filter(item => diagnosticIsLive(item, instant));
    const previous = this.notices.find(item => sameScope(item.scope, notice.scope) && item.code === notice.code);
    if (previous && previous.message === message && previous.level === notice.level && previous.action === notice.action
      && previous.untilCleared === notice.untilCleared) return;
    if (previous) this.notices = this.notices.filter(item => item !== previous);
    this.notices = [...this.notices, { ...notice, message, scope: { ...notice.scope },
      sequence: ++this.sequence, ...optionalField('expiresAt', notice.untilCleared ? undefined : instant + diagnosticLifetimeMs) }].slice(-capacity);
    this.changed();
  }

  clear(scope: DiagnosticScope, code?: string): void {
    const remaining = this.notices.filter(item => !sameScope(item.scope, scope) || code !== undefined && item.code !== code);
    if (remaining.length === this.notices.length) return;
    this.notices = remaining;
    this.changed();
  }

  snapshot() {
    const observedAt = Date.now();
    return { observedAt, sequence: this.sequence, notices: this.notices.filter(item => diagnosticIsLive(item, observedAt)) };
  }

  forRequest(id: string): LiveDiagnostic | undefined {
    const now = Date.now();
    const current = this.notices.filter(item => item.scope.requestId === id && diagnosticIsLive(item, now));
    return current.findLast(item => item.level === 'error') ?? current.at(-1);
  }

  subscribe(listener: () => void): () => void {
    this.listeners.add(listener);
    return () => { this.listeners.delete(listener) };
  }

  private changed(): void {
    clearTimeout(this.timer);
    const expiry = this.notices.find(notice => notice.expiresAt !== undefined)?.expiresAt;
    if (expiry !== undefined) {
      this.timer = setTimeout(() => {
        const now = Date.now();
        this.notices = this.notices.filter(item => diagnosticIsLive(item, now));
        this.changed();
      }, Math.max(1, expiry - Date.now()));
      this.timer.unref();
    }
    for (const listener of this.listeners) listener();
  }

  close(): void {
    clearTimeout(this.timer);
    this.notices = [];
    this.listeners.clear();
  }
}

export function start() { return new Diagnostics() }
export function release(owner: Diagnostics): void { owner.close() }
