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
// Preserve the caller's rejection reason, including non-Error reasons.
export function rejectIfAborted(signal: AbortSignal, reject: (reason: unknown) => void): boolean {
  try { signal.throwIfAborted() }
  catch (error) { reject(error); return true }
  return false;
}

export const diagnosticLifetimeMs = 15_000;
export const sendConfirmationMs = 15_000;
export const receiptLookupMs = 3_000;
export const conversationEvidenceVersion = 2;

export type DiagnosticLevel = 'error' | 'warning' | 'info';
export type DiagnosticAction = 'retry-generation' | 'configure-model';

export interface DiagnosticScope {
  sessionId: string;
  turnId?: string;
  requestId?: string;
}

export interface DiagnosticNotice {
  scope: DiagnosticScope;
  level: DiagnosticLevel;
  code: string;
  message: string;
  action?: DiagnosticAction;
  untilCleared?: true;
}

export interface LiveDiagnostic extends DiagnosticNotice {
  sequence: number;
  expiresAt?: number;
}

export function diagnosticIsLive(notice: LiveDiagnostic, now: number): boolean {
  return notice.expiresAt === undefined || notice.expiresAt > now;
}

export interface DiagnosticSnapshot {
  observedAt: number;
  sequence: number;
  notices: LiveDiagnostic[];
}

export interface DiagnosticPublisher {
  publish(notice: DiagnosticNotice): void;
  clear(scope: DiagnosticScope, code?: string): void;
}

export interface DiagnosticReader {
  snapshot(): DiagnosticSnapshot;
  forRequest(id: string): LiveDiagnostic | undefined;
  subscribe(listener: () => void): () => void;
}

export class DiagnosticError extends Error {
  constructor(readonly code: string, message: string, readonly transient = false,
    readonly retryAfterMs?: number, options?: ErrorOptions) {
    super(message, options);
    this.name = 'DiagnosticError';
  }
}

export function diagnosticMessage(error: unknown): string {
  const text = error instanceof Error ? error.message : String(error);
  return text.replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\u007f-\u009f]/gu, '')
    .replace(/\bBearer\s+[\w.+/=-]+/giu, 'Bearer [已隐藏]')
    .replace(/(\b(?:api[_ -]?key|access[_ -]?token|secret|password)\b\s*[:=]\s*)(?:"[^"]*"|'[^']*'|[^\s,;&]+)/giu, '$1[已隐藏]')
    .slice(0, 4096);
}
