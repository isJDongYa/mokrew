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
import { setTimeout as delay } from 'node:timers/promises';
import { DiagnosticError } from '@mokrew/contracts/diagnostics';
import type { ContextOptions, ModelReply } from '@mokrew/contracts/schema';

const defaults = { retryTransient: true, firstResponse: 120_000, streamIdle: 90_000, total: 600_000, retryDelay: 600, maximumRetryWait: 15_000 };

export async function requestModelAttempt(request: (options: ContextOptions) => Promise<ModelReply>, options: ContextOptions,
  onRetry?: (code: string, delayMs: number) => void, overrides?: Partial<typeof defaults>): Promise<ModelReply> {
  const policy = { ...defaults, ...overrides };
  for (let attempt = 0; ; attempt++) {
    options.signal.throwIfAborted();
    const budget = new AbortController();
    const signal = AbortSignal.any([options.signal, budget.signal]);
    let output = false;
    let responseTimer: ReturnType<typeof setTimeout>;
    let retryAfter: number;
    let timeout: DiagnosticError | undefined;
    const expire = (message: string) => {
      timeout ??= new DiagnosticError('model-timeout', message, true);
      budget.abort(timeout);
    };
    responseTimer = setTimeout(() => expire('等待模型首次响应超时'), policy.firstResponse);
    const overall = setTimeout(() => expire('单次模型请求已超时'), policy.total);
    const progress = (outputStarted?: boolean) => {
      output ||= Boolean(outputStarted);
      clearTimeout(responseTimer);
      responseTimer = setTimeout(() => expire('模型响应长时间没有进展'), policy.streamIdle);
    };
    try {
      const result = await request({ ...options, signal, onModelProgress: progress,
        onDelta: options.onDelta ? text => { progress(); output ||= text.length > 0; options.onDelta?.(text) } : undefined,
        onReasoning: options.onReasoning ? text => { progress(); output ||= text.length > 0; options.onReasoning?.(text) } : undefined });
      signal.throwIfAborted();
      return result;
    } catch (error) {
      options.signal.throwIfAborted();
      const failure = timeout ?? error;
      if (!policy.retryTransient || attempt || output || !(failure instanceof DiagnosticError) || !failure.transient) throw failure;
      retryAfter = failure.retryAfterMs ?? policy.retryDelay;
      if (retryAfter > policy.maximumRetryWait) throw failure;
      onRetry?.(failure.code, retryAfter);
    } finally {
      clearTimeout(responseTimer);
      clearTimeout(overall);
    }
    await delay(retryAfter, undefined, { signal: options.signal });
  }
}
