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
import { setImmediate } from 'node:timers/promises';

type WorkSteps<T> = Generator<void | 'dispatch', T, void>;

// Keep the synchronous native API and the cancellable host on identical
// code paths. Never publish a partial AST, cache entry or page image.
export function finishSteps<T>(steps: WorkSteps<T>): T {
  for (;;) {
    const step = steps.next();
    if (step.done) return step.value;
  }
}

export async function runCancellableSteps<T>(steps: WorkSteps<T>, signal: AbortSignal): Promise<T> {
  let start = performance.now();
  try {
    for (;;) {
      const step = steps.next();
      signal.throwIfAborted();
      if (step.done) return step.value;
      if (step.value !== 'dispatch' && performance.now() - start < 8) continue;
      // A microtask would starve the HTTP cancellation and tab events.
      await setImmediate();
      signal.throwIfAborted();
      start = performance.now();
    }
  } finally {
    steps.return(undefined as T);
  }
}
