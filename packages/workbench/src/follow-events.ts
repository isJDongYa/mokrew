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
import { newerThan, type EventCursor } from '@mokrew/contracts/entries';

interface EventFollower {
  signal: AbortSignal;
  current(): EventCursor | undefined;
  refresh(): Promise<void>;
  subscribe(changed: (cursor: EventCursor) => void, signal: AbortSignal): Promise<void>;
  disconnected(): void;
}

// A notification is only consumed once its snapshot has been applied. If a read fails,
// reconnect from a fresh snapshot even when the event stream itself is still healthy.
export async function followEvents(source: EventFollower): Promise<void> {
  const { signal } = source;
  while (!signal.aborted) {
    const link = new AbortController();
    const active = AbortSignal.any([signal, link.signal]);
    let timer: ReturnType<typeof setTimeout> | undefined;
    let reading = false;
    let latest: EventCursor | undefined;
    const changed = (cursor: EventCursor) => {
      const previous = source.current();
      if (active.aborted || (previous && !newerThan(cursor, previous))) return;
      latest = cursor;
      if (timer || reading) return;
      timer = setTimeout(async () => {
        timer = undefined;
        const expected = latest;
        reading = true;
        try {
          await source.refresh();
          reading = false;
          // An event can race a refresh that was already in flight before the notification.
          const current = source.current();
          if (latest && (latest !== expected || current?.boot === latest.boot && newerThan(latest, current))) changed(latest);
        } catch { link.abort() }
      }, 42);
    };
    try {
      await source.refresh();
      if (!signal.aborted) await source.subscribe(changed, active);
    } catch { /* Both a rejected request and a clean EOF require resubscription. */ }
    finally { clearTimeout(timer); link.abort() }
    if (signal.aborted) return;
    source.disconnected();
    await new Promise<void>(resolve => {
      const done = () => {
        clearTimeout(timeout);
        signal.removeEventListener('abort', done);
        resolve();
      };
      const timeout = setTimeout(done, 750);
      signal.addEventListener('abort', done, { once: true });
    });
  }
}
