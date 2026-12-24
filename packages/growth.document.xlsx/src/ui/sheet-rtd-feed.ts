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
type FeedFile = { path: string; name: string; payload: string };
type FeedTools = {
  update(payload: string | null): Promise<void>;
  read(path: string): Promise<string>;
  changed(): void;
  signal: AbortSignal;
};

export function createSheetRtdFeed({ update, read, changed, signal }: FeedTools) {
  let source: FeedFile | undefined;
  let stale = false;
  let timer = 0;
  let generation = 0;
  let pending = Promise.resolve();
  const post = (payload: string | null, current: number) => {
    const operation = pending.then(async () => {
      if (!signal.aborted && current === generation) await update(payload);
    });
    pending = operation.catch(() => undefined);
    return operation;
  };
  const cancel = () => { clearTimeout(timer); generation++ };
  signal.addEventListener('abort', cancel, { once: true });
  const schedule = (current: number) => {
    if (!signal.aborted && current === generation) timer = window.setTimeout(() => { void poll(current) }, 950);
  };
  async function poll(current: number): Promise<void> {
    const active = source;
    if (!active || signal.aborted || current !== generation) return;
    try {
      const payload = await read(active.path);
      if (signal.aborted || current !== generation) return;
      const changedPayload = payload !== active.payload;
      if (changedPayload) await post(payload, current);
      if (signal.aborted || current !== generation) return;
      source = { ...active, payload };
      const wasStale = stale;
      stale = false;
      if (wasStale || changedPayload) changed();
    } catch {
      if (!signal.aborted && current === generation && !stale) { stale = true; changed() }
    } finally { schedule(current) }
  }
  return {
    async connect(file: FeedFile) {
      cancel();
      const current = generation;
      try {
        await post(file.payload, current);
        if (signal.aborted || current !== generation) return;
        source = file;
        stale = false;
        changed();
      } finally { if (source) schedule(current) }
    },
    async disconnect() {
      cancel();
      const current = generation;
      await post(null, current);
      if (signal.aborted || current !== generation) return;
      source = undefined;
      stale = false;
      changed();
    },
    current() { return source ? { name: source.name, stale, payload: source.payload } : undefined },
  };
}
