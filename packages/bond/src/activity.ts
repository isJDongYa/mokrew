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
/** Each mounted provider gets its own scope. Joining a pending preparation
 * gives a caller no rights to cancel another caller's request. */
export interface Activities {
  shared<T>(prepare: (lifetime: AbortSignal) => Promise<T>): (signal?: AbortSignal) => Promise<T>;
  hold<T>(run: () => Promise<T>): Promise<T>;
}

export class ActivityScope implements Activities {
  private readonly lifetime = new AbortController();
  private readonly tasks = new Set<Promise<void>>();
  private readonly clear = new Set<() => void>();

  readonly hold = <T>(run: () => Promise<T>): Promise<T> => {
    const signal = this.lifetime.signal;
    try { signal.throwIfAborted() } catch (error) { return Promise.reject(error) }
    // Reserve the hold before invoking user code, including a reentrant close.
    const completion = Promise.withResolvers<void>();
    this.tasks.add(completion.promise);
    const finish = () => {
      this.tasks.delete(completion.promise);
      completion.resolve();
    };
    try {
      const pending = run();
      void pending.then(finish, finish);
      return pending;
    } catch (error) {
      finish();
      return Promise.reject(error);
    }
  };

  readonly shared = <T>(prepare: (lifetime: AbortSignal) => Promise<T>) => {
    const lifetime = this.lifetime.signal;
    lifetime.throwIfAborted();
    let ready: Promise<T> | undefined;
    this.clear.add(() => { ready = undefined });
    return async (signal?: AbortSignal): Promise<T> => {
      lifetime.throwIfAborted();
      signal?.throwIfAborted();
      if (!ready) {
        const attempt = this.hold(async () => {
          // Publish the promise before a factory can synchronously re-enter.
          await Promise.resolve();
          lifetime.throwIfAborted();
          return prepare(lifetime);
        });
        ready = attempt;
        void attempt.catch(() => { if (ready === attempt) ready = undefined });
      }
      const stopped = signal ? AbortSignal.any([lifetime, signal]) : lifetime;
      const wait = Promise.withResolvers<T>();
      const cancel = () => { try { stopped.throwIfAborted() } catch (error) { wait.reject(error) } };
      stopped.addEventListener('abort', cancel, { once: true });
      try {
        void ready.then(wait.resolve, wait.reject);
        const result = await wait.promise;
        stopped.throwIfAborted();
        return result;
      } finally { stopped.removeEventListener('abort', cancel) }
    };
  };

  async close(): Promise<void> {
    this.lifetime.abort(new Error('组件已退出'));
    for (const discard of this.clear) discard();
    this.clear.clear();
    await Promise.all(this.tasks);
  }
}
