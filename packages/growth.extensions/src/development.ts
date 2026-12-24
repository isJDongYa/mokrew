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
import type { FileEnvironment } from '@mokrew/contracts/environment';
import type { GrowthCatalogue } from '@mokrew/growth/catalogue';
import { errorText } from '@mokrew/contracts/schema';

type Folder = ReturnType<GrowthCatalogue['developmentFolders']>[number];
type Change = Folder & { update?: string; error?: string };

// An editor may write several files for a single build. Inspect only the final directory,
// and discard asynchronous results if the user replaced or disabled the selected version.
export class DevelopmentFolders {
  private readonly subscriptions = new Map<string, { folder: Folder; close(): void }>();
  private readonly changes = new Map<string, Change>();
  constructor(private readonly files: Pick<FileEnvironment, 'watch'>,
    private readonly inspect: (folder: Folder, signal: AbortSignal) => Promise<{ id: string; evidence: string }>,
    private readonly notify: () => void) {}

  sync(folders: Folder[]) {
    const selected = new Map(folders.map(folder => [folder.id, folder]));
    for (const [id, current] of this.subscriptions) {
      const next = selected.get(id);
      if (next?.evidence === current.folder.evidence && next.path === current.folder.path) continue;
      current.close();
      this.changes.delete(id);
      this.subscriptions.delete(id);
    }
    for (const folder of folders) if (!this.subscriptions.has(folder.id)) {
      this.subscriptions.set(folder.id, { folder, close: this.watch(folder) });
    }
  }
  list() { return [...this.changes.values()] }
  private watch(folder: Folder) {
    let timer: NodeJS.Timeout | undefined;
    let check: AbortController | undefined;
    let handle: ReturnType<FileEnvironment['watch']> | undefined;
    let closed = false;
    const update = (change?: Change) => {
      const previous = this.changes.get(folder.id);
      if (closed || previous?.update === change?.update && previous?.error === change?.error) return;
      if (change) this.changes.set(folder.id, change);
      else this.changes.delete(folder.id);
      this.notify();
    };
    const schedule = () => {
      if (closed) return;
      check?.abort();
      clearTimeout(timer);
      timer = setTimeout(async () => {
        const { signal } = check = new AbortController();
        try {
          const candidate = await this.inspect(folder, signal);
          if (candidate.id !== folder.id) throw new Error('开发目录中的 Growth ID 已改变');
          if (!signal.aborted) update(candidate.evidence === folder.evidence ? undefined : { ...folder, update: candidate.evidence });
        } catch (error) {
          if (!signal.aborted) update({ ...folder, error: errorText(error) });
        }
      }, 800);
      timer.unref();
    };
    try {
      handle = this.files.watch(folder.path, { recursive: true, persistent: false }, schedule);
      handle.on('error', error => update({ ...folder, error: errorText(error) }));
      schedule();
    } catch (error) { update({ ...folder, error: errorText(error) }) }
    return () => { closed = true; clearTimeout(timer); check?.abort(); handle?.close() };
  }
}
