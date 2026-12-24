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
// An ordinary save advances the session revision without editing the
// document. A pending export may finish packaging the same immutable PDF
// only when the saved history node belongs to the same open document.
export type WordPrintSource = {
  id: string; path?: string; revision: number; dirty: boolean;
  binding?: string; historyNode?: string; savedNode?: string;
};

export async function finishWordPrint<T>(pinned: WordPrintSource, signal: AbortSignal,
  status: () => Promise<WordPrintSource>, send: (revision: number) => Promise<T>): Promise<T> {
  try {
    return await send(pinned.revision);
  } catch (error) {
    signal.throwIfAborted();
    if (!pinned.dirty || !pinned.path || !pinned.binding || !pinned.historyNode) throw error;
    const current = await status();
    signal.throwIfAborted();
    if (current.revision !== pinned.revision + 1 || current.id !== pinned.id || current.path !== pinned.path
      || current.binding !== pinned.binding || current.dirty || current.historyNode !== pinned.historyNode
      || current.savedNode !== pinned.historyNode) throw error;
    return send(current.revision);
  }
}
