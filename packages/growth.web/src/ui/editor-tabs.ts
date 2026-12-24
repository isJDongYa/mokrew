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
import type { Tab } from '@mokrew/workbench/workbench';
import { tabKey } from '@mokrew/workbench/workbench';
import { canOpenDocument, hasDocumentEditor } from '@mokrew/workbench/ui/document-modules';

export function installedTab(tab: Tab, format: NonNullable<Parameters<typeof canOpenDocument>[1]>): boolean {
  return tab.type === 'document' && canOpenDocument(tab.name, format);
}

// The panel and the tab strip share this object. A draft keeps its resource
// key after Save As, while a local file follows the new filesystem path.
export function moveDocumentTab(editor: { activeFile?: string }, tab: Tab, saved: { name: string; path: string }): string {
  const previous = tabKey(tab);
  tab.name = saved.name;
  tab.path = saved.path;
  if (tab.localFile) tab.localFile = saved.path;
  if (editor.activeFile === previous) editor.activeFile = tabKey(tab);
  return previous;
}

// A restored tab can outlive its provider in the saved workspace. Removing a
// placeholder must not send save, discard or release commands for that format.
export async function documentForClose<T extends { format: string }>(tab: Tab, workspace: boolean, read: () => Promise<T>): Promise<T | undefined> {
  if (tab.type !== 'document' || !workspace) return;
  const state = await read();
  return hasDocumentEditor(state.format) ? state : undefined;
}

type DocumentState = { id: string; revision: number; dirty: boolean };

export async function finishDocumentExit(
  states: readonly { tab: Tab; doc: DocumentState; changed: boolean }[],
  current: (tab: Tab) => boolean,
  status: (tab: Tab) => Promise<DocumentState>,
  save?: (tab: Tab) => Promise<boolean>,
): Promise<boolean> {
  for (const { tab, doc, changed } of states) {
    if (!changed) continue;
    if (!current(tab)) return false;
    const state = await status(tab);
    if (!current(tab) || state.id !== doc.id || state.revision !== doc.revision) return false;
    // Save As, a conflict or an uncommitted draft keeps this window alive.
    if (save && !await save(tab)) return false;
  }
  if (save) {
    // Recheck the whole set after the last asynchronous write. An earlier
    // document may have changed while the user was saving a different tab.
    for (const { tab, doc } of states) {
      if (!current(tab)) return false;
      const state = await status(tab);
      if (state.id !== doc.id || state.dirty) return false;
    }
  }
  return states.every(({ tab }) => current(tab));
}
