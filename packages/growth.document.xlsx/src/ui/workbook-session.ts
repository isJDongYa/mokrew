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
import { readPresence } from './sheet-action-results.js';
import { button, element } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { bindSheetWindow, nativeSheetGroup } from './sheet-window-state.js';
import { connectSheetPresence } from './sheet-presence.js';
import type { WorkbookContext } from './sheet-workbench.js';
import type { createWorkbookTransactions } from './workbook-transactions.js';

type Revision = { revision: number; peerChanges?: { drafts: number; saved: boolean } };
type Host = {
  status: HTMLElement;
  sourceStatus: HTMLElement;
  refresh(): Promise<void>;
};

export function connectWorkbookSession(shared: WorkbookContext & { remoteRevision: number }, host: Host,
  edits: ReturnType<typeof createWorkbookTransactions>, clearAudit: () => void, versions: () => void) {
  const { app, scope, lifetime, tab } = shared;
  const local = (caption: Caption) => officeLabel(app, caption);
  const dirty = element('span', 'sheet-dirty-status');
  const peer = button('', versions, undefined, 'sheet-peer-status');
  const statusTools = element('div', 'sheet-status-tools');
  dirty.hidden = peer.hidden = true;
  dirty.setAttribute('role', 'status');
  host.sourceStatus.before(dirty, peer);
  host.status.after(statusTools);

  app.worksheetBeforeSave.set(scope.id, edits.flushZoom);
  lifetime.addEventListener('abort', () => {
    if (app.worksheetBeforeSave.get(scope.id) === edits.flushZoom) app.worksheetBeforeSave.delete(scope.id);
  }, { once: true });

  // A secondary window can be closed by the renderer before the native close event.
  if (app.sheetWindow) window.addEventListener('beforeunload', (event: Event) => {
    if (!shared.grid?.hasDraft()) return;
    event.preventDefault();
    event.returnValue = false;
    app.act(async () => {
      await shared.commitInput(true);
      await shared.pending;
      if (!shared.grid?.hasDraft()) window.close();
    });
  }, { signal: lifetime });

  if (app.localRuntime) bindSheetWindow(tab, lifetime, changed);
  const presence = connectSheetPresence({
    signal: lifetime,
    request: (fields, leave) => app.api('document.sheetPresence', { ...scope, ...fields, windowGroup: nativeSheetGroup() }, undefined, leave).then(readPresence),
    view: () => shared.document && shared.grid && !lifetime.aborted ? {
      revision: shared.document.revision, ...optionalField('selection', shared.grid.selectionAnchor()),
      ...optionalField('name', app.state?.account?.profile?.name),
    } : undefined,
    paint: peers => shared.grid?.setParticipants(peers),
    changed,
  });

  function changed(revision: number) {
    const current = shared.document;
    if (!current || lifetime.aborted || revision <= current.revision) return;
    shared.remoteRevision = Math.max(shared.remoteRevision, revision);
    if (shared.grid?.hasDraft()) paintPeer(current);
    else app.act(host.refresh);
  }

  function paintPeer(state: Revision) {
    const changes = state.peerChanges;
    const conflict = shared.remoteRevision > state.revision && shared.grid?.hasDraft();
    const label = conflict ? local(['工作簿已更新，复制草稿后按 Esc 刷新', 'Workbook changed. Copy your draft and press Esc to refresh'])
      : changes?.saved ? local(['另一会话已保存更新', 'Another session saved updates'])
      : changes?.drafts ? local(['其他会话有未保存的修改', 'Other sessions have unsaved edits']) + ' (' + changes.drafts + ')' : '';
    peer.hidden = !label;
    if (!label) return;
    peer.textContent = label;
    peer.title = label + ' · ' + local(['查看文件版本', 'View file versions']);
    peer.setAttribute('aria-label', peer.title);
    peer.dataset.peerState = conflict ? 'conflict' : changes?.saved ? 'saved' : 'draft';
  }

  return {
    statusTools, notify: presence.notify,
    syncStatus(state: Revision & { dirty: boolean }) {
      dirty.hidden = !state.dirty;
      dirty.textContent = local(['未保存', 'Unsaved']);
      paintPeer(state);
    },
    observeRevision(state: Revision & { cursor: number }, changed: boolean) {
      paintPeer(state);
      if (!changed) return;
      clearAudit();
      if (state.cursor !== shared.document?.cursor) edits.clear();
    },
    // Keep local loads synchronous. For a remote revision the owner checks its
    // load generation before applying the relocated selection to this grid.
    prepareRevision(revision: number, preserveInput: boolean) {
      const { document, grid } = shared;
      if (!document || revision < document.revision) return false;
      if (!preserveInput || !grid || revision === document.revision) return true;
      if (grid.hasDraft()) return false;
      const anchor = grid.selectionAnchor();
      if (!anchor) return true;
      const restore = edits.planRemap();
      return presence.remap(anchor, document.revision, revision).then(selection => () => {
        if (lifetime.aborted || shared.grid !== grid || grid.hasDraft()) return false;
        restore(selection);
        return true;
      });
    },
  };
}
