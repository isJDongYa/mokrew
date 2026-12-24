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
import { choice, flag, list, optional, shape, text } from '@mokrew/contracts/response-checks';
import { readWordPreference } from './word-values.js';
import { optionalField, object as obj } from '@mokrew/contracts/field-values';
import type { WordTabPosition } from '@mokrew/growth.web/ui/web';
import type { WordEditorHost } from './word-editor.js';
import type { WordHistorySelection, WordPaperPoint } from './word-paper-input.js';
import { preserveWordSettings } from './word-settings.js';

type Session = Pick<WordEditorHost, 'app' | 'host' | 'documentRoot' | 'document' | 'disposed' | 'pending'>;
interface Selection {
  readonly layout: WordTabPosition['layout'];
  editable(): boolean;
  range(visibleFallback?: boolean): WordHistorySelection | undefined;
  place(range: WordHistorySelection, focus?: boolean): void;
  remember(revision: number): void;
  readonly pendingWindow: Promise<void> | undefined;
  composing(): boolean;
  equationChanged(): boolean;
}

const isOffset = (value: unknown): value is number =>
  typeof value === 'number' && Number.isSafeInteger(value) && value >= 0;
const paperPoint = shape<WordPaperPoint>({
  paragraphId: text,
  offset: isOffset,
  inlinePicture: optional(shape({ id: text, side: choice('before', 'after') })),
  fragmentEnd: optional(flag),
  repeatedOnPage: optional(isOffset),
});
const rangeFields = { start: paperPoint, end: paperPoint, backward: optional(flag) };
const isSelection = shape<WordHistorySelection>({
  ...rangeFields,
  additive: optional(flag),
  collected: optional(list(shape({ ...rangeFields, active: flag }))),
});

export function wordViewRanges(wordViewSelectionKey: string) {
  function rememberWordRange(revision: number, selection: WordHistorySelection | undefined): void {
    if (selection) localStorage.setItem(wordViewSelectionKey,JSON.stringify({ revision, selection }));
    else localStorage.removeItem(wordViewSelectionKey);
  }
  function recoverWordRange(revision: number): WordHistorySelection | undefined {
    try {
      const record = obj(readWordPreference(wordViewSelectionKey));
      if (record.revision === revision && isSelection(record.selection)) return record.selection;
    } catch { /* Invalid persisted presentation metadata is ignored. */ }
    return undefined;
  }
  return { rememberWordRange, recoverWordRange };
}

export function wordWindowState(session: Session, selection: Selection) {
  const { app, host, documentRoot: root } = session;
  let dock: { revision: number; top: number; left: number; range?: WordHistorySelection; settings?: () => void } | undefined;

  function preserveDockLayout() {
    const source = session.document;
    if (!source) return;
    if (root.isConnected) {
      dock = { revision: source.revision, ...optionalField('range', selection.range()), top: root.scrollTop, left: root.scrollLeft,
        ...optionalField('settings', preserveWordSettings(host)) };
    }
    return () => {
      if (session.disposed || !root.isConnected) return;
      const location = dock;
      dock = undefined;
      location?.settings?.();
      if (!location || location.revision !== session.document?.revision) return;
      if (location.range && !location.settings) selection.place(location.range);
      root.scrollTo({ top: location.top, left: location.left, behavior: 'instant' });
    };
  }
  function preserveCloseSelection() {
    const revision = session.document?.revision;
    const range = selection.range(true);
    if (!range) return;
    return () => {
      if (!session.disposed && root.isConnected && session.document?.revision === revision && selection.editable())
        selection.place(range, true);
    };
  }
  function position(remember = false): WordTabPosition | undefined {
    const source = session.document;
    if (!source) return;
    if (remember && selection.editable()) selection.remember(source.revision);
    return { id: source.id, revision: source.revision, mode: source.mode, layout: selection.layout, top: root.scrollTop, left: root.scrollLeft };
  }
  function restore(prior?: WordTabPosition) {
    const source = session.document;
    if (!source) return;
    const detached = app.officeWindow;
    const fromWindow = detached?.position?.id === source.id ? detached.position : undefined;
    if (detached && fromWindow) delete detached.position;
    const saved = prior ?? fromWindow;
    // Apply scroll coordinates only after pagination and caret restoration.
    if (saved && saved.id === source.id && saved.revision === source.revision &&
        saved.mode === source.mode && saved.layout === selection.layout)
      root.scrollTo({ top: saved.top, left: saved.left, behavior: 'instant' });
  }
  async function pendingExit() {
    while (selection.pendingWindow) await selection.pendingWindow;
    await session.pending;
    // Leave the native input client attached until composition has ended.
    if (selection.composing()) return 'composing' as const;
    return selection.equationChanged() ? 'draft' as const : 'ready' as const;
  }
  return {
    position, restore, preserveDockLayout,
    leave() {
      const source = session.document;
      if (!source || !selection.editable()) return false;
      selection.remember(source.revision);
      return true;
    },
    get preserveCloseSelection() { return selection.editable() ? preserveCloseSelection : undefined },
    get pendingExit() { return session.document ? pendingExit : undefined },
  };
}
