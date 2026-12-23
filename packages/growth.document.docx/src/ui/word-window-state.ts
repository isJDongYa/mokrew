import { readWordPreference } from './word-values.js';
import { object as obj, numeric as number } from '@mokrew/contracts/field-values';
import type { WordTabPosition } from '@mokrew/growth.web/ui/web';
import type { WordEditorHost } from './word-editor.js';
import type { WordHistorySelection } from './word-paper-input.js';
import { preserveWordSettings } from './word-settings.js';

type Session = Pick<WordEditorHost, 'app' | 'host' | 'documentRoot' | 'document' | 'disposed' | 'pending'>;
interface Selection {
  readonly layout: WordTabPosition['layout'];
  editable(): boolean;
  range(visibleFallback?: boolean): WordHistorySelection | undefined;
  place(range: WordHistorySelection, focus?: boolean): void;
  remember(revision: number): void;
  readonly pendingWindow?: Promise<void>;
  composing(): boolean;
  equationChanged(): boolean;
}

export function wordViewRanges(wordViewSelectionKey: string) {
  function rememberWordRange(revision: number, selection: WordHistorySelection | undefined): void {
    if (selection) localStorage.setItem(wordViewSelectionKey,JSON.stringify({ revision, selection }));
    else localStorage.removeItem(wordViewSelectionKey);
  }
  function recoverWordRange(revision: number): WordHistorySelection | undefined {
    try {
      const record = obj(readWordPreference(wordViewSelectionKey));
      const selection = obj(record.selection);
      const start = obj(selection.start), end = obj(selection.end);
      if (record.revision === revision && typeof start.paragraphId === 'string' && typeof end.paragraphId === 'string'
        && Number.isSafeInteger(start.offset) && Number.isSafeInteger(end.offset)
        && number(start.offset) >= 0 && number(end.offset) >= 0) return selection as WordHistorySelection;
    } catch { /* Invalid persisted presentation metadata is ignored. */ }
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
      dock = { revision: source.revision, range: selection.range(), top: root.scrollTop, left: root.scrollLeft,
        settings: preserveWordSettings(host) };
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
