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
import { readFont } from './word-action-results.js';
import { object as obj, records as list, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import type { OfficeTypography } from '@mokrew/document/ui/office-typography';
import { mapWordPoint } from '@mokrew/docx-shared/positions';
import type { createWordEditing, WordEditingContext } from './word-editing.js';
import type { WordEditorHost } from './word-editor.js';
import type { createWordReview } from './word-review.js';
import type { createWordMailMerge } from './word-mail-merge.js';
import { rememberWordDocument } from './word-open-document.js';
import { wordPaperSelection, type WordHistorySelection } from './word-paper-input.js';
import { wordParagraphSelection } from './word-paragraphs.js';
import { readWordTypography } from './word-typography.js';
import { patchWordProjection } from './word/word-paragraph-update.js';

type Source = NonNullable<WordEditorHost['document']>;
type Preview<T extends Source = Source> = { document: T; content: Fields };
export type WordTextUpdate<T> = {
  revision: number;
  paragraph?: string;
  update: T & { change?: Parameters<typeof patchWordProjection>[5] };
};

type ViewState = {
  readonly review: ReturnType<typeof createWordReview>;
  readonly editing: ReturnType<typeof createWordEditing>;
  readonly mailMerge: ReturnType<typeof createWordMailMerge> | undefined;
  readonly target: WordEditingContext['wordTarget'];
  editable(): boolean;
  recover(revision: number): WordHistorySelection | undefined;
  restoreLayout(content: Fields): void;
};

export function wordViewRevisions(shell: WordEditorHost, state: ViewState) {
  const { app, scope, tab, documentRoot } = shell;
  const fonts = documentRoot.ownerDocument.fonts;
  let typography: OfficeTypography | undefined;
  let markupRevision: number | undefined;

  function query() {
    return state.review.mode === 'markup' ? undefined : { reviewMode: state.review.projection };
  }

  // A local patch is eligible only on the exact published revision. A mail
  // merge preview always reads the chosen rows from the document session.
  async function read<T extends Source>(get: (fields?: Fields, signal?: AbortSignal) => Promise<Preview<T>>,
      signal: AbortSignal, update?: WordTextUpdate<T>) {
    const { document, snapshot } = shell;
    const merge = document && state.mailMerge?.request();
    const markup = !merge && state.review.mode === 'markup';
    const patch = markup && document && markupRevision === document.revision && update?.paragraph
      ? patchWordProjection(snapshot, scope.id, document.revision, update.revision, update.paragraph, update.update.change)
      : undefined;
    if (patch && update) return { fetched: { document: update.update, content: patch }, markup, patched: true };
    if (!merge) return { fetched: await get(undefined, signal), markup, patched: false };
    try {
      const fetched = await get({ view: 'word-mail-merge-preview', ...merge }, signal);
      return { fetched, markup, patched: false };
    } catch (error) {
      if (shell.disposed || signal.aborted) throw error;
      // A simultaneous edit can change the source behind the row numbers.
      // Restore the template without applying old ordinals to new records.
      const fetched = await get(undefined, signal);
      if (fetched.document.revision === merge.revision || shell.disposed || signal.aborted) throw error;
      state.mailMerge?.leavePreview();
      return { fetched, markup, patched: false };
    }
  }

  async function prepareFonts(content: Fields, changed: boolean, signal: AbortSignal) {
    if (!changed && typography) return;
    const next = await readWordTypography(list(obj(content.word).fonts), resource =>
      app.api('document.resource', { ...scope, resource }, signal).then(readFont), typography);
    if (signal.aborted || shell.disposed || next === typography) return;
    clearFonts();
    for (const face of next.faces) fonts.add(face);
    typography = next;
  }
  function clearFonts() {
    for (const face of typography?.faces ?? []) fonts.delete(face);
    typography = undefined;
  }

  function beforePublish(value: Preview, patched: boolean, paragraph?: string, movement?: Parameters<WordEditorHost['reload']>[0]) {
    const { document } = shell;
    if (!document) {
      state.editing.edits.selection = state.recover(value.document.revision);
      if (!state.editing.edits.selection && !value.document.path && value.document.mode==='edit') {
        const blocks=list(obj(value.content.word).blocks);
        const first=blocks[0];
        if (blocks.length===1 && first?.id && first.type==='paragraph' && !text(first.text))
          state.editing.edits.selection=wordParagraphSelection(text(first.id),0,0);
      }
      state.restoreLayout(value.content);
    }
    if (movement && document && document.revision === movement.from
      && value.document.revision === movement.to && state.editable() && !state.editing.typing.events.composing
      && documentRoot.contains(window.document.activeElement)) {
      // Use the most recent paper selection. The reader may have moved it
      // since the status request. A skipped revision is never guessed.
      const range = wordPaperSelection(documentRoot);
      if (range) {
        const start = mapWordPoint(range.start, movement.changes);
        const end = mapWordPoint(range.end, movement.changes);
        state.editing.edits.selection = { ...range, start, end };
        // The viewer may have moved the caret while the Agent was editing.
        // Keep the viewer's own endpoints for one identified history step.
        // A page break or section change may move the whole selection
        // without changing any text offsets. Its history step still needs
        // the viewer's range when undo rebuilds the paper.
        if (movement.to === movement.from + 1 &&
            value.document.cursor === document.cursor + 1) {
          state.editing.edits.history.record(value.document.cursor, range, state.editing.edits.selection);
        }
      }
    }
    const sameWordView = patched && document?.mode === 'edit' && value.document.mode === 'edit'
      && document.path === value.document.path
      && state.target.paragraph?.id === paragraph && state.target.start === state.target.end;
    if (value.document.path && document?.path !== value.document.path && tab.localFile)
      rememberWordDocument(app, tab.workspaceId, value.document.path);
    if (state.editing.proofing.suggestionsOpen && (value.document.revision!==document?.revision
        || value.document.mode!=='edit' || value.document.id!==document?.id)) app.popups.close();
    return sameWordView;
  }

  function published(markup: boolean, patched: boolean) {
    const { document, snapshot } = shell;
    if (!document) return;
    markupRevision = markup ? document.revision : undefined;
    if (patched) documentRoot.dataset.wordParagraphRevision = String(document.revision);
    else delete documentRoot.dataset.wordParagraphRevision;
    if (state.review.displayMode !== 'markup') {
      if (list(obj(snapshot.word).revisions).length || list(obj(snapshot.word).comments).length) {
        state.review.resetEmptyDisplay();
      } else if (state.review.mode !== 'markup') state.review.setMode('markup');
    }
  }

  return {
    query, read, prepareFonts, beforePublish, published, dispose: clearFonts,
    get typography() { return typography },
    get markupRevision() { return markupRevision },
  };
}
