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
import { wordPaperSelection } from './word-paper-input.js';
import type { WordEditingContext, createWordEditing } from './word-editing.js';
import type { WordHistorySelection } from './word-paper-input.js';
export type WordViewportAnchor = { id: string; offset: number; top: number };

export function createWordEditMode(context: WordEditingContext, wordEditing: ReturnType<typeof createWordEditing>, ops: {
  mode: HTMLButtonElement;
  anchor(): WordViewportAnchor | undefined;
  readonly bodyRange: WordHistorySelection | undefined;
  leaveStory(anchor: WordViewportAnchor | undefined): void;
}) {
  const { documentRoot, wordEditable, currentWordRange } = context;
  const { mode } = ops;
  let wordEditAnchor: WordViewportAnchor | undefined;
  let restoreWordSelection = false;
  let wordModeSelection: { revision: number; range: WordHistorySelection } | undefined;
  let wordModeHandoff:typeof wordModeSelection;
  mode.addEventListener('blur',()=>{wordModeHandoff=undefined},{signal:context.lifetime});
  mode.addEventListener('pointercancel',()=>{wordModeHandoff=undefined},{signal:context.lifetime});
  mode.addEventListener('pointerdown', event => {
    if (context.document?.mode === 'edit') {
      if (event.button===0) {
        const range=wordEditing.typing.events.prepareHandoff();
        // Blur may finish the composition before click. Keep the preedit's
        // original selection, not the collapsed range left by the button.
        wordModeHandoff=range&&{revision:context.document.revision,range};
        // Explicitly release the platform input context before replacing the
        // editable page. Cancelling the DOM preedit alone leaves its panel open.
        if (wordEditing.typing.events.composing) mode.focus({ preventScroll:true });
      }
      event.preventDefault();
    }
  }, {signal: context.lifetime});
  function begin() {
    const handoff=wordModeHandoff;
    wordModeHandoff=undefined;
    const unfinished = context.document?.mode === 'edit' ? wordEditing.typing.events.discard() : undefined;
    return (edit: boolean, revision: number) => {
      if (edit) wordEditAnchor = ops.anchor();
      else {
        const range = ops.bodyRange ?? unfinished
          ?? (handoff?.revision===revision ? handoff.range : undefined)
          ?? wordPaperSelection(documentRoot) ?? currentWordRange();
        wordModeSelection = range && { revision, range };
        ops.leaveStory(wordEditAnchor);
        wordEditing.painter.set();
      }
      restoreWordSelection = edit;
      return (updatedRevision: number) => {
        // A successful mode transition advances the session revision even
        // without changing the AST. Bind the saved range to the source revision
        // and carry it through only this authorized transition.
        if (wordModeSelection) {
          if (wordModeSelection.revision !== revision) wordModeSelection=undefined;
          else {
            wordModeSelection={revision:updatedRevision,range:wordModeSelection.range};
            if(edit)wordEditing.edits.selection=wordModeSelection.range;
          }
        }
        // Re-establish the macOS text client as soon as editing is authorized.
        // Waiting for the rebuilt pages to claim focus can make AppKit consume
        // the first key without sending marked text. The paper root survives
        // page replacement. Restore only a selection from this exact revision.
        const resumeWordInput = edit && wordEditable()
          && wordModeSelection?.revision===updatedRevision && /^Mac/u.test(navigator.platform)
          && window.document.activeElement===mode && documentRoot.isConnected;
        if(resumeWordInput) {
          documentRoot.spellcheck=false;
          documentRoot.contentEditable='true';
          documentRoot.focus({preventScroll:true});
          if(wordEditing.edits.selection)context.place(wordEditing.edits.selection,false);
        }
        if (resumeWordInput) return () => {
          if (!documentRoot.hasAttribute('data-word-paper-editor')) {
            documentRoot.removeAttribute('contenteditable');
            documentRoot.removeAttribute('spellcheck');
          }
        };
        return undefined;
      };
    };
  }
  return {
    begin,
    get restoring() { return restoreWordSelection },
    restored() { restoreWordSelection = false },
    remember(revision: number, range: WordHistorySelection) {
      wordModeSelection = { revision, range };
      if (wordEditable()) wordEditing.edits.selection = range;
    },
  };
}
