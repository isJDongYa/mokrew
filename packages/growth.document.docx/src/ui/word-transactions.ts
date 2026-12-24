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
import { optionalField, object as obj, records as list, stringValue as text, numeric as number, type Fields } from '@mokrew/contracts/field-values';
import { wordLogicalRevisions } from '@mokrew/docx-shared/revision-selection';
import { wordPaperSelection } from './word-paper-input.js';
import { wordParagraphSelection } from './word-paragraphs.js';
import type { WordHistorySelection } from './word-paper-input.js';
import type { WordEditingContext } from './word-editing.js';
import { SelectionHistory } from '@mokrew/document/ui/selection-history';
import type { WordPaperChange } from './word-typing.js';
import { wordCommandTarget } from './word-command-target.js';
import { planWordInsertion, focusWordMath } from './word-insertion-focus.js';

type SelectionChange = { before?: WordHistorySelection; after?: WordHistorySelection };
type Update = {
  id: string;
  cursor: number;
  revision: number;
  change?: { historyMerged?: boolean; selection?: WordHistorySelection; warnings?: Fields[] };
};

export function createWordTransactions(context: WordEditingContext, closePaste: () => void) {
  const { lifetime, documentRoot, wordTarget, currentWordRange } = context;
  const history = new SelectionHistory<WordHistorySelection>();
  const revisions = new SelectionHistory<{ id?: string; resolvedIndex?: number }>();
  let pendingWordSize: { paragraph: string; base: number; committed?: number } | undefined;
  let historySelection: WordHistorySelection | undefined;

  function begin(data: Fields, expected: number, selection?: SelectionChange,
      makePaperChange?: () => WordPaperChange | undefined | Promise<WordPaperChange | undefined>) {
    // A paragraph dialog can open while a preceding size edit is still
    // painting. Only chain these two local, disjoint changes to the same
    // paragraph. An unrelated edit must still fail the revision check.
    const queuedWordCommand = !data.direction && !makePaperChange ? obj(data.command) : undefined;
    const predecessor = queuedWordCommand?.kind === 'word.setParagraphFormat' && queuedWordCommand.paragraphId === pendingWordSize?.paragraph
      && pendingWordSize?.base === expected ? pendingWordSize : undefined;
    const sizeEdit: typeof pendingWordSize = queuedWordCommand?.kind === 'word.setRunFormat' && typeof queuedWordCommand.paragraphId === 'string'
      && typeof obj(queuedWordCommand.format).fontSize === 'number' && Object.keys(obj(queuedWordCommand.format)).length === 1
      ? { paragraph: queuedWordCommand.paragraphId, base: expected } : undefined;
    pendingWordSize = sizeEdit;
    let beforeSelection = !data.direction
      ? selection?.before ?? (wordTarget.cellRange ? undefined :
        context.selection.preview.heldRange ?? currentWordRange()) : undefined;

    function prepare() {
      closePaste();
      const change = makePaperChange?.();
      return change instanceof Promise ? change.then(prepareEdit) : prepareEdit(change);
    }
    function prepareEdit(paperChange?: WordPaperChange) {
      const current = context.document;
      if (!current || makePaperChange && !paperChange) return;
      const { id, revision: currentRevision } = current;
      if (paperChange) {
        const { command } = paperChange;
        data = { command, typingGroup: paperChange.typingGroup, typingCount: paperChange.typingCount,
          wordParagraphUpdate: command.kind === 'word.editTextSelection' && context.review.mode === 'markup'
            && context.markupRevision === currentRevision };
        selection = paperChange.selection;
        beforeSelection = selection.before;
      }
      data = wordCommandTarget(context, data);
      const mutation = obj(data.command);
      const focus = planWordInsertion(context, data, mutation);
      const reviewBefore = mutation.kind === 'word.resolveRevision' ? {
        active: context.review.activeId,
        resolved: text(mutation.revisionId),
        order: wordLogicalRevisions(list(context.model.revisions)),
      } : undefined;
      const beforeComments = mutation.kind === 'word.addComment'
        ? new Set(list(context.model.comments).map(comment => comment.id)) : undefined;

      let commandData = data;
      if (!data.direction) {
        if (!selection && mutation.kind === 'word.insertHardBreak') {
          // The first break moves to the next page/column. With a blank page the
          // caret belongs between the two breaks, not after the second one.
          const id = text(mutation.paragraphId);
          const offset = number(mutation.offset) + 1;
          selection = { ...optionalField('before', beforeSelection), after: wordParagraphSelection(id, offset, offset) };
        }
        commandData={...commandData,beforeSelection,afterSelection:selection?.after};
      }

      const revision = paperChange || predecessor?.committed === currentRevision || data.direction
        ? currentRevision : expected;
      return { commandData, revision, accepted };

      function accepted(previousCursor: number, update: Update) {
        if (sizeEdit && update.id === id && update.revision === sizeEdit.base + 1) sizeEdit.committed = update.revision;
        if (!lifetime.aborted && !data.direction && update.id===id &&
            update.change?.warnings?.some(w=>w.reason==='text-box-alternates-preserved')) {
          context.app.alert(context.app.language==='en'
            ? 'Edited the visible text box. Other versions were preserved and may show different text or formatting in another app.'
            : '已修改当前文本框。文件中还有未同步的备用内容，其他应用显示的文字或格式可能不同。');
        }
        const revisedWordPaste = data.replaceWordPaste === true;
        const mergedTyping = !!paperChange && update.change?.historyMerged===true;
        const movedWordCursor = (update.cursor !== previousCursor || mergedTyping);
        if (movedWordCursor && (data.direction === 'undo' || data.direction === 'redo')) {
          historySelection = history.restore(data.direction, previousCursor, update.cursor) ?? update.change?.selection;
        }
        if (paperChange && movedWordCursor) {
          const after = paperChange.selection.after;
          if (paperChange.canRestore()) historySelection = after;
          else {
            const retained = wordPaperSelection(documentRoot);
            if (retained && after && mutation.kind === 'word.editTextSelection') {
              const start = number(mutation.startOffset), end = number(mutation.endOffset);
              const offset = after.start.offset;
              const rebase = (point: WordHistorySelection['start']) => point.paragraphId !== mutation.paragraphId || point.offset <= start
                ? point : { ...point, offset: offset + Math.max(0, point.offset - end) };
              historySelection = { ...retained, start: rebase(retained.start), end: rebase(retained.end) };
            } else historySelection = retained;
          }
        } else if ((movedWordCursor || revisedWordPaste) && selection?.after) {
          historySelection = selection.after;
        } else if (movedWordCursor && !data.direction && beforeSelection) {
          const operations = mutation.kind === 'document.batch' ? list(mutation.commands) : [mutation];
          if (operations.length && operations.every(item => ['word.setRunFormat', 'word.setParagraphFormat', 'word.setSectionLayout', 'word.setSectionLineNumbers', 'word.editList',
            'word.updateStyle', 'word.renameBookmark', 'word.positionTable', 'word.setTableProperties',
            'word.resizeTableColumn', 'word.setTableRowProperties', 'word.resizeTable', 'word.moveTable',
            'word.setTableCellProperties', 'word.patchTableCellBorders', 'word.setTextBoxDirection',
            'word.insertTableRow', 'word.insertTableColumn', 'word.setEditableRange', 'word.setDocumentProtection'].includes(text(item.kind))
            || item.kind === 'word.editPageStory' && item.paragraphFormat
            || (item.kind === 'word.editTextBoxParagraph' || item.kind === 'word.editPageStory' || item.kind === 'word.editNoteRange') && item.format
            || item.kind === 'word.updateContentControl' && obj(item.range).formatOnly === true)) {
            historySelection = beforeSelection;
          }
        }

        const textUpdate = paperChange && {
          paragraph: mutation.kind === 'word.editTextSelection' && paperChange.canRestore() ? text(mutation.paragraphId) : undefined,
        };
        function afterRender() {
          paperChange?.committed(update.revision);
          const placed = focus(update.revision, movedWordCursor, !!selection);
          if (placed) selection = { ...optionalField('before', beforeSelection), after: placed };
          if (movedWordCursor) {
            if (!data.direction && !reviewBefore) revisions.discardFrom(update.cursor);
            if (reviewBefore && !data.direction) {
              const index = reviewBefore.order.findIndex(item => item.id === reviewBefore.resolved);
              // Only the main button supplies an in-place result. The revision
              // chooser continues to the next visible change in the document.
              const resolved = index >= 0 && !!selection?.after;
              const candidates = index < 0 ? reviewBefore.order
                : [...reviewBefore.order.slice(index + 1), ...reviewBefore.order.slice(0, index).reverse()];
              const visible = new Set(wordLogicalRevisions(list(context.model.revisions)).filter(context.review.visible).map(item => item.id));
              const after = resolved ? undefined : candidates.find(item => visible.has(item.id));
              const resolvedIndex = resolved ? index : undefined;
              revisions.record(update.cursor, { id: reviewBefore.resolved }, { ...optionalField('id', after && text(after.id)), ...optionalField('resolvedIndex', resolvedIndex) });
              if (reviewBefore.active === context.review.activeId) context.locateReview(after && text(after.id), undefined, resolvedIndex);
            } else if (data.direction) {
              const location = revisions.restore(data.direction, previousCursor, update.cursor);
              if (location) context.locateReview(location.id, undefined, location.resolvedIndex);
            }
          }
          if ((movedWordCursor || revisedWordPaste) && !data.direction) {
            if (lifetime.aborted && selection?.after) context.remember(update.revision,selection.after);
            history.record(update.cursor, beforeSelection, selection?.after ?? currentWordRange(), mergedTyping);
          }

          focusWordMath(context, mutation);
          if (beforeComments) {
            const added = list(context.model.comments).find(comment => !comment.replyToCommentId && !beforeComments.has(comment.id));
            if (added) context.selectComment(text(added.id));
          }

        }
        return { textUpdate, afterRender };
      }
    }
    // Release the adjacent-size exception on every exit, including rejection.
    function observe(task: Promise<void>) {
      const release = () => {
        if (pendingWordSize === sizeEdit) pendingWordSize = undefined;
      };
      void task.then(release, () => {
        if (sizeEdit) delete sizeEdit.committed;
        release();
      });
    }
    return { prepare, observe: sizeEdit ? observe : undefined };
  }

  return {
    begin, history,
    get selection() { return historySelection },
    set selection(value: WordHistorySelection | undefined) { historySelection = value },
    clear() { history.clear(); revisions.clear() },
  };
}
