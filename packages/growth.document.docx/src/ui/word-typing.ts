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
import type { WordRunPatch } from '../engine/docxRuntime/wordCommandInputs.js';
import type { WordDocumentEditCommand } from '../engine/docxRuntime/wordTypes.js';
import type { createWordReview } from './word-review.js';
import type { Tab } from '@mokrew/workbench/workbench';
import { omitUndefined, optionalField, records as list, object as obj, stringValue as text } from '@mokrew/contracts/field-values';
import { element, button } from '@mokrew/workbench/ui/elements';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { mapWordComposition, type WordPositionChange } from '@mokrew/docx-shared/positions';
import { bindWordPaperInput, type WordHistorySelection, type WordPaperInput, type WordPaperRange } from './word-paper-input.js';
import { planWordPaperEdit } from './word-paper-edit.js';
import { isWordTextEditable } from './word-format-controls.js';
import type { WordEditingContext } from './word-editing.js';

export type WordTypingStyle = { paragraphId: string; offset: number; format: WordRunPatch };

export type WordPaperChange = {
  command: WordDocumentEditCommand;
  typingGroup?:string;
  typingCount?:number;
  selection: { before: WordHistorySelection; after: WordHistorySelection };
  canRestore: () => boolean;
  committed: (revision: number) => void;
};

export type WordTypingHost = {
  readonly inStory: boolean;
  readonly review: Pick<ReturnType<typeof createWordReview>, 'mode' | 'activeId' | 'visible' | 'projection'>;
  readonly pending: Promise<void>;
  formsProtected(): boolean;
  overtype(): boolean;
  scheduleRibbon(): void;
  place(range: WordHistorySelection, reveal?: boolean): boolean;
  history(direction: 'undo' | 'redo'): void;
  positions(revision: number): Promise<{ revision: number; wordPositionChanges?:readonly WordPositionChange[] }>;
  reload(movement?: {from: number; to: number; changes: readonly WordPositionChange[]}): Promise<void>;
  enqueue(prepare: () => WordPaperChange | undefined | Promise<WordPaperChange | undefined>): Promise<void>;
};

const unsentWordText = new WeakMap<Tab, string>();

export function createWordTyping(context: WordEditingContext, copy: (plain: string, html: string) => Promise<void>) {
  const { app, tab, documentRoot, wordTarget, wordEditable, paragraphs } = context;
  const { wordNodes, wordControlParagraphs, wordPageStoryParagraphs, wordNoteParagraphs, wordTextBoxParagraphs } = paragraphs;
  const local = (caption: Caption) => officeLabel(app, caption);
  let wordTyping: WordTypingStyle | undefined;
  const wordRecovery = element('div', 'word-input-recovery');
  const clearWordRecovery = () => {
    unsentWordText.delete(tab);
    wordRecovery.hidden = true;
  };
  const copyRecovery = button(local(['复制未提交文字', 'Copy unsubmitted text']), () => app.act(async () => {
    const value = unsentWordText.get(tab);
    if (!value) return;
    await copy(value, '');
    if (unsentWordText.get(tab) === value) clearWordRecovery();
  }), 'copy', 'icon-button');
  const dismissRecovery = button(local(['清除未提交文字', 'Discard unsubmitted text']), clearWordRecovery, 'x', 'icon-button');
  wordRecovery.append(copyRecovery, dismissRecovery);
  wordRecovery.hidden = !unsentWordText.has(tab);
  for (const button of [copyRecovery, dismissRecovery]) button.addEventListener('pointerdown', event => event.preventDefault());
  const typingSession = crypto.randomUUID();
  let interactionId = 0;
  let paperReceipt: { revision: number; interaction: number; range: WordHistorySelection; editedParagraph?: string } | undefined;
  // Accumulate only keys waiting behind an outstanding commit, at the same
  // collapsed caret. No timer, no speculative DOM. Seal before the AST edit.
  let waitingKeys: {input:WordPaperInput; tail:Promise<void>; interaction:number; revision:number} | undefined;
  function applyWordPaperInput(input: WordPaperInput, overtype = false): void {
    // A cell selected from the inner edge has a native insertion anchor for
    // IME, while the replacement range comes from the logical cell contents.
    const selectedCell = wordTarget.cellRange;
    if (selectedCell && selectedCell.startCellId === selectedCell.endCellId
      && (input.type === 'insertText' || input.type === 'insertReplacementText') && input.text) {
      const blocks = list(wordTarget.cell?.blocks);
      const first = blocks[0], last = blocks.at(-1);
      if (!first || !last || first.id !== input.range.start.paragraphId
        || blocks.some(block => block.type !== 'paragraph' || block.parentContentControlId || !isWordTextEditable(list(block.runs)))) return;
      input = omitUndefined({ ...input, targetRange: undefined, range: {
        start: { paragraphId: text(first.id), offset: 0 },
        end: { paragraphId: text(last.id), offset: text(last.text).length },
      } });
      context.formatBar?.();
    }
    const canType = () => wordEditable() || context.formsProtected() && wordControlParagraphs.has(input.range.start.paragraphId);
    if (context.document?.mode !== 'edit' || !canType()
      || !input.type.startsWith('delete') && !['insertText', 'insertReplacementText', 'insertLineBreak', 'insertParagraph'].includes(input.type)) return;
    const protection=obj(obj(context.model.settings).documentProtection);
    if (protection.enforcement && protection.edit==='comments') {
      app.alert(local(['此文档仅允许编辑批注。','Only comments can be edited in this document.']));
      return;
    }
    const revision = context.document.revision;
    if (context.inStory && !wordPageStoryParagraphs.has(input.range.start.paragraphId)) return;
    const interaction = interactionId;
    const anchor = input.range.start.paragraphId;
    const sameCaret = (range:WordPaperRange) => [range.start,range.end].every(point =>
      point.paragraphId === anchor && point.offset === input.range.start.offset && !point.inlinePicture
      && point.repeatedOnPage === input.range.start.repeatedOnPage && point.fragmentEnd === input.range.start.fragmentEnd);
    const plainKey = input.type === 'insertText' && !input.composed && !wordTyping && !context.inStory
      && !protection.enforcement && !context.model.trackChanges && !wordControlParagraphs.has(anchor)
      && !wordNoteParagraphs.has(anchor) && !wordTextBoxParagraphs.has(anchor)
      && input.text.length === 1 && /^[\p{L}\p{N}]$/u.test(input.text)
      && sameCaret(input.range) && (!input.targetRange || sameCaret(input.targetRange));
    if (plainKey && waitingKeys?.tail === context.pending && waitingKeys.revision === revision
        && waitingKeys.interaction === interaction && sameCaret(waitingKeys.input.range) && waitingKeys.input.text.length < 64) {
      waitingKeys.input.text += input.text;
      return;
    }
    const queuedKeys = plainKey ? {input,tail:context.pending,interaction,revision} : undefined;
    waitingKeys = queuedKeys;
    const textAtInput = anchor === input.range.end.paragraphId ? wordNodes.get(anchor)?.text : undefined;
    let confirmedRange: WordHistorySelection | undefined;
    const makeChange = (): WordPaperChange | undefined => {
      if (waitingKeys?.input === input) waitingKeys = undefined;
      if (!context.document || !canType()) return;
      const original = context.document.revision === revision;
      const receipt = paperReceipt?.revision === context.document.revision ? paperReceipt : undefined;
      const previous = receipt?.interaction === interaction ? receipt : undefined;
      const unchanged = receipt?.editedParagraph && receipt.editedParagraph !== anchor
        && textAtInput !== undefined && wordNodes.get(anchor)?.text === textAtInput;
      if (!confirmedRange && !original && !previous && !unchanged) {
        throw new Error(local(['排版已更新，请重新定位后输入。', 'The document changed. Place the cursor again to continue editing.']));
      }
      const before = confirmedRange ?? (original || unchanged ? input.range : previous?.range);
      const edit = before && planWordPaperEdit({
        app, word:context.model, paragraphs, ...optionalField('typing', wordTyping), storyActive:context.inStory,
        inTable:!!wordTarget.table, markup:context.review.mode==='markup', overtype,
      }, input, before, original ? input.targetRange : undefined);
      if (!edit || !before) return;
      return {
        command: edit.command, selection: { before, after: edit.after },
        ...(plainKey && input.text.length > 1 ? {typingCount:input.text.length} : {}),
        ...(input.type==='insertText' && !input.composed ? {typingGroup:typingSession+':'+interaction} : {}),
        canRestore: () => interaction === interactionId && documentRoot.contains(window.document.activeElement),
        committed: revision => {
          const editedParagraph = edit.command.kind === 'word.editTextSelection' ? before.start.paragraphId : undefined;
          paperReceipt = { revision, interaction, range: edit.after, ...optionalField('editedParagraph', editedParagraph) };
          if (wordTyping && interaction === interactionId) {
            wordTyping = { ...edit.after.start, format: wordTyping.format };
            context.scheduleRibbon();
          }
        },
      };
    };
    // During an IME session the native marked range owns the DOM. The
    // watcher defers reloads, so reconcile the committed text only once, when
    // composition finishes. Never resubmit a stale command or a candidate.
    const finishComposition = async () => {
      if (!context.document || context.lifetime.aborted) return;
      if (context.document.revision !== revision) return makeChange();
      const status = await context.positions(revision);
      if (context.lifetime.aborted || !context.document) return;
      if (status.revision === revision && context.document.revision === revision) return makeChange();
      const changes = status.wordPositionChanges;
      const mapped = changes && mapWordComposition(input.range, changes);
      if (context.document.revision === revision && !events.composing)
        await context.reload(changes && {from:revision, to:status.revision, changes});
      const current = mapped && wordNodes.get(mapped.start.paragraphId)?.text;
      if (!mapped || !context.document || context.lifetime.aborted || !canType() || context.document.revision !== status.revision
        || events.composing || typeof textAtInput !== 'string' || typeof current !== 'string'
        || mapped.end.offset > current.length
        || current.slice(mapped.start.offset,mapped.end.offset) !== textAtInput.slice(input.range.start.offset,input.range.end.offset)) {
        throw new Error(local(['输入期间选区已更改。文字已保留，请重新选择插入位置。',
          'The selection changed during composition. Your text has been kept. Select a new insertion point.']));
      }
      confirmedRange = mapped;
      return makeChange();
    };
    app.act(async () => {
      try {
        const commit = context.enqueue(input.composed ? finishComposition : makeChange);
        if (queuedKeys) queuedKeys.tail = context.pending;
        await commit;
      }
      catch (error) {
        if (input.text) {
          unsentWordText.set(tab, (unsentWordText.get(tab) ?? '') + input.text);
          wordRecovery.hidden = false;
        }
        throw error;
      }
    });
  }
  const events = bindWordPaperInput(documentRoot, context.lifetime, {
    input: key=>applyWordPaperInput(key,context.overtype()),
    restore: range => { context.place(range) },
    history: direction => context.history(direction),
  });

  return {
    input: applyWordPaperInput, events, recovery: wordRecovery,
    get interaction() { return interactionId },
    get current() { return wordTyping },
    set current(value) { wordTyping = value },
    navigate() { interactionId++; wordTyping = undefined },
  };
}
