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
import type { WordCommand, WordDocumentEditCommand } from '../engine/docxRuntime/wordTypes.js';
import { optionalField, itemAt, object as obj, stringValue as text, records as list, type Fields } from '@mokrew/contracts/field-values';
import { inlineText, replaceRunText, textReplacement } from '@mokrew/document/ui/document-inline';
import { officeLabel } from '@mokrew/workbench/ui/values';
import { wordBodySiblings, wordParagraphSelection, newWordParagraphId } from './word-paragraphs.js';
import { wordSourceOffset, wordFragmentStart } from './word/render/word-paragraph-flow.js';
import { isWordTextEditable } from './word-format-controls.js';
import type { WordHistorySelection } from './word-paper-input.js';
import type { WordEditingContext } from './word-editing.js';
import type { createWordProofing } from './word-editor-proofing.js';

export function createWordParagraphEditing(context: WordEditingContext, proofing: ReturnType<typeof createWordProofing>) {
  let submitted: Promise<void> | undefined;
  const { app, documentRoot, wordEditable } = context;
  const { wordNodes, wordNoteParagraphs, wordPageStoryParagraphs, wordTextBoxParagraphs } = context.paragraphs;
  const carets = new WeakMap<HTMLElement, number>();

  function editableText(id: string) {
    const block = wordNodes.get(id);
    if (!wordEditable() || context.inStory || !block || block.type !== 'paragraph' || block.parentContentControlId ||
        wordNoteParagraphs.has(id) || wordPageStoryParagraphs.has(id) || wordTextBoxParagraphs.has(id) ||
        obj(obj(context.model.settings).documentProtection).enforcement || !isWordTextEditable(list(block.runs))) return;
    return text(block.text);
  }
  async function replaceText(id: string, before: string, after: string, target?: { start: number; end: number }) {
    await context.commitInline();
    if (editableText(id) !== before) {
      throw new Error(officeLabel(app, ['原段落已更改，请重新定位后输入。','The paragraph changed. Select the text again.']));
    }
    const command = wordTextMutation(id, before, after, target);
    if (command) await context.write({ command });
  }

  function wordBodyParagraphBefore(id: string): Fields | undefined {
    const siblings = wordBodySiblings(list(context.model.blocks), id);
    const previous = siblings?.[siblings.findIndex(block => block.id === id) - 1];
    return previous?.type === 'paragraph' ? previous : undefined;
  }
  function staticWordInputRange(paragraph: HTMLElement, fallback: number): { start: number; end: number } {
    const selection = window.getSelection();
    if (selection?.rangeCount) {
      const range = selection.getRangeAt(0);
      if (paragraph.contains(range.startContainer) && paragraph.contains(range.endContainer)) {
        return {
          start: wordSourceOffset(paragraph, { node: range.startContainer, offset: range.startOffset }),
          end: wordSourceOffset(paragraph, { node: range.endContainer, offset: range.endOffset }),
        };
      }
    }
    return { start: fallback, end: fallback };
  }
  function wordTextMutation(paragraphId: string, original: string, value: string, target?: { start: number; end: number }): WordCommand<'word.editTextSelection'> | undefined {
    if (original === value) return undefined;
    const changed = textReplacement(original, value, target);
    return { kind: 'word.editTextSelection', paragraphId, startOffset: changed.start, endOffset: changed.end, text: changed.text };
  }
  function continueWordInput(commands: WordDocumentEditCommand[], paragraphId: string, offset: number, before: WordHistorySelection): void {
    app.act(async () => {
      await context.write({ command: commands.length === 1 ? itemAt(commands, 0) : { kind: 'document.batch', commands } },
        { before, after: wordParagraphSelection(paragraphId, offset, offset) });
      const target = documentRoot.querySelector<HTMLElement>('p[data-paragraph="' + CSS.escape(paragraphId) + '"][data-inline-editable]');
      if (!target || !wordEditable()) return;
      const page = Number(target.closest<HTMLElement>('[data-document-page]')?.dataset.documentPage);
      if (page > 0 && page !== context.pagination.page) context.openPage(page);
      target.scrollIntoView({ block: 'nearest' });
      editWordParagraph(target, undefined, { start: offset, end: offset });
    });
  }
  function editWordParagraph(paragraph: HTMLElement, insert?: string, retained?: { start: number; end: number }): void {
    const id = paragraph.dataset.paragraph;
    const block = id && wordNodes.get(id);
    if (!id || !block || context.document?.format !== 'docx' || !wordEditable()) return;
    const original = text(block.text);
    const fallback = Math.min(original.length, carets.get(paragraph) ?? (paragraph.dataset.wordFragmentStart ? wordFragmentStart(paragraph) : original.length));
    const range = retained ?? staticWordInputRange(paragraph, fallback);
    let before = wordParagraphSelection(id,range.start,range.end);
    let after = before;
    let typingStarted = insert !== undefined;
    const tracked = context.model.trackChanges === true;
    inlineText(paragraph, app.tr('paragraph'), original, value => {
      const change: WordCommand<'word.setParagraph' | 'word.editTextSelection'> | undefined = tracked ? { kind: 'word.setParagraph', paragraphId: id, runs: replaceRunText(list(block.runs), value) }
        : wordTextMutation(id, original, value);
      if (change) app.act(() => {
        const task = context.write({ command: change }, { before, after });
        submitted = context.pending;
        return task;
      });
    }, { ...range, ...optionalField('insert', insert) }, { beforeInput(start,end) {
      if (typingStarted) return;
      typingStarted = true;
      before = wordParagraphSelection(id,start,end);
    }, input(event, editor) {
      if (!tracked) proofing.correct(block, editor, event);
    }, select(start, end) {
      after = wordParagraphSelection(id,start,end);
    }, key(event, editor, cancel) {
      if (tracked || event.altKey || event.ctrlKey || event.metaKey) return false;
      const start = editor.selectionStart;
      const end = editor.selectionEnd;
      if (event.key === 'Enter' && event.shiftKey) {
        editor.setRangeText('\n', start, end, 'end');
        editor.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertLineBreak', data: '\n' }));
        return true;
      }
      const typed = wordTextMutation(id, original, editor.value);
      const commands: WordDocumentEditCommand[] = typed ? [typed] : [];
      if (event.key === 'Enter' && !event.shiftKey) {
        const nextId = newWordParagraphId();
        commands.push({ kind: 'word.splitAtSelection', paragraphId: id, startOffset: start, endOffset: end, newParagraphId: nextId });
        cancel();
        continueWordInput(commands, nextId, 0, typed ? before : wordParagraphSelection(id,start,end));
        return true;
      }
      if (event.key === 'Backspace' && start === 0 && end === 0) {
        const previous = wordBodyParagraphBefore(id);
        const previousId = text(previous?.id);
        if (!previousId || !isWordTextEditable(list(previous?.runs))) return false;
        commands.push({ kind: 'word.joinParagraphs', paragraphId: previousId, nextParagraphId: id });
        cancel();
        continueWordInput(commands, previousId, text(previous?.text).length, typed ? before : wordParagraphSelection(id,start,end));
        return true;
      }
      return false;
    } });
  }

  return { get submitted() { return submitted }, edit: editWordParagraph, carets, editableText, replaceText };
}
