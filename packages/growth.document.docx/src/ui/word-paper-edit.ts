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
import { type WordTypingStyle } from './word-typing.js';
import type { WordDocumentEditCommand, WordCommand } from '../engine/docxRuntime/wordTypes.js';
import { wordTextControlEdit } from './word-control-design.js';
import { optionalField, itemAt, object as obj, records as list, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import { replaceRunText, textReplacement } from '@mokrew/document/ui/document-inline';
import type { Workbench } from '@mokrew/growth.web/ui/web';
import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import { isFormatOnlyControl } from './word-control-design.js';
import { isWordTextEditable, wordRangePermission } from './word-format-controls.js';
import { wordAutomaticList } from './word-list-tools.js';
import { wordCorrection, wordProofingLocale } from './word-proofing.js';
import { wordOvertypeEnd } from './word-status.js';
import type { WordHistorySelection, WordPaperInput } from './word-paper-input.js';
import { newWordParagraphId, pageStoryParagraphId, wordBodySiblings, wordBoxParagraphId, wordClipboardText,
  wordNoteParagraphId, wordParagraphSelection, type WordParagraphIndex } from './word-paragraphs.js';

type PaperContext = {
  app: Workbench;
  word: Fields;
  paragraphs: WordParagraphIndex;
  typing?: WordTypingStyle;
  storyActive: boolean;
  inTable: boolean;
  markup: boolean;
  overtype: boolean;
};

// Plan one AST transaction against the current projection. The caller alone
// submits it and restores the returned selection after the revision is accepted.
export function planWordPaperEdit(context: PaperContext, input: WordPaperInput,
    range: WordHistorySelection, target?: WordHistorySelection): { command: WordDocumentEditCommand; after: WordHistorySelection } | undefined {
  const {app,word,paragraphs,typing:wordTyping,storyActive,inTable,markup,overtype}=context;
  const {wordNodes,wordControlParagraphs,wordPageStoryParagraphs,wordNoteParagraphs,wordTextBoxParagraphs}=paragraphs;
  const local = (caption: Caption) => officeLabel(app,caption);
  const protectedDocument = !!obj(obj(word.settings).documentProtection).enforcement;
  if (overtype && input.type==='insertText' && range.start.paragraphId===range.end.paragraphId
      && range.start.offset===range.end.offset && !range.start.inlinePicture && !range.end.inlinePicture
      && !wordControlParagraphs.has(range.start.paragraphId) && !storyActive) {
    const value=text(wordNodes.get(range.start.paragraphId)?.text);
    const offset=wordOvertypeEnd(value,range.start.offset,input.text);
    if (offset>range.start.offset) range={...range,end:{...range.end,offset}};
  }
  const paragraphId = range.start.paragraphId;
  const block = wordNodes.get(paragraphId);
  if (!block) return;
  const protectedControl=wordControlParagraphs.get(paragraphId);
  if(protectedControl && isFormatOnlyControl(protectedControl)) return;
  const sameOffset = range.start.paragraphId === range.end.paragraphId && range.start.offset === range.end.offset;
  const inlinePicture = sameOffset && range.start.inlinePicture;
  if (input.type.startsWith('delete') && sameOffset) {
    if (range.start.inlinePicture?.side !== range.end.inlinePicture?.side
      || range.start.inlinePicture?.id !== range.end.inlinePicture?.id) return;
    const offset = range.start.offset;
    const value = text(block.text);
    const backward = input.type.endsWith('Backward');
    const byCharacter = input.type === 'deleteContentBackward' || input.type === 'deleteContentForward';
    const atBoundary = backward ? offset === 0 : offset === value.length;
    if (atBoundary) {
      if (protectedControl) return;
      // Text box paragraphs belong to their logical story, including
      // fragments displayed in linked frames. Never join to the body
      // paragraph underneath a floating box.
      const owner = wordTextBoxParagraphs.get(paragraphId);
      const siblings = owner ? undefined : wordBodySiblings(list(word.blocks), paragraphId);
      const step = backward ? -1 : 1;
      const neighbor = owner
        ? wordNodes.get(wordBoxParagraphId(owner.drawingId, owner.index + step))
        : siblings?.[siblings.findIndex(item => item.id === paragraphId) + step];
      if (neighbor?.type !== 'paragraph' || neighbor.parentContentControlId || wordControlParagraphs.has(text(neighbor.id))) return;
      const first = backward ? neighbor : block;
      const last = backward ? block : neighbor;
      range = { start: { paragraphId: text(first.id), offset: text(first.text).length },
        end: { paragraphId: text(last.id), offset: 0 } };
    } else if (!byCharacter && target && target.start.paragraphId === paragraphId && target.end.paragraphId === paragraphId
      && target.start.offset !== target.end.offset) {
      range = target;
    } else {
      const segment = new Intl.Segmenter(undefined, { granularity: input.type.startsWith('deleteWord') ? 'word' : 'grapheme' })
        .segment(value).containing(backward ? offset - 1 : offset);
      if (!segment) return;
      range = wordParagraphSelection(paragraphId, segment.index, segment.index + segment.segment.length);
    }
  }
  // Validate the effective range, including a word deleted by a collapsed
  // caret and a join across a paragraph boundary.
  const { start, end } = range;
  if (start.paragraphId !== end.paragraphId &&
      (wordControlParagraphs.has(start.paragraphId) || wordControlParagraphs.has(end.paragraphId))) {
    throw new Error(local(['选区跨越内容控件边界，请只选择控件内或控件外的文字。','Select text within one content control or outside it.']));
  }
  const permits = wordRangePermission(word);
  if (permits && (start.paragraphId !== end.paragraphId || !permits(start.paragraphId,start.offset,end.offset))) {
    throw new Error(local(['选区超出了允许编辑的区间，请仅选择可编辑的文字。','Select only text in an editable range.']));
  }
  const insert = input.type === 'insertLineBreak' ? '\n' : input.text;
  const commands: WordDocumentEditCommand[] = [];
  const typingFormat = wordTyping?.paragraphId === start.paragraphId && wordTyping.offset === start.offset
    ? wordTyping.format : undefined;
  const beforeInlinePictureId = inlinePicture && inlinePicture.side === 'before' && start.offset === end.offset
    ? inlinePicture.id : undefined;
  const replace = (id: string, from: number, to: number, value: string): WordCommand<'word.editTextSelection'> => {
    const model = wordNodes.get(id);
    return { kind: 'word.editTextSelection', paragraphId: id, startOffset: from, endOffset: to,
      ...(!isWordTextEditable(list(model?.runs)) ? { expectedLength: text(model?.text).length } : {}),
      ...(beforeInlinePictureId ? { beforeInlinePictureId } : {}),
      ...(value && typingFormat ? { runs: [{ text: value, format: typingFormat }], styleMode: 'destination' } : { text: value }) };
  };
  const caret = start.offset + insert.length;
  let after = wordParagraphSelection(start.paragraphId, caret, caret, start.repeatedOnPage);
  if (inlinePicture && start.paragraphId === end.paragraphId && (!insert || inlinePicture.side === 'before')) {
    after.start.inlinePicture = after.end.inlinePicture = inlinePicture;
  }
  const box = wordTextBoxParagraphs.get(start.paragraphId);
  const control = wordControlParagraphs.get(start.paragraphId);
  const story = wordPageStoryParagraphs.get(start.paragraphId);
  const note = wordNoteParagraphs.get(start.paragraphId);
  if (story && start.paragraphId === end.paragraphId) {
    const split = input.type === 'insertParagraph';
    if (!split && !insert && start.offset === end.offset) return;
    const { target, index } = story;
    if (split) after = wordParagraphSelection(pageStoryParagraphId(target, index + 1), 0, 0);
    return { command: { kind: 'word.editPageStory', action: 'editRange', ...target, paragraph: index,
      startOffset: start.offset, endOffset: end.offset, text: insert, split,
      expectedLength: text(block.text).length }, after };
  }
  if (note && start.paragraphId === end.paragraphId) {
    const split = input.type === 'insertParagraph';
    if (!split && !insert && start.offset === end.offset) return;
    if (split) after = wordParagraphSelection(wordNoteParagraphId(note.noteType, note.noteId, note.paragraph + 1), 0, 0);
    return { command: { ...replace(start.paragraphId, start.offset, end.offset, insert), ...note, kind: 'word.editNoteRange', split,
      expectedLength: text(block.text).length }, after };
  }
  if (control && start.paragraphId === end.paragraphId) {
    const multiline = control.multiline === true || control.type === 'rich-text';
    if (input.type === 'insertParagraph' && !multiline) return;
    const value = input.type === 'insertParagraph' || input.type === 'insertLineBreak' ? (multiline ? '\n' : '') : insert;
    if (!value && (start.offset === end.offset || input.type === 'insertLineBreak')) return;
    const from = control.showingPlaceholder ? 0 : start.offset;
    const to = control.showingPlaceholder ? text(block.text).length : end.offset;
    if (input.type==='insertParagraph' && control.type==='rich-text' && control.level==='block' && !control.showingPlaceholder) {
      const next=newWordParagraphId();
      return {command:wordTextControlEdit(control,{startOffset:from,endOffset:to,newParagraphId:next}),
        after:wordParagraphSelection(next,0,0)};
    }
    const endOffset = from + value.length;
    return { command: wordTextControlEdit(control,{startOffset:from,endOffset:to,text:value,...optionalField('format',typingFormat)}),
      after: wordParagraphSelection(start.paragraphId, endOffset, endOffset) };
  }
  if (box) {
    const finish=wordTextBoxParagraphs.get(end.paragraphId);
    if (!finish||finish.drawingId!==box.drawingId||finish.index<box.index)return;
    const split = input.type === 'insertParagraph';
    if (!split && !insert && finish.index===box.index && start.offset === end.offset) return;
    if (split) after = wordParagraphSelection(wordBoxParagraphId(box.drawingId, box.index + 1), 0, 0);
    const { index, drawingId } = box;
    return { command: { ...replace(start.paragraphId, start.offset, end.offset, insert),
      kind: 'word.editTextBoxParagraph', drawingId, paragraphIndex: index, endParagraphIndex:finish.index, split }, after };
  }
  if (start.paragraphId !== end.paragraphId) {
    const siblings = wordBodySiblings(list(word.blocks), start.paragraphId);
    const first = siblings?.findIndex(item => item.id === start.paragraphId) ?? -1;
    const last = siblings?.findIndex(item => item.id === end.paragraphId) ?? -1;
    const selected = first >= 0 && last > first && siblings?.slice(first, last + 1);
    if (!selected || selected.some(item => item.type === 'table' ? !input.type.startsWith('delete')
      : item.type !== 'paragraph' || !wordClipboardText(item))
      || word.trackChanges === true) {
      throw new Error(local(['所选范围跨越了无法合并的文档结构。', 'The selection crosses document structures that cannot be joined.']));
    }
    commands.push(replace(start.paragraphId, start.offset, text(selected[0]?.text).length, insert));
    let tables: string[] = [];
    for (const item of selected.slice(1)) {
      const id = text(item.id);
      if (item.type === 'table') { tables.push(id); continue }
      commands.push(replace(id, 0, id === end.paragraphId ? end.offset : text(item.text).length, ''),
        { kind: 'word.joinParagraphs', paragraphId: start.paragraphId, nextParagraphId: id,
          ...(tables.length ? {deleteTableIds:tables} : {}) });
      tables = [];
    }
  } else if (input.type !== 'insertParagraph') {
    if (!insert && start.offset === end.offset) return;
    if (word.trackChanges === true) {
      const runs = list(block.runs);
      const value = text(block.text);
      const updated = value.slice(0, start.offset) + insert + value.slice(end.offset);
      commands.push({ kind: 'word.setParagraph', paragraphId: start.paragraphId, runs: replaceRunText(runs, updated) });
      // Markup retains the deleted middle before the insertion. Common
      // prefix/suffix text stays unmarked, even when selected in the UI.
      if (markup && insert && start.offset < end.offset) {
        const changed = textReplacement(value, updated);
        if (changed.start < caret && changed.start < changed.end) {
          const offset = caret + changed.end - changed.start;
          after = wordParagraphSelection(start.paragraphId, offset, offset, start.repeatedOnPage);
        }
      }
    } else {
      if (input.type==='insertText' && insert===' ' && !input.composed && !wordTyping && sameOffset &&
          start.offset>0 && start.offset<=5 && start.offset===text(block.text).length && !block.numberingId &&
          !inlinePicture && !box && !storyActive && !inTable && !block.parentContentControlId &&
          (!target || target.start.paragraphId===paragraphId && target.end.paragraphId===paragraphId &&
            target.start.offset===start.offset && target.end.offset===start.offset) &&
          !protectedDocument && isWordTextEditable(list(block.runs))) {
        const automatic=wordAutomaticList(app,paragraphId,text(block.text));
        if (automatic && list(word.blocks).some(b=>b.id===paragraphId)) {
          return {command:{kind:'document.batch',commands:[replace(paragraphId,0,start.offset,''),automatic]},
            after:wordParagraphSelection(paragraphId,0,0)};
        }
      }
      // Apply a delimiter-triggered correction and the typed delimiter in one undo step.
      const correction = sameOffset && !box && !inlinePicture && input.type==='insertText'
        && !protectedDocument && isWordTextEditable(list(block.runs))
        && wordCorrection(app,text(block.text),start.offset,insert,offset=>wordProofingLocale(block,offset,text(obj(word.defaultLanguage).language)));
      if (correction) {
        const replacement=correction.replacement+insert;
        commands.push(replace(start.paragraphId,correction.start,end.offset,replacement));
        const offset=correction.start+replacement.length;
        after=wordParagraphSelection(start.paragraphId,offset,offset,start.repeatedOnPage);
      } else commands.push(replace(start.paragraphId, start.offset, end.offset, insert));
    }
  }
  if (input.type === 'insertParagraph') {
    if (sameOffset && !start.offset && block.numberingId && !text(block.text) && !inlinePicture
      && isWordTextEditable(list(block.runs))
      && word.trackChanges!==true && !protectedDocument) {
      const level=Number(block.numberingLevel ?? 0);
      const instance=list(obj(word.numbering).instances).find(item=>item.id===block.numberingId);
      // An empty nested item moves up by one level. Only the first level exits the list.
      if (level===0 || list(instance?.levels).some(item=>item.index===level-1)) {
        return { command:{kind:'word.editList', startParagraphId:paragraphId,
          ...(level===0 ? {action:'set',listType:'none'} : {action:'level',delta:-1})}, after };
      }
    }
    const next = newWordParagraphId();
    commands.push({ kind: 'word.splitAtSelection', paragraphId: start.paragraphId, startOffset: start.offset,
      endOffset: commands.length ? start.offset : end.offset, newParagraphId: next,
      ...(start.paragraphId === end.paragraphId && end.offset === text(block.text).length ? { followNextStyle: true } : {}) });
    after = wordParagraphSelection(next, 0, 0, start.repeatedOnPage);
  }
  return { command: commands.length === 1 ? itemAt(commands, 0) : { kind: 'document.batch', commands }, after };
}
