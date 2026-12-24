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
import { isObject, object as obj, records as list, stringValue as text, type Fields } from '@mokrew/contracts/field-values';

import { officeLabel, type Caption } from '@mokrew/workbench/ui/values';
import type { WordEditingContext } from './word-editing.js';
import { wordTextControlEdit } from './word-control-design.js';

// The same selection can refer to the body, a drawing, a story, a note, or a
// rich text control. Resolve it against this rendering's AST paragraph index.
export function wordCommandTarget(context: WordEditingContext, data: Fields) {
  const { app } = context;
  const { wordTextBoxParagraphs, wordPageStoryParagraphs, wordNoteParagraphs, wordControlParagraphs } = context.paragraphs;
  const local = (caption: Caption) => officeLabel(app, caption);
  let mutation = obj(data.command);
  if (['word.editTextSelection','word.setRunFormat','word.setPhoneticGuide','document.batch'].includes(text(mutation.kind))) {
    const resolveStory = (item: Fields): Fields => {
      if (item.kind !== 'word.setRunFormat' && item.kind !== 'word.editTextSelection' && item.kind!=='word.setPhoneticGuide') return item;
      const owner = text(item.paragraphId);
      const box = wordTextBoxParagraphs.get(owner), story = wordPageStoryParagraphs.get(owner);
      if (box) return { ...item, kind:'word.editTextBoxParagraph', paragraphIndex:box.index, drawingId:box.drawingId };
      if(item.kind==='word.setPhoneticGuide')return item;
      if (story) return { ...item, ...story.target, kind:'word.editPageStory', action:'editRange', paragraph:story.index };
      if (wordNoteParagraphs.has(owner)) return { ...item, kind:'word.editNoteRange' };
      const control = wordControlParagraphs.get(owner);
      if (control?.type !== 'rich-text' || item.kind !== 'word.setRunFormat') return item;
      const { startOffset, endOffset, format } = item;
      if(typeof startOffset!=='number' || typeof endOffset!=='number' || !isObject(format)) return item;
      return wordTextControlEdit(control,{startOffset,endOffset,format,formatOnly:true});
    };
    if (mutation.kind !== 'document.batch') mutation = resolveStory(mutation);
    else if (list(mutation.commands).every(item=>item.kind==='word.setRunFormat')) {
      mutation = { ...mutation, commands:list(mutation.commands).map(resolveStory) };
    }
    data = { ...data, command:mutation };
  }
  if (context.model.trackChanges && !data.direction && mutation.kind) {
    const author = localStorage.getItem(app.storage(':word-revision-author'));
    if (author) {
      const withAuthor = (item: Fields): Fields => item.kind === 'document.batch'
        ? { ...item, commands: list(item.commands).map(withAuthor) }
        : { revisionAuthor: author, ...item };
      mutation = withAuthor(mutation);
      data = { ...data, command: mutation };
    }
  }
  const final = context.finalizedProperty();
  if (final && !data.direction && !(mutation.kind==='word.setCustomProperty' &&
      mutation.name===final && mutation.remove===true)) {
    throw new Error(local(['此文档已定稿，请先选择继续编辑。','This document is marked as final. Choose Edit anyway first.']));
  }
  if (context.previewing && !data.direction) {
    throw new Error(local(['退出合并预览后编辑原文档', 'Exit mail merge preview to edit the source document']));
  }
  if (context.review.mode !== 'markup' && !data.direction
      && !['word.resolveRevision', 'word.setTrackChanges'].includes(text(mutation.kind))) {
    throw new Error(local(['切换到标记视图后继续编辑正文', 'Switch to All markup to edit the document text']));
  }

  return data;
}
