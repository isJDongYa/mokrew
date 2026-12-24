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
import type { WordDocumentEditCommand, WordCommand } from '../engine/docxRuntime/wordTypes.js';
import { wordTextControlEdit } from './word-control-design.js';
import { optionalField, itemAt, isList, records as list, numeric as number, stringValue as text, type Fields } from '@mokrew/contracts/field-values';
import type { OfficeClipboardData, OfficePasteMode } from '@mokrew/document/ui/office-clipboard';
import type { SelectedWordRange, WordClipboardStyle } from '@mokrew/docx-shared/clipboard-paste';
import type { WordPageStory } from './word-page-story.js';
import { wordPasteCommands } from './word-clipboard.js';

export type WordPasteTarget = SelectedWordRange & {
  joins?: WordCommand<'word.editTextSelection' | 'word.joinParagraphs'>[];
  expectedLength?: number;
  hasSuffix?: boolean;
  numberedTarget?: boolean;
};

interface WordPasteContext {
  box?: { drawingId: string; index: number };
  story?: { target: WordPageStory; index: number };
  note?: { noteType: 'footnote' | 'endnote'; noteId: string; paragraph: number };
  control?: Fields;
  bookmarks: Fields[];
}

// Replacing a paste must use the same source, destination and bookmark names
// as the first edit, even after the document is reprojected.
export function createWordPastePlan(source: OfficeClipboardData, selected: WordPasteTarget, styles: WordClipboardStyle[],
  { box, story, note, control, bookmarks }: WordPasteContext) {
  const { paragraphId, startOffset, endOffset } = selected;
  const local = box || story || note || control;
  const names = local && !note ? undefined : bookmarks.map(mark => text(mark.name));
  return async (mode: OfficePasteMode) => {
    let edits = await wordPasteCommands(source, mode, { paragraphId, startOffset, endOffset }, styles, selected.hasSuffix, names,
      !local && selected.numberedTarget);
    // A note has a different relationship owner. The note editor applies
    // these objects on its own paragraph, in the same transaction as text.
    const attached:NonNullable<WordCommand<'word.editNoteRange'>['attached']>=[];
    if (note && source.html?.includes('data-mokrew-clip=') && !edits.some(edit => edit.kind === 'word.splitAtSelection')) {
      for (const edit of edits) {
        if (edit.kind==='word.insertBookmark') attached.push(edit);
        else if (edit.kind==='word.insertImage' && edit.paragraphId!==undefined && edit.offset!==undefined)
          attached.push({...edit,paragraphId:edit.paragraphId,offset:edit.offset});
      }
    }
    if (local) edits = edits.filter(edit => edit.kind === 'word.createStyle' || edit.kind === 'word.editTextSelection');
    if (!edits.length) return;
    const mutation = edits.find(edit => edit.kind === 'word.editTextSelection');
    const inserted = mutation && (isList(mutation.runs)
      ? list(mutation.runs).map(run => text(run.text)).join('') : text(mutation.text));
    const breaks = edits.filter(edit => edit.kind === 'word.splitAtSelection');
    const tailId = text(breaks.at(-1)?.newParagraphId) || paragraphId;
    const end = startOffset + (inserted?.length ?? 0) - breaks.reduce((n, edit) => n + number(edit.endOffset), 0);
    if (local && mutation) {
      const {runs,...base}=mutation;
      const change = {...base,...optionalField('runs',runs?.slice()),...optionalField('expectedLength',story||note?selected.expectedLength:undefined)};
      let replacement:WordDocumentEditCommand=mutation;
      if (box) replacement = { ...change,kind:'word.editTextBoxParagraph',drawingId:box.drawingId,paragraphIndex:box.index };
      else if (story) replacement = {...change,...story.target,kind:'word.editPageStory',action:'editRange',paragraph:story.index};
      else if (note) replacement = {...change,...note,kind:'word.editNoteRange',...(attached.length?{attached}:{})};
      else if (control?.type==='rich-text') {
        replacement = wordTextControlEdit(control,{startOffset,endOffset,...optionalField('text',inserted),
          ...optionalField('runs',change.runs),...optionalField('styleMode',mutation.styleMode)});
      }
      edits = edits.map(edit=>edit===mutation?replacement:edit);
    }
    const commands = [...(selected.joins ?? []), ...edits];
    const native: WordDocumentEditCommand = commands.length === 1 ? itemAt(commands, 0) : { kind: 'document.batch', commands };
    return {
      native, caret: mutation && { paragraphId: tailId, offset: end },
      options: Boolean(source.html && inserted && !source.images?.length)
    };
  };
}
