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
import { graphemePageEnd } from './textPositions.js';

type Run = {
  text: string;
  href?: string;
  image?: { drawingId?: string; alt?: string; altText?: string; description?: string; title?: string; decorative?: boolean };
  noteReference?: { noteType: string; noteId: string };
};
type Block = {
  type: string;
  id?: string;
  text?: string;
  runs?: readonly Run[];
  paragraphFormat?: { numberingId?: string; numberingLevel?: number };
  outlineLevel?: number;
  caption?: string;
  description?: string;
  rows?: readonly {
    id: string;
    repeatHeader?: boolean;
    cells: readonly {
      id: string; gridColumnIndex: number; colSpan?: number; verticalMerge?: string; blocks: readonly Block[];
    }[];
  }[];
};
type Note = { id: string; blocks: readonly Block[] };
type Word = {
  blocks: readonly Block[];
  outline?: readonly { paragraphId: string; level: number }[];
  footnotes?: readonly Note[];
  endnotes?: readonly Note[];
  comments?: readonly { id: string; startParagraphId?: string; startOffset?: number; endParagraphId?: string; endOffset?: number }[];
};
type Item = Record<string, unknown>;

// Traverse original story order. Physical header copies and ID ordering do not
// participate. Each note is visited once at its first referring paragraph.
export function *docxReadingOrder(word: Word, signal?: Pick<AbortSignal,'throwIfAborted'>): Generator<Item, void, void> {
  const levels = new Map(word.outline?.map(h => [h.paragraphId, h.level]));
  const notes = new Map<string,Note>();
  for (const note of word.footnotes ?? []) notes.set('footnote:' + note.id, note);
  for (const note of word.endnotes ?? []) notes.set('endnote:' + note.id, note);
  const anchors = new Map<string, Item[]>();
  for (const {id, startParagraphId, startOffset, endParagraphId, endOffset} of word.comments ?? []) {
    if (!startParagraphId) continue;
    const items = anchors.get(startParagraphId) ?? [];
    items.push({id, startOffset, endParagraphId, endOffset});
    anchors.set(startParagraphId, items);
  }
  function *walk(blocks: readonly Block[], location: Item, depth: number): Generator<Item, void, void> {
    for (const block of blocks) {
      signal?.throwIfAborted();
      const {id} = block;
      if (block.type === 'table' && block.rows) {
        yield {role:'table', ...location, id, caption:block.caption, description:block.description, rowCount:block.rows.length};
        const headers: { id:string; start:number; end:number }[] = [];
        for (const [rowIndex,row] of block.rows.entries()) {
          const header = row.repeatHeader === true;
          for (const cell of row.cells) {
            if (cell.verticalMerge === 'continue') continue;
            const start = cell.gridColumnIndex, end = start + (cell.colSpan ?? 1);
            const headerIds = headers.filter(h => h.start < end && h.end > start).map(h => h.id);
            if (header) headers.push({id:cell.id,start,end});
            const cellLocation = {...location,tableId:id,rowId:row.id,cellId:cell.id};
            yield {role:header ? 'columnheader' : 'cell', ...cellLocation, id:cell.id,
              row:rowIndex+1, column:start+1, colSpan:end-start, headerIds};
            yield* walk(cell.blocks,cellLocation,depth);
          }
        }
        continue;
      }
      if (block.type !== 'paragraph' || !id) continue;
      const heading = levels.get(id) ?? block.outlineLevel;
      const numbering = block.paragraphFormat?.numberingId;
      const role = heading !== undefined && heading < 9 ? 'heading' :
        numbering != null && String(numbering) !== '0' ? 'listitem' : 'paragraph';
      const text = block.text ?? '';
      let start = 0;
      do {
        const end = graphemePageEnd(text,start,start+1600);
        yield {...location, role, id, startOffset:start, endOffset:end, text:text.slice(start,end),
          ...(role === 'heading' && heading !== undefined ? {level:heading+1} : {}),
          ...(role === 'listitem' ? {numberingId:numbering,level:(block.paragraphFormat?.numberingLevel ?? 0)+1} : {}),
          ...(start === 0 && anchors.has(id) ? {comments:anchors.get(id)} : {})};
        start=end;
      } while (start < text.length);
      let offset=0;
      for (const run of block.runs ?? []) {
        const at = {...location,paragraphId:id,startOffset:offset,endOffset:offset+run.text.length};
        if (run.href) yield {role:'link',...at,href:run.href};
        const image = run.image;
        if (image && !image.decorative) yield {role:'image',...at,drawingId:image.drawingId,
          alt:image.altText ?? image.alt ?? image.description ?? image.title ?? ''};
        if (run.noteReference) {
          const {noteType,noteId}=run.noteReference;
          const key=noteType+':'+noteId;
          const note=notes.get(key);
          yield {role:'noteref', ...at, noteType, noteId, story:'word:story:'+key};
          if (note && depth===0) {
            notes.delete(key);
            yield* walk(note.blocks,{storyId:'word:story:'+key,backlink:at},depth+1);
          }
        }
        offset+=run.text.length;
      }
    }
  }
  yield* walk(word.blocks,{storyId:'word:story:body'},0);
}
