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
import { isList, object } from './fields.js';
// Count authored DOCX runs in logical body order, independent of layout
// fragments. The dialog and NUM* fields intentionally use the same rules.
type Fields = Record<string, unknown>;
const records = (value: unknown): Fields[] => isList(value) ? value.map(object) : [];
const stringValue = (value: unknown): string => ['number', 'boolean', 'string'].includes(typeof value) ? String(value) : '';

// Count Western tokens between spaces or CJK characters. Punctuation inside
// a token (18:15 and NB-001) does not split it. The status bar is updated on
// every selection change, so it does not need full grapheme segmentation.
export function countWordText(text: string): number {
  let count = 0, western = false;
  for (const char of text) {
    if (/\p{White_Space}/u.test(char)) western = false;
    else if (char === '\ufffc' || asianCharacter.test(char)) {
      count++;
      western = false;
    } else if (!western && !/\p{Mark}/u.test(char)) {
      count++;
      western = true;
    }
  }
  return count;
}

// The markup view keeps deletions in the AST for review and undo. Counts
// describe the resulting text, with positions still relative to the source.
// Exclude nonprinting controls and the statistics themselves. Including the
// cached numeric answers makes a second refresh change the result.
export function hiddenFromWordCount(run: Fields): boolean {
  return run.hidden === true || /^(?:NUMCHARS|NUMWORDS|ASK|PRINT|PRIVATE|ADVANCE|XE|TC|TA|RD)(?:\s|$)/iu.test(stringValue(run.field));
}

export function omittedFromWordCount(run: Fields): boolean {
  const type = object(run.revision).type;
  return hiddenFromWordCount(run) || type === 'delete' || type === 'move-from';
}

export type CountPart = { paragraph?:Fields; start:number; end:number };
const asianCharacter = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}\u3001-\u3003\u3008-\u301f\uff01-\uff0f\uff1a-\uff20\uff3b-\uff40\uff5b-\uff65]/u;

// Count model paragraphs once, independently of repeated table headings, page
// fragments, generated list markers and decorations on the editing surface.
export function wordStatistics(word: Fields, selected: string, ranges: CountPart[] | undefined, extras: boolean, updated?: ReadonlyMap<string,string>) {
  let asian=0, western=0, spaces=0, chars=0, paragraphs=0;
  const notes = new Set<string>();
  const boxes:Fields[]=[];
  function text(value:string, math=false) {
    let inWord=false;
    // Combining marks count separately but stay in the same word.
    for (const segment of value) {
      if (/^\p{White_Space}+$/u.test(segment)) {
        if (segment === '\t' || /\p{Zs}/u.test(segment)) spaces++;
        inWord=false;
        continue;
      }
      chars++;
      if (/\p{Mark}/u.test(segment)) continue;
      if (asianCharacter.test(segment)) {
        asian++;
        inWord=false;
      } else if (math && /^\p{Sm}$/u.test(segment)) inWord=false;
      else {
        if(!inWord)western++;
        inWord=true;
      }
    }
  }
  function equation(node:Fields) {
    // A fraction has two bounded argument slots and a separator. Neither
    // the separator nor arithmetic operators are independent Latin words.
    if(node.name==='f') {asian+=4; chars+=5}
    if(node.name==='num'||node.name==='den'||node.name==='e') {
      const collect=(n:Fields):string=>n.kind==='text'?stringValue(n.value ?? n.text):records(n.children).map(collect).join('');
      if(!records(node.children).some(child=>child.name==='f')) {
        text(collect(node),true);
        return;
      }
    }
    if(node.kind==='text')text(stringValue(node.value ?? node.text),true);
    for(const child of records(node.children))equation(child);
  }
  function paragraph(p:Fields, start=0, end=stringValue(p.text).length) {
    if (end===stringValue(p.text).length && !records(p.reviewMarkers).some(mark=>mark.type==='paragraph-delete')) paragraphs++;
    const runs=records(p.runs);
    if (!runs.some(r=>updated?.has(stringValue(r.fieldId))||r.math||r.noteReference||r.storyReferenceMark||r.image||omittedFromWordCount(r))) {
      text(stringValue(p.text).slice(start,end));
      return;
    }
    let pos=0, value='';
    for(const run of runs) {
      const raw=stringValue(run.text);
      const from=pos;
      pos+=raw.length;
      if (pos<start||from>end||omittedFromWordCount(run))continue;
      const replacement=updated?.get(stringValue(run.fieldId));
      if (replacement !== undefined) {
        if (!run.fieldContinuation) value+=replacement;
        continue;
      }
      if(run.noteReference||run.storyReferenceMark) {
        if(!raw)chars++;
        if(run.noteReference) {
          const ref=object(run.noteReference);
          notes.add(ref.noteType+':'+ref.noteId);
        }
      }
      if (extras && run.image) boxes.push(...records(object(object(run.image).box).paragraphs));
      if (run.math && from>=start && pos<=end) {
        text(value);
        value='';
        const math=object(run.math);
        if (math.ast && records(object(math.ast).children).some(child=>child.name==='f')) equation(object(math.ast));
        else text(raw,true);
      } else value+=raw.slice(Math.max(0,start-from),end-from);
    }
    text(value);
  }
  function visit(blocks:Fields[]) {
    for (const block of blocks) {
      if(block.type==='paragraph')paragraph(block);
      else if(block.type==='table') {
        for(const row of records(block.rows)) for(const cell of records(row.cells))
          if(cell.verticalMerge!=='continue')visit(records(cell.blocks));
      } else if(block.type==='alt-chunk')visit(records(block.blocks));
    }
  }
  if(selected && ranges?.length && ranges.every(r=>r.paragraph)) {
    for(const r of ranges)if(r.paragraph)paragraph(r.paragraph,r.start,r.end);
  } else if(selected) {
    for(const line of selected.split(/\r\n?|\n/)) {paragraphs++;text(line)}
  } else visit(records(word.blocks));
  if(extras) {
    for(const p of boxes)paragraph(p);
    for (const kind of ['footnote','endnote']) for(const note of records(word[kind+'s']))
      if(notes.has(kind+':'+note.id))visit(records(note.blocks));
  }
  return {words:asian+western,characters:chars,'characters-with-spaces':chars+spaces,paragraphs,western,asian};
}
