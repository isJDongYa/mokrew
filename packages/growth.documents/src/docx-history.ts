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
import { omitUndefined, finite, isList, isObject } from '@mokrew/contracts/field-values';
type Fields = Record<string,unknown>;
type Point = { paragraphId:string; offset:number; fragmentEnd?:boolean; repeatedOnPage?:number };
type Range = {start:Point; end:Point; backward?:boolean};
export type DocxSelection = {before?:Range; after?:Range};

function point(value:unknown):Point|undefined {
  if (!isObject(value)) return;
  const {paragraphId,offset,fragmentEnd,repeatedOnPage}=value;
  if (typeof paragraphId!=='string' || !paragraphId || paragraphId.length>1024 ||
      typeof offset!=='number' || !Number.isSafeInteger(offset) || offset<0) return;
  return {paragraphId,offset,...(fragmentEnd===true?{fragmentEnd}:{}),
    ...(typeof repeatedOnPage==='number' && Number.isSafeInteger(repeatedOnPage) && repeatedOnPage>0?{repeatedOnPage}:{})};
}

function range(value:unknown):Range|undefined {
  if (!isObject(value)) return;
  const {start,end,backward}=value;
  const a=point(start),b=point(end);
  return a && b ? {start:a,end:b,...(backward===true?{backward}:{})} : undefined;
}

type TextChange={paragraphId:string;start:number;end:number} & (
  {kind:'text';inserted:number}|{kind:'split';nextParagraphId:string}
);

function textChange(item:unknown):item is TextChange {
  return isObject(item)&&typeof item.paragraphId==='string'&&finite(item.start)&&finite(item.end)
    && (item.kind==='text'&&finite(item.inserted)||item.kind==='split'&&typeof item.nextParagraphId==='string');
}

// Keep the cursor trail separate from replayable commands. An agent operation
// can be undone from the paper even when no DOM selection existed at commit.
export function docxSelection(command:Fields, beforeInput:unknown, afterInput:unknown, changes:unknown):DocxSelection {
  let before=range(beforeInput),after=range(afterInput);
  // Only infer a range from a complete series of text steps. A partial map
  // from a mixed batch cannot tell us which paragraphs still exist.
  const commands=command.kind==='document.batch' ? command.commands : [command];
  const steps=isList(changes)&&changes.every(textChange)?changes:[];
  const first=steps[0],last=steps.at(-1);
  if (first && last && isList(commands) && commands.length===steps.length &&
      commands.every((item,i)=>isObject(item) && (item.kind==='word.editTextSelection' && steps[i]?.kind==='text' ||
        item.kind==='word.splitAtSelection' && steps[i]?.kind==='split'))) {
    before??=range({start:{paragraphId:first.paragraphId,offset:first.start},
      end:{paragraphId:first.paragraphId,offset:first.end},
      backward:command.kind==='word.splitAtSelection' && Number(command.startOffset)>Number(command.endOffset)});
    const caret=last.kind==='split' ? {paragraphId:last.nextParagraphId,offset:0}
      : {paragraphId:last.paragraphId,offset:last.start+last.inserted};
    after??=range({start:caret,end:caret});
    return omitUndefined({before,after});
  }
  const {paragraphId,startOffset,endOffset,text,runs}=command;
  if (command.kind==='word.editTextSelection'||command.kind==='word.setRunFormat') {
    before??=range({start:{paragraphId,offset:startOffset},end:{paragraphId,offset:endOffset}});
    if (!after && command.kind==='word.setRunFormat') after=before;
    if (!after && typeof startOffset==='number') {
      const inserted=typeof text==='string'?text:isList(runs)?runs.map(run=>isObject(run)&&typeof run.text==='string'?run.text:'').join(''):'';
      const pos={paragraphId,offset:startOffset+inserted.length};
      after=range({start:pos,end:pos});
    }
  }
  return omitUndefined({before,after});
}

export function docxRevisionConflict(expectedRevision:unknown, revision:number) {
  return Object.assign(new Error('请先读取当前文档版本，重新定位后再提交。'),
    {code:'docx-revision-conflict',expectedRevision,revision,action:'refresh'});
}
