type Fields = Record<string,unknown>;
type Point = { paragraphId:string; offset:number; fragmentEnd?:boolean; repeatedOnPage?:number };
type Range = {start:Point; end:Point; backward?:boolean};
export type DocxSelection = {before?:Range; after?:Range};

function point(value:unknown):Point|undefined {
  if (!value || typeof value!=='object') return;
  const {paragraphId,offset,fragmentEnd,repeatedOnPage}=value as Fields;
  if (typeof paragraphId!=='string' || !paragraphId || paragraphId.length>1024 ||
      typeof offset!=='number' || !Number.isSafeInteger(offset) || offset<0) return;
  return {paragraphId,offset,...(fragmentEnd===true?{fragmentEnd}:{}),
    ...(typeof repeatedOnPage==='number' && Number.isSafeInteger(repeatedOnPage) && repeatedOnPage>0?{repeatedOnPage}:{})};
}

function range(value:unknown):Range|undefined {
  if (!value || typeof value!=='object') return;
  const {start,end,backward}=value as Fields;
  const a=point(start),b=point(end);
  return a && b ? {start:a,end:b,...(backward===true?{backward}:{})} : undefined;
}

// Keep the cursor trail separate from replayable commands. An agent operation
// can be undone from the paper even when no DOM selection existed at commit.
export function docxSelection(command:Fields, beforeInput:unknown, afterInput:unknown, changes:unknown):DocxSelection {
  let before=range(beforeInput),after=range(afterInput);
  // Only infer a range from a complete series of text steps. A partial map
  // from a mixed batch cannot tell us which paragraphs still exist.
  const commands=command.kind==='document.batch' ? command.commands : [command];
  if (Array.isArray(commands) && Array.isArray(changes) && commands.length && commands.length===changes.length &&
      commands.every((item,i)=>item.kind==='word.editTextSelection' && changes[i]?.kind==='text' ||
        item.kind==='word.splitAtSelection' && changes[i]?.kind==='split')) {
    const first=changes[0],last=changes.at(-1);
    before??=range({start:{paragraphId:first.paragraphId,offset:first.start},
      end:{paragraphId:first.paragraphId,offset:first.end},
      backward:command.kind==='word.splitAtSelection' && Number(command.startOffset)>Number(command.endOffset)});
    const caret=last.kind==='split' ? {paragraphId:last.nextParagraphId,offset:0}
      : {paragraphId:last.paragraphId,offset:last.start+last.inserted};
    after??=range({start:caret,end:caret});
    return {before,after};
  }
  const {paragraphId,startOffset,endOffset,text,runs}=command;
  if (command.kind==='word.editTextSelection'||command.kind==='word.setRunFormat') {
    before??=range({start:{paragraphId,offset:startOffset},end:{paragraphId,offset:endOffset}});
    if (!after && command.kind==='word.setRunFormat') after=before;
    if (!after && typeof startOffset==='number') {
      const inserted=typeof text==='string'?text:Array.isArray(runs)?runs.map(run=>run?.text??'').join(''):'';
      const pos={paragraphId,offset:startOffset+inserted.length};
      after=range({start:pos,end:pos});
    }
  }
  return {before,after};
}

export function docxRevisionConflict(expectedRevision:unknown, revision:number) {
  return Object.assign(new Error('请先读取当前文档版本，重新定位后再提交。'),
    {code:'docx-revision-conflict',expectedRevision,revision,action:'refresh'});
}
