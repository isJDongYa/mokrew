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
import type { WordTools } from './word-tools.js';
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import { button, element, field, input, textButton } from '@mokrew/workbench/ui/elements';
import type { Caption } from '@mokrew/workbench/ui/values';
import type { OfficeOption } from '@mokrew/document/ui/office-ribbon';
import { wordFolderCaption } from './word-open-document.js';

export type WordOutputSource={
  path:string;name:string;version:string;revision?:number;pages:number;
  headings:Array<{id:string;level:number;text:string;page:number}>;
};
export type WordOutputRange={source:WordOutputSource;start:number;end:number;first?:string;stopBefore?:string};
export type WordOutputActions={
  source:(path?:string)=>Promise<WordOutputSource>;
  files:(accept:(paths:string[])=>void)=>void;
  folder:(accept:(path:string)=>void)=>void;
  write:(inputs:WordOutputRange[],folder:string|undefined,name:string,deadline:number)=>Promise<{path:string}>;
  open:(path:string,directory:boolean)=>Promise<void>;
};

type Label=(caption:Caption)=>string;
type Row={
  path?:string;source?:WordOutputSource;error?:string;
  checked:HTMLInputElement;from:HTMLInputElement;to:HTMLInputElement;issue:HTMLElement;
};
type Output={inputs:WordOutputRange[];name:string;path?:string};
type Draft={method:string;count:number;level:number;pages:string};
const basename=(name:string)=>name.replace(/\.docx$/iu,'');
const positive=(n:number)=>Number.isSafeInteger(n)&&n>0;
const timeoutValid=(n:number)=>positive(n)&&n*60000<=2147483647;
const message=(reason:unknown)=>reason instanceof Error?reason.message:String(reason);
const forbidden=/[\\/:*?"<>|\u0000-\u001f]/u;

// Page ranges are inclusive. Heading cuts use paragraph IDs so two headings
// on one physical page remain distinguishable and no preface is discarded.
function splitRanges(source:WordOutputSource,start:number,end:number,draft:Draft,label:Label):Output[]{
  const stem=basename(source.name);
  const part=(a:number,b:number):Output=>({inputs:[{source,start:a,end:b}],name:stem+'-'+a+(a===b?'':'-'+b)+'.docx'});
  const {method,count,level,pages}=draft;
  if(method==='heading'){
    const headings=source.headings.filter(h=>h.level<=level);
    if(!headings.length)throw new Error(label(['所选级别没有标题。','No headings at these levels.']));
    return headings.map((h,i)=>{
      const next=headings[i+1];
      const suffix=Array.from(h.text.trim().replace(new RegExp(forbidden,'gu'),'-')).slice(0,36).join('').replace(/[. ]+$/u,'');
      return {inputs:[{source,start:1,end:source.pages,...(i?{first:h.id}:{}),...(next?{stopBefore:next.id}:{})}],
        name:stem+'-'+(suffix||String(i+1))+'.docx'};
    });
  }
  if(method==='ranges'){
    const ranges:Array<[number,number]>=[];
    for(const text of pages.split(/[,，、;；]/u)){
      const match=/^\s*(\d+)(?:\s*[-–—至]\s*(\d+))?\s*$/u.exec(text);
      if(!match)throw new Error(label(['请填写页码或页段，用逗号分隔。','Enter pages or ranges separated by commas.']));
      const a=Number(match[1]),b=Number(match[2]??match[1]);
      if(a>b||a<start||b>end)throw new Error(label(['页段不在有效范围内','Invalid page range'])+' · '+text);
      ranges.push([a,b]);
    }
    const sorted=[...ranges].sort((a,b)=>a[0]-b[0]);
    for(let i=1;i<sorted.length;i++)if(itemAt(sorted, i)[0]<=itemAt(sorted, i-1)[1])
      throw new Error(label(['页段重叠','Overlapping ranges'])+' · '+itemAt(sorted, i)[0]);
    return ranges.map(([a,b])=>part(a,b));
  }
  if(!positive(count))throw new Error(label(['份数和每份页数须为正整数。','Enter a positive integer.']));
  const length=end-start+1;
  if(method==='parts'&&count>length)throw new Error(label(['份数超过选中页数。','More files than selected pages.']));
  const result:Output[]=[];
  for(let i=start;i<=end;){
    const size=method==='fixed'?count:Math.floor(length/count)+Number(result.length<length%count);
    const last=Math.min(i+size-1,end);
    result.push(part(i,last));
    i=last+1;
  }
  return result;
}

export function wordDocumentOutput(tools:WordTools,anchor:HTMLElement,mode:'split'|'merge',actions:WordOutputActions):void {
  if(document.querySelector('.word-document-output[open]'))return;
  const merge=mode==='merge';
  const label:Label=title=>tools.label(title);
  const key=tools.app.storage(':word-output:'+mode);
  const dialog=element('dialog','word-settings word-document-output');
  const title=label(merge?['文档合并','Merge documents']:['文档拆分','Split document']);
  dialog.setAttribute('aria-label',title);
  dialog.dataset.mode=mode;
  const main=element('fieldset','word-output-main');
  const choose=(title:Caption,items:readonly OfficeOption[])=>{
    const control=element('select','office-select');
    control.setAttribute('aria-label',label(title));
    for(const [value,name] of items)control.add(new Option(label(name),value));
    return control;
  };
  const toggle=(title:Caption,on:boolean)=>{
    const control=input(label(title),'','checkbox');
    control.checked=on;
    return control;
  };
  const number=(title:Caption,value:number)=>{
    const control=input(label(title),String(value),'number');
    control.min='1';control.step='1';control.required=true;
    return control;
  };
  const caption=(control:HTMLInputElement|HTMLSelectElement)=>field(control.ariaLabel ?? '',control);
  const rows:Row[]=[];
  let reading=false,task:AbortController|undefined,customFolder='',manual=false;
  let pending:Output[]|undefined;
  const bar=element('div','word-output-tools');
  const add=textButton(label(['添加文件','Add files']),()=>actions.files(paths=>void load(paths)),'file-plus');
  const current=button(label(['添加当前稿','Add current document']),()=>void load([undefined]));
  const clear=button(label(['清除选中','Remove selected']),()=>{
    for(let i=rows.length-1;i>=0;i--)if(itemAt(rows, i).checked.checked)rows.splice(i,1);
    draw();
  });
  const all=toggle(['全选','Select all'],false);
  all.onchange=()=>{for(const row of rows)row.checked.checked=all.checked;refresh()};
  const count=element('output','word-output-count');
  bar.append(add,current,clear,count);
  const list=element('div','word-output-list');
  const heading=element('div','word-output-heading');
  heading.append(caption(all),element('span','',label(['文档','Document'])),element('span','',label(['页数','Pages'])),
    element('span','',label(['起始页','From'])),element('span','',label(['结束页','To'])));
  const files=element('div','word-output-files');
  list.append(heading,files);
  const modeFields=element('div','word-output-options');
  const method=choose(['拆分方式','Split by'],[
    ['fixed',['固定页数','Fixed page count']],['heading',['文档标题','Headings']],
    ['ranges',['页面范围','Page ranges']],['parts',['文档个数均分','Evenly into files']],
  ]);
  const fixed=number(['每份页数','Pages per file'],1);
  const parts=number(['文档个数','Number of files'],2);
  const ranges=input(label(['页面范围','Page ranges']));
  ranges.placeholder='1-2, 5, 3-4';
  const level=choose(['标题级别','Heading level'],Array.from({length:9},(_,i):OfficeOption=>
    [String(i+1),['标题 '+(i+1),'Heading '+(i+1)]]));
  const hint=element('div','word-output-hint');
  const name=input(label(['输出名称','Output name']));
  name.oninput=()=>{manual=true};
  name.onblur=()=>{name.value=basename(name.value.trim());refresh()};
  if(merge){
    modeFields.append(caption(name),element('span','word-output-extension','.docx'));
  }else modeFields.append(...[method,fixed,level,ranges,parts].map(caption));
  const pathBar=element('div','word-output-options');
  const location=choose(['输出目录','Destination'],[
    ['source',merge?['首稿文件夹','First document folder']:['源文件夹','Source folder']],['custom',['自定义目录','Custom folder']],
  ]);
  const path=element('span','word-output-path');
  const pick=()=>actions.folder(folder=>{
    if(!dialog.open||!folder)return;
    customFolder=folder;location.value='custom';refresh();
  });
  const browse=textButton(label(['选择目录','Choose folder']),pick,'folder-open');
  location.onchange=()=>{
    if(location.value==='custom'&&!customFolder){location.value='source';pick()}
  };
  pathBar.append(caption(location),browse,path);
  const settings=element('div','word-output-options');
  const timeout=number(['超时（分钟）','Timeout (minutes)'],30);
  const showFile=toggle(['完成后打开文件','Open file when finished'],merge);
  const showFolder=toggle(['完成后打开目录','Open folder when finished'],false);
  const minutes=Number(localStorage.getItem(key+':minutes'));
  if(timeoutValid(minutes))timeout.value=String(minutes);
  if(merge)showFile.checked=localStorage.getItem(key+':file')!=='false';
  showFolder.checked=localStorage.getItem(key+':folder')==='true';
  settings.append(caption(timeout));
  if(merge)settings.append(caption(showFile));
  settings.append(caption(showFolder));
  main.append(bar,list,modeFields,hint,pathBar,settings);
  const feedback=element('div','word-settings-error');
  feedback.setAttribute('role','alert');
  const status=element('output','word-output-status'),progress=element('progress');
  progress.hidden=true;progress.setAttribute('aria-label',title);
  const history=element('div','word-output-history');
  history.setAttribute('role','log');
  const footer=element('div','word-settings-footer');
  const close=button(label(['关闭','Close']),()=>dialog.close());
  const stop=button(label(['取消任务','Cancel job']),()=>task?.abort());
  const retry=button(label(['重试未完成项','Retry unfinished']),()=>{if(pending)void run(pending)},undefined,'primary-button');
  const start=button(label(merge?['开始合并','Merge']:['开始拆分','Split']),()=>void run(plan()),undefined,'primary-button');
  footer.append(status,close,stop,retry,start);
  dialog.append(element('h2','',title),main,feedback,progress,history,footer);

async function load(paths:(string|undefined)[],retryRow?:Row){
    if(!dialog.open||task||reading||!paths.length)return;
    reading=true;
    refresh();
    const skipped:string[]=[];
    for(const requested of paths){
      if(!dialog.open)return;
      const row:Row=retryRow??{...optionalField('path', requested),checked:toggle(['选择文档','Select document'],true),
        from:number(['起始页','From page'],1),to:number(['结束页','To page'],1),issue:element('div','word-output-issue')};
      delete row.error;
      if(!retryRow)rows.push(row);
      draw();
      try{
        const source=await actions.source(requested);
        if(!dialog.open)return;
        if(!positive(source.pages))throw new Error(label(['没有可输出的页面。','No pages to export.']));
        if(rows.some(item=>item!==row&&item.source?.path===source.path)){
          skipped.push(source.name);
          rows.splice(rows.indexOf(row),1);
          continue;
        }
        row.source=source;
        row.to.max=row.from.max=row.to.value=String(source.pages);
      }catch(error){row.error=message(error)}
    }
    reading=false;
    draw();
    if(skipped.length)feedback.textContent=label(['已在列表中','Already in the list'])+' · '+skipped.join(' · ');
  }

  function draw(){
    files.replaceChildren();
    if(!rows.length)files.append(element('div','word-output-empty',label(merge?
      ['添加至少两份文稿，按列表顺序合并。','Add at least two documents to merge in list order.']:
      ['添加本机 DOCX 文档。','Add a local DOCX file.'])));
    rows.forEach((row,index)=>{
      const box=element('div','word-output-row');
      const path=row.source?.path??row.path;
      const filename=row.source?.name??path?.split(/[\\/]/u).pop()??label(['当前稿','Current document']);
      const name=element('div','word-output-filename');
      name.append(element('strong','',filename));
      if(path){name.title=path;name.append(element('small','',wordFolderCaption(path)))}
      row.checked.setAttribute('aria-label',label(['选择','Select'])+' '+(index+1)+' · '+(path??filename));
      const reorder=element('div','word-output-reorder');
      const move=(delta:number)=>{
        rows.splice(index,1);rows.splice(index+delta,0,row);draw();
        row.checked.focus({preventScroll:true});row.checked.scrollIntoView({block:'nearest'});
      };
      if(merge){
        const up=button(label(['上移','Move up']),()=>move(-1),'chevron-up');
        const down=button(label(['下移','Move down']),()=>move(1),'chevron-down');
        up.disabled=!index;down.disabled=index===rows.length-1;
        reorder.append(up,down);
      }
      if(row.error)reorder.append(button(label(['重新读取','Read again']),()=>void load([row.path],row),'refresh-cw'));
      reorder.append(button(label(['移除','Remove']),()=>{rows.splice(index,1);draw()},'trash-2'));
      box.append(row.checked,name,element('span','',row.source?String(row.source.pages):'—'),row.from,row.to,reorder,row.issue);
      files.append(box);
    });
    refresh();
  }

  function plan():Output[]{
    const checked=rows.filter(r=>r.checked.checked);
    const style=method.value;
    const byHeading=!merge&&style==='heading';
    if(!merge){
      for(const [key,control] of Object.entries({fixed,parts,ranges,heading:level}))if(control.parentElement)control.parentElement.hidden=key!==style;
    }
    all.checked=!!checked.length&&checked.length===rows.length;
    all.indeterminate=checked.length>0&&checked.length<rows.length;
    all.disabled=!rows.length;
    clear.disabled=!checked.length;
    const outputs:Output[]=[],inputs:WordOutputRange[]=[];
    let pages=0,blocked=false;
    for(const row of rows){
      const {source,from,to,issue}=row;
      const active=row.checked.checked;
      from.disabled=to.disabled=!source||!active||byHeading;
      if(byHeading&&source){from.value='1';to.value=String(source.pages)}
      issue.textContent=row.error??(!source?label(['正在读取…','Reading…']):'');
      if(!active)continue;
      if(!source){blocked=true;continue}
      const a=byHeading?1:from.valueAsNumber,b=byHeading?source.pages:to.valueAsNumber;
      try{
        if(!positive(a)||!positive(b)||a>source.pages||b>source.pages)
          throw new Error(label(['页码应在 1 至 '+source.pages+' 之间。','Pages must be between 1 and '+source.pages+'.']));
        if(a>b)throw new Error(label(['起始页不能大于结束页。','The first page cannot exceed the last.']));
        if(merge)inputs.push({source,start:a,end:b});
        else for(const part of splitRanges(source,a,b,{method:style,level:Number(level.value),
          count:(style==='fixed'?fixed:parts).valueAsNumber,pages:ranges.value},label))outputs.push(part);
        pages+=b-a+1;
      }catch(error){blocked=true;issue.textContent=message(error)}
    }
    const first=checked[0]?.source;
    if(merge&&!manual)name.value=first?basename(first.name):'';
    const folder=location.value==='custom'?customFolder:first?.path;
    path.title=folder??'';
    path.textContent=location.value==='custom'?customFolder:
      first?(!merge&&checked.length>1?label(['各稿所在目录','Each source folder']):wordFolderCaption(first.path)):'';
    const root=basename(name.value.trim());
    const invalidName=merge&&checked.length>0&&(!root||forbidden.test(root)||/[. ]$/u.test(root));
    const badTime=!timeoutValid(timeout.valueAsNumber);
    feedback.textContent=invalidName?label(['请输入有效的文档名称，不含路径。','Enter a valid file name without a path.']):
      badTime?label(['超时分钟数应为 1 至 35791 的整数。','Timeout must be an integer from 1 to 35791 minutes.']):'';
    if(merge&&inputs.length>1)outputs.push({inputs,name:root+'.docx'});
    count.textContent=label(['选中 '+checked.length+' / '+rows.length+' 份 · '+pages+' 页',
      checked.length+' of '+rows.length+' selected · '+pages+' pages']);
    hint.textContent=merge?label(['按列表顺序逐稿另起一页。重名时自动编号。','Start each document on a new page. Existing names are numbered.']):
      byHeading?label(['整稿按所选及更高级别拆分，首个标题前的文字归入首份。','Include higher levels. Keep prefatory text with the first heading.']):
      style==='ranges'?label(['每个页段单独输出，保留填写顺序，页段不能重叠。','One file per range, in the order entered. Ranges cannot overlap.']):
      style==='parts'?label(['余页从第一份起依次分配，每份多一页。','Extra pages go to the first files, one each.']):
      label(['末份保留余页。重名时自动编号。','Keep the remainder in the last file. Existing names are numbered.']);
    if(outputs.length&&!blocked&&!merge){
      const names=outputs.slice(0,5).map(output=>{
        const r=itemAt(output.inputs, 0);
        return byHeading?output.name:r.start===r.end?String(r.start):r.start+'–'+r.end;
      });
      hint.textContent+=' '+label(['预计 '+outputs.length+' 份','Files · '+outputs.length])+' · '+names.join(' / ')+(outputs.length>5?' …':'');
    }
    start.disabled=reading||!!task||blocked||badTime||invalidName||!outputs.length;
    return start.disabled?[]:outputs;
  }

function sync(){
    main.disabled=reading||!!task;
    close.disabled=!!task;
    stop.hidden=!task;
    retry.hidden=!pending?.length||!!task;
    start.hidden=!!pending||!!task;
    if(reading)status.textContent=label(['正在读取文稿…','Reading documents…']);
  }
  function refresh(){
    pending=undefined;
    progress.hidden=true;
    status.textContent='';
    plan();sync();
  }
  function line(output:Output,error?:string){
    const row=element('div','word-output-result');
    const path=output.path;
    if(path){
      const entry=element('span','',path);
      entry.title=path;
      const open=(folder:boolean)=>tools.app.act(()=>actions.open(path,folder));
      row.append(entry,button(label(['打开文件','Open file']),()=>open(false),'file-text'),
        button(label(['打开所在目录','Open containing folder']),()=>open(true),'folder-open'));
    }else{
      row.classList.add('word-settings-error');
      row.textContent=output.name+' · '+error;
    }
    history.append(row);
    history.scrollTop=history.scrollHeight;
  }
  async function run(outputs:Output[]){
    if(task||!outputs.length)return;
    const controller=task=new AbortController();
    const folder=location.value==='custom'?customFolder:undefined;
    let timedOut=false,done=0;
    const limit=timeout.valueAsNumber*60000;
    const deadline=Date.now()+limit;
    const timer=window.setTimeout(()=>{timedOut=true;controller.abort()},limit);
    controller.signal.addEventListener('abort',()=>{
      status.textContent=label(['正在停止，保留已写入的文件。','Stopping after the current file.']);
    },{once:true});
    pending=outputs;
    feedback.textContent='';
    progress.max=outputs.length;progress.value=0;progress.hidden=false;
    sync();
    try{
      localStorage.setItem(key+':minutes',timeout.value);
      localStorage.setItem(key+':folder',String(showFolder.checked));
      if(merge)localStorage.setItem(key+':file',String(showFile.checked));
      for(const output of outputs){
        // Publish one result and let the user stop the queue before the next write.
        // A dispatched file is atomic. Always receive its final path, even if
        // cancellation arrives while the document is being compiled.
        if(done)await new Promise<void>(resolve=>window.setTimeout(resolve,0));
        if(Date.now()>=deadline){timedOut=true;controller.abort()}
        if(!dialog.open||controller.signal.aborted)break;
        const index=++done;
        status.textContent=index+' / '+outputs.length+' · '+output.name;
        try{
          const result=await actions.write(output.inputs,folder,output.name,deadline);
          output.path=result.path;
          line(output);
        }catch(error){
          if(!controller.signal.aborted)line(output,message(error));
        }
        progress.value=index;
      }
    }catch(error){feedback.textContent=message(error)}
    finally{
      clearTimeout(timer);
      task=undefined;
      pending=outputs.filter(output=>!output.path);
      const succeeded=outputs.length-pending.length;
      const state=timedOut?label(['已超时','Timed out']):controller.signal.aborted?label(['已取消','Cancelled']):
        pending.length?label(['部分未完成','Unfinished items']):label(['已完成','Completed']);
      status.textContent=state+' · '+succeeded+' / '+outputs.length;
      if(!pending.length)pending=undefined;
      sync();
    }
    if(!dialog.open||controller.signal.aborted)return;
    const folders=new Set<string>();
    for(const {path} of outputs){
      if(!path)continue;
      const parent=path.replace(/[^\\/]+$/u,'');
      try{
        if(showFolder.checked&&!folders.has(parent)){
          folders.add(parent);await actions.open(path,true);
        }
        if(merge&&showFile.checked)await actions.open(path,false);
      }catch(error){feedback.textContent=message(error)}
    }
  }
  main.addEventListener('input',event=>{if(event.target!==all)refresh()});
  main.addEventListener('change',refresh);
  dialog.addEventListener('cancel',event=>{if(task){event.preventDefault();task.abort()}});
  dialog.addEventListener('close',()=>{task?.abort();dialog.remove()},{once:true});
  tools.app.popups.closeAll();
  (anchor.closest('.document-pane')??document.body).append(dialog);
  dialog.showModal();
  if(merge)draw();else void load([undefined]);
}
