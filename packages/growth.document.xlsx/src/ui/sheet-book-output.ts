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
import { readPasteEdits } from './sheet-planned-edits.js';
import type { SingleEdit, SheetTools } from './sheet-workbench.js';
import { availableWorksheetName, reserveWorksheetName } from '@mokrew/xlsx-shared/worksheet-name';
import type {PathListing} from '@mokrew/contracts/paths';
import {sheetColumn,sheetLimits} from '@mokrew/document/sheet-layout';
import { button, element, field, input } from '@mokrew/workbench/ui/elements';
import { optionalField, itemAt, stringValue, object, type Fields } from '@mokrew/contracts/field-values';

import {localPanel,selectField} from './sheet-local-panels.js';

type Mode='split'|'append'|'same'|'combine'|'regroup';
type Label=(zh:string,en:string)=>string;
type Source={id:string;revision:number;name:string;sheets:Fields[]};
type Selection={book:Source;sheet:Fields};
type Part=Selection&{name:string;start:number;height:number;width:number;output:number;range:string};
type Job={file:string;parts:Part[];report?:string;native:boolean};
type Read=(id:string,request:Fields)=>Promise<Fields>;
export type OutputTarget={id:string;first:string;send:(commands:SingleEdit[])=>Promise<void>;
  sheets:()=>Promise<Fields[]>;save:()=>Promise<void>;close?:()=>Promise<void>};
type Services={current:()=>Source;active:()=>string|undefined;read:Read;check:(book:Source)=>Promise<void>;
  add:(next:(books:Source[])=>void)=>void;folder:(next:(dir:PathListing)=>void)=>void;
  native:(sheets:Fields[],path?:string)=>Promise<void>;create:(path:string)=>Promise<OutputTarget>};

const outputError=(error:unknown)=>String(error).replace(/^(?:Error:\s*)+/u,'');
const stem=(file:string)=>file.replace(/\.[^.]+$/u,'');
const sourceName=({sheet}:Selection)=>String(sheet.name);
export function outputPlan(mode:Mode,active:Selection[],start:number,prefix:string,t:Label):Job[]{
  const native=mode!=='append'&&mode!=='same';
  if(!active.length)throw Error(t('请勾选工作表','Select worksheets'));
  if(!native&&(!Number.isInteger(start)||start<1||start>sheetLimits.rows))throw Error(t('请检查起始行','Check starting row'));
  const groups=new Map<string,Selection[]>(),files=new Set<string>();
  for(const row of active){
    const key=mode==='split'?row.book.id+'/'+String(row.sheet.id):mode==='regroup'?sourceName(row).toLowerCase():'';
    if(!groups.has(key))groups.set(key,[]);
    groups.get(key)?.push(row);
  }
  return [...groups.values()].map(rows=>{
    const file=prefix+(['split','regroup'].includes(mode)?sourceName(itemAt(rows, 0)):'')+'.xlsx';
    if(!stem(file).trim()||/[\\/:*?"<>|\x00-\x1f]/u.test(file)||files.has(file.toLowerCase()))
      throw Error(t('文件名无效或重复','Invalid or duplicate file name')+' · '+file);
    files.add(file.toLowerCase());
    const names=new Set<string>(),targets=new Map<string,{name:string;row:number}>();
    const parts=rows.map(row=>{
      const key=mode==='append'?'':sourceName(row).toLowerCase();
      let target=native?undefined:targets.get(key);
      if(!target){
        const preferred=mode==='append'?t('总表','Combined'):mode==='regroup'?stem(row.book.name):sourceName(row);
        target={name:reserveWorksheetName(preferred, names, 'Sheet'),row:1};
        targets.set(key,target);
      }
      const end=object(row.sheet.usedCell);
      const height=native?0:(Number(end.row)||1)-start+1,width=Number(end.column)||1;
      if(!native&&(height<=0||width<1||width>sheetLimits.columns||height+target.row-1>sheetLimits.rows))
        throw Error(t('请检查来源范围和起始行','Check source bounds and starting row')+' · '+sourceName(row));
      const output=target.row;
      target.row+=height;
      if(!native&&width+1>sheetLimits.columns)throw Error(t('结果超出末列','Last column exceeded'));
      const range=native?'A1':'B'+output+':'+sheetColumn(width+1)+(target.row-1);
      return {...row,name:target.name,output,range,height,width,start};
    });
    const report=mode==='combine'||!native?reserveWorksheetName(t('合并报告','Merge report'), names, 'Sheet'):undefined;
    return {file,parts,...optionalField('report', report),native};
  });
}

export function outputPaths(jobs:Job[],directory:PathListing,t:Label){
  const taken=new Set(directory.entries.map(e=>e.name.normalize('NFC').toLowerCase()));
  return jobs.map(job=>{
    const name=job.file.normalize('NFC').toLowerCase();
    if(taken.has(name))throw Error(t('文件已存在','File already exists')+' · '+job.file);
    taken.add(name);
    return directory.path+(directory.path.endsWith(directory.separator)?'':directory.separator)+job.file;
  });
}

async function appendParts(part:Part,id:string,target:OutputTarget,read:Read,t:Label){
  const {width,height,start,output}=part;
  const rowsPerPage=Math.max(1,Math.floor(500/width));
  for(let y=0;y<height;y+=rowsPerPage)for(let x=0;x<width;x+=500){
    const range=sheetColumn(1+x)+(start+y)+':'+sheetColumn(Math.min(width,x+500))+(start+Math.min(height,y+rowsPerPage)-1);
    const source=(await read(part.book.id,{view:'foreign-clipboard',sheet:part.sheet.id,range})).content;
    if(!source)throw Error(t('无法读取来源区域','Source range unavailable')+' · '+range);
    const commands:SingleEdit[]=[];
    for(const mode of ['values','formats']){
      const plan=await read(target.id,{view:'foreign-paste',mode,sheet:id,cell:sheetColumn(2+x)+(output+y),source});
      const edits=readPasteEdits(plan.commands);
      // Blank output sheets have no pre-existing validation or objects. Keep rich
      // and error cells typed, but send ordinary numeric rectangles in one edit.
      const pageHeight=Math.min(rowsPerPage,part.height-y),columns=Math.min(500,width-x);
      if(edits.length===pageHeight*columns&&edits.length){
        const cells=edits.filter(edit=>edit.kind==='sheet.setTypedCell');
        if(mode==='values'&&cells.length===edits.length&&cells.every(c=>c.content.kind==='number'||c.content.kind==='boolean'||c.content.kind==='blank')){
          const values=Array.from({length:pageHeight},(_,i)=>cells.slice(i*columns,(i+1)*columns).map(({content})=>
            content.kind==='number'||content.kind==='boolean'?content.value:null));
          commands.push({kind:'sheet.setRange',sheet:id,startCell:itemAt(cells, 0).cell,values});continue;
        }
        if(mode==='formats'&&edits.every(edit=>edit.kind==='sheet.setRangeStyle')){
          let first=0;
          while(first<edits.length){
            let last=first;
            const key=JSON.stringify(itemAt(edits, first).style);
            const edge=first%columns===0?edits.length:first+columns-first%columns;
            while(last+1<edge&&JSON.stringify(itemAt(edits, last+1).style)===key)last++;
            if(first%columns===0&&last-first+1>columns)last-=((last-first+1)%columns);
            const start=String(itemAt(edits, first).range);
            commands.push({...itemAt(edits,first),range:first===last?start:start+':'+itemAt(edits, last).range});
            first=last+1;
          }
          continue;
        }
      }
      commands.push(...edits);
    }
    if(!commands.length)throw Error(t('没有读取到来源内容','Source data missing'));
    await target.send(commands);
  }
}
export async function writeOutput(job:Job,target:OutputTarget,read:Read,check:Services['check'],t:Label){
  const names=[...new Set(job.parts.map(p=>p.name))];
  const temp=job.report??availableWorksheetName('_Blank', new Set(names.map(n=>n.toLowerCase())));
  const commands:SingleEdit[]=[{kind:'workbook.renameSheet',sheetId:target.first,name:temp}];
  if(job.native){
    for(const [i,p] of job.parts.entries()){
      commands.push({kind:'workbook.copyWorksheetFrom',sourceId:p.book.id,sourceRevision:p.book.revision,
        sheetId:stringValue(p.sheet.id),name:p.name,state:'visible',position:i+1});
    }
  }else for(const name of names)commands.push({kind:'workbook.addSheet',name});
  if(!job.report)commands.push({kind:'workbook.deleteSheet',sheetId:target.first});
  await target.send(commands);
  const sheets=await target.sheets();
  for(const part of job.parts){
    const tab=sheets.find(s=>s.name===part.name);
    if(!tab)throw Error(t('未找到输出工作表','Missing output sheet')+' · '+part.name);
    if(!job.native){
      await check(part.book);
      await appendParts(part,String(tab.id),target,read,t);
      await check(part.book);
    }
  }
  if(job.report){
    const values=[[t('来源文件','Workbook'),t('工作表','Sheet'),t('行数','Rows'),t('结果位置','Result')],
      ...job.parts.map(p=>[p.book.name,sourceName(p),job.native?'':p.height,p.name+'!'+p.range])];
    await target.send([{kind:'sheet.setRange',sheet:target.first,startCell:'A1',values},
      ...job.parts.map<SingleEdit>((p,i)=>({kind:'sheet.setHyperlink',sheetId:target.first,range:'D'+(2+i),
        location:"'"+p.name.replaceAll("'","''")+"'!"+p.range,display:p.name+'!'+p.range}))]);
  }
  await target.save();
}

const isHidden=(sheet:Fields)=>sheet.hidden===true||['hidden','veryHidden'].includes(String(sheet.state));
const usedRange=(sheet:Fields)=>{
  const end=object(sheet.usedCell);
  return 'A1:'+sheetColumn(Number(end.column)||1)+(Number(end.row)||1);
};
const copies=(job:Job)=>job.parts.map(({book,sheet,name})=>({
  sourceId:book.id,sourceRevision:book.revision,sheetId:sheet.id,name,
}));
function previewJobs(panel:ReturnType<typeof localPanel>,sample:HTMLElement,jobs:Job[],directory:PathListing|undefined,t:Label){
  sample.replaceChildren();panel.action.disabled=true;
  for(const job of jobs){
    const file=element('strong','',job.file);file.style.overflowWrap='anywhere';sample.append(file);
    for(const p of job.parts){
      const text=p.book.name+' / '+sourceName(p)+(job.native?'!'+usedRange(p.sheet):'')+
        (isHidden(p.sheet)?t('（隐藏表导出为可见表）',' (hidden sheet exported as visible)'):'')+' → '+p.name+(job.native?'':'!'+p.range);
      const row=element('div','',text);row.style.overflowWrap='anywhere';sample.append(row);
    }
  }
  if(!jobs.length)return;
  panel.body.scrollTop=panel.body.scrollHeight;
  if(directory)outputPaths(jobs,directory,t);
  panel.status.textContent=jobs.reduce((sum,job)=>sum+job.parts.length,0)+t(' 张工作表，',' sheets, ')+jobs.length+t(' 个输出文件',' output files');
  panel.action.disabled=!directory;
}

async function exportJobs(panel:ReturnType<typeof localPanel>,services:Services,directory:PathListing|undefined,jobs:Job[],t:Label){
  if(!directory||!jobs.length)throw Error(t('请先预览并选择目录','Preview and select a folder'));
  const paths=outputPaths(jobs,directory,t);
  panel.body.inert=true;
  let done=0,file=itemAt(jobs, 0).file;
  try{
    for(const book of new Set(jobs.flatMap(j=>j.parts.map(p=>p.book))))await services.check(book);
    // Preflight the complete selection so a dependency in a later sheet
    // cannot leave earlier exports or empty placeholder files behind.
    for(const job of jobs){
      if(!panel.panel.isConnected)return;
      if(!job.native||job.report||jobs.length===1)continue;
      file=job.file;
      panel.status.textContent=t('检查整表复制 · ','Checking whole sheets · ')+file;
      await services.native(copies(job));
    }
    for(const [i,job] of jobs.entries()){
      if(!panel.panel.isConnected)break;
      file=job.file;
      panel.status.textContent=file+' · '+(i+1)+' / '+jobs.length;
      if(job.native&&!job.report)await services.native(copies(job),paths[i]);
      else{
        const target=await services.create(itemAt(paths, i));
        try{await writeOutput(job,target,services.read,services.check,t)}
        finally{await target.close?.()}
      }
      directory.entries.push({kind:'file',name:file,path:itemAt(paths, i)});
      done++;
    }
    panel.status.textContent=t('已导出 ','Exported ')+done+' / '+jobs.length+' · '+directory.path;
  }catch(e){
    throw Error(t('已完成 ','Completed ')+done+' / '+jobs.length+' · '+file+' · '+outputError(e));
  }finally{panel.body.inert=false}
}

export function bookOutputMenu(tools:SheetTools,services:Services){
  const t:Label=(zh,en)=>tools.label([zh,en]);
  const modes:[Mode,string][]=[['split',t('工作簿按工作表拆分','Split by worksheet')],['append',t('合并成一个工作表','Append to one sheet')],
    ['same',t('按相同表名合并工作表','Append by sheet name')],['combine',t('整合成一个工作簿','Combine in one workbook')],
    ['regroup',t('按相同表名整合工作簿','Group workbooks by sheet name')]];
  return (anchor:HTMLElement)=>[...modes.map(([initial,label])=>({operation:initial,label,run:()=>{
    const source=services.current();
    const mode=selectField(t('处理方式','Operation'),modes,initial);
    const first=input(t('起始行','Starting row'),'1','number');first.min='1';first.max=String(sheetLimits.rows);
    const rowField=field(first.placeholder,first);
    const include=input(t('包含隐藏工作表','Include hidden sheets'),'','checkbox');
    const list=element('div','sheet-local-body'),sample=element('div','sheet-local-body');
    const prefix=input(t('文件名','File name'));
    const fileField=field(prefix.placeholder,prefix);
    const entries:(Selection&{box:HTMLInputElement;wrap:HTMLLabelElement;hidden:boolean})[]=[];
    let jobs:Job[]=[],directory:PathListing|undefined;
    const panel=localPanel(tools,anchor,label,t('导出副本','Export copies'),async()=>{
      try{await exportJobs(panel,services,directory,jobs,t)}
      finally{jobs=[]}
    },()=>!!directory&&!!jobs.length);
    panel.panel.classList.add('sheet-book-output');
    sample.classList.add('sheet-book-preview');
    const reset=()=>{
      jobs=[];panel.action.disabled=true;sample.replaceChildren();
      const values=['append','same'].includes(mode.value);
      rowField.hidden=!values;
      panel.status.textContent=values?t('从起始行逐段追加，保留值和格式，含该行的表头。','Append from the starting row, including headers. Values and formatting only.'):
        t('原生复制，保留支持的公式和格式。无法单独复制的依赖会报告错误。','Copy supported formulas and formats. Unsupported dependencies will be reported.');
      for(const entry of entries){
        entry.wrap.hidden=entry.hidden&&!include.checked||mode.value==='split'&&entry.book.id!==source.id;
        if(entry.wrap.hidden)entry.box.checked=false;
      }
    };
    const add=(book:Source)=>{
      if(entries.some(row=>row.book.id===book.id))return;
      const all=input(book.name,'','checkbox');
      const group=element('div','sheet-local-body');
      group.append(field(book.name,all));
      for(const sheet of book.sheets){
        const text=String(sheet.name),box=input(text,'','checkbox'),wrap=field(text,box);
        box.checked=book.id!==source.id||sheet.id===services.active();
        const hidden=isHidden(sheet);
        entries.push({book,sheet,box,wrap,hidden});
        box.onchange=()=>{all.checked=false;all.indeterminate=true;reset()};
        group.append(wrap);
      }
      all.onchange=()=>{for(const row of entries)if(row.book===book&&!row.wrap.hidden)row.box.checked=all.checked;reset()};
      list.append(group);
    };
    const books=button(t('添加文件','Add files'),()=>services.add(added=>{
      added.forEach(add);reset();if(!panel.panel.isConnected)panel.open();
    }));
    const change=()=>{
      const multiple=['split','regroup'].includes(mode.value);
      prefix.value=mode.value==='split'?stem(source.name)+'-':multiple?'':t('合并结果','Combined');
      if(fileField.firstElementChild)fileField.firstElementChild.textContent=multiple?t('文件名前缀','File prefix'):prefix.placeholder;
      books.hidden=mode.value==='split';reset();
    };
    const show=button(t('预览结果','Preview'),()=>{
      reset();
      try{
        const active=entries.filter(e=>e.box.checked&&!e.wrap.hidden);
        jobs=outputPlan(mode.selectedValue(),active,Number(first.value),prefix.value,t);
        previewJobs(panel,sample,jobs,directory,t);
      }catch(error){panel.status.textContent=outputError(error)}
    });
    const target=input(t('保存文件夹','Destination folder'));target.readOnly=true;
    const choose=button(t('选择目录','Choose folder'),()=>services.folder(dir=>{
      directory=dir;target.title=target.value=dir.path;if(!panel.panel.isConnected)panel.open();
      try{previewJobs(panel,sample,jobs,dir,t)}catch(error){panel.status.textContent=outputError(error)}
    }));
    add(source);mode.onchange=change;include.onchange=reset;first.oninput=reset;prefix.oninput=reset;
    panel.body.append(field(mode.ariaLabel??'',mode),field(include.placeholder,include),list,books,rowField,fileField,
      show,sample,field(target.placeholder,target),choose);
    change();panel.open();
  }})),...worksheetActions(tools,services,anchor,t)];
}

type WorksheetRange={book:Source;from:number;to:number};
const available=(book:Source,includeHidden:boolean)=>book.sheets.filter(sheet=>includeHidden||!isHidden(sheet));
export function worksheetPlan(inputs:WorksheetRange[],split:number|undefined,prefix:string,includeHidden:boolean,t:Label):Job[]{
  if(split===undefined&&new Set(inputs.map(i=>i.book.id)).size<2)throw Error(t('请至少选择两个文件','Select at least two files'));
  if(split!==undefined&&(!Number.isSafeInteger(split)||split<1||inputs.length!==1))throw Error(t('请检查每个文件的工作表数','Check sheets per file'));
  const selected:Selection[]=[];
  const files=new Set<string>();
  for(const {book,from,to} of inputs){
    if(files.has(book.id))throw Error(t('来源文件重复','Duplicate workbook')+' · '+book.name);
    files.add(book.id);
    const sheets=available(book,includeHidden);
    if(!Number.isSafeInteger(from)||!Number.isSafeInteger(to)||from<1||from>to||to>sheets.length)
      throw Error(t('请检查工作表序号范围','Check worksheet range')+' · '+book.name);
    for(const sheet of sheets.slice(from-1,to))selected.push({sheet,book});
  }
  const size=split??selected.length;
  const jobs:Job[]=[];
  for(let i=0;i<selected.length;i+=size){
    const group=selected.slice(i,i+size);
    const filename=split?prefix+sourceName(itemAt(group, 0)):prefix.replace(/\.xlsx$/iu,'');
    const job=itemAt(outputPlan('combine',group,1,filename,t), 0);
    jobs.push({file:job.file,native:true,parts:job.parts});
  }
  return jobs;
}

function worksheetActions(tools:SheetTools,services:Services,anchor:HTMLElement,t:Label){
  return [true,false].map(split=>{
    const label=split?t('按整表拆分文档','Split document by worksheet'):t('按整表合并文档','Merge whole worksheets');
    return {operation:split?'byCount':'whole',label,run:()=>{
      const source=services.current();
      const items:WorksheetRange[]=[];
      const list=element('div','sheet-local-body'),preview=element('div','sheet-local-body');
      const group=input(t('每个文件的工作表数','Worksheets per file'),'1','number');group.min='1';
      const include=input(t('包含隐藏工作表','Include hidden sheets'),'','checkbox');
      const filename=input(split?t('文件名前缀','File prefix'):t('输出名称','Output name'),split?'':stem(source.name)+'(1).xlsx');
      const dest=input(t('保存文件夹','Destination folder'));dest.readOnly=true;
      let directory:PathListing|undefined,jobs:Job[]=[];
      const panel=localPanel(tools,anchor,label,split?t('开始拆分','Split'):t('开始合并','Merge'),async()=>{
        try{await exportJobs(panel,services,directory,jobs,t)}
        finally{jobs=[]}
      },()=>!!directory&&!!jobs.length);
      panel.panel.classList.add('sheet-book-output');
      preview.classList.add('sheet-book-preview');
      const invalidate=()=>{
        jobs=[];panel.action.disabled=true;preview.replaceChildren();
        const count=items.reduce((sum,i)=>sum+Math.max(0,i.to-i.from+1),0);
        panel.status.textContent=!split&&items.length<2?t('请至少选择两个文件','Select at least two files'):
          t('已选 ','Selected ')+count+t(' 张工作表，按整表复制。',' whole worksheets.');
      };
      const paint=()=>{
        invalidate();list.replaceChildren();
        for(const [i,item] of items.entries()){
          const sheets=available(item.book,include.checked);
          const title=element('strong','',item.book.name+' · '+sheets.length+t(' 张工作表',' worksheets'));
          title.style.overflowWrap='anywhere';list.append(title);
          const summary=element('div','muted',sheets.map((sheet,j)=>(j+1)+' '+sheet.name+
            (isHidden(sheet)?t('（隐藏）',' (hidden)'):'')).join(' · '));
          summary.style.overflowWrap='anywhere';list.append(summary);
          for(const key of ['from','to'] as const){
            const ctrl=input(key==='from'?t('起始工作表序号','First worksheet'):t('结束工作表序号','Last worksheet'),String(item[key]),'number');
            ctrl.min='1';ctrl.max=String(sheets.length);ctrl.oninput=()=>{item[key]=Number(ctrl.value);invalidate()};
            list.append(field(ctrl.placeholder,ctrl));
          }
          if(!split){
            const move=(by:number)=>{items.splice(i,1);if(by)items.splice(i+by,0,item);paint()};
            const up=button(t('上移','Up'),()=>move(-1)),down=button(t('下移','Down'),()=>move(1));
            up.disabled=!i;down.disabled=i===items.length-1;
            const bar=element('div','sheet-settings-actions');
            bar.append(up,down,button(t('移除','Remove'),()=>move(0)));list.append(bar);
          }
        }
      };
      const add=(books:Source[])=>{
        for(const book of books)if(!items.some(i=>i.book.id===book.id))
          items.push({book,from:1,to:available(book,include.checked).length});
        paint();if(!panel.panel.isConnected)panel.open();
      };
      const show=button(t('预览结果','Preview'),()=>{
        invalidate();
        try{
          jobs=worksheetPlan(items,split?Number(group.value):undefined,filename.value,include.checked,t);
          previewJobs(panel,preview,jobs,directory,t);
        }catch(e){panel.status.textContent=outputError(e)}
      });
      const choose=button(t('选择目录','Choose folder'),()=>services.folder(dir=>{
        directory=dir;dest.title=dest.value=dir.path;
        if(!panel.panel.isConnected)panel.open();
        try{previewJobs(panel,preview,jobs,dir,t)}catch(e){panel.status.textContent=outputError(e)}
      }));
      group.oninput=filename.oninput=invalidate;
      include.onchange=()=>{
        for(const item of items){item.from=1;item.to=available(item.book,include.checked).length}
        paint();
      };
      panel.body.append(field(include.placeholder,include),list,split?field(group.placeholder,group):button(t('添加文件','Add files'),()=>services.add(add)),
        field(filename.placeholder,filename),show,preview,field(dest.placeholder,dest),choose);
      add([source]);
    }};
  });
}
