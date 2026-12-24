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
import type { SingleEdit, SheetTools, SheetSelection } from './sheet-workbench.js';
import { optionalField, isList, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import { sheetRevision } from './sheet-inputs.js';
import { sheetColumn,sheetRange } from '@mokrew/document/sheet-layout';
import { button, element, field, input, type MenuAction } from '@mokrew/workbench/ui/elements';

import type { RangePicker } from './sheet-page-setup.js';

type Label=(zh:string,en:string)=>string;
type Read=(request:Fields)=>Promise<Fields>;
type Mode='insert'|'note'|'hyperlink';
type Area=NonNullable<ReturnType<typeof sheetRange>>;
type Plan={commands:SingleEdit[];rows:string[][];summary:string};
const address=(column:number,row:number)=>sheetColumn(column)+row;
const reference=({start,end}:Area)=>{
  const a=address(start.column,start.row),b=address(end.column,end.row);
  return a===b?a:a+':'+b;
};

export async function annotationObjects(sheetId:string,read:Read,t:Label){
  let offset=0,expected:Fields|undefined;
  const objects:Fields[]=[];
  for(;;){
    const result=await read({view:'xlsx-agent-ast',pinAst:true,expected,selector:{scope:'objects',sheetId,offset,limit:100}});
    const page=object(result.xlsx),stamp=sheetRevision(result.astStamp);
    if(!isList(page.items)||!stamp)
      throw new Error(t('无法读取工作表对象','Cannot read worksheet objects'));
    if(page.readOnly||object(page.sheet).readOnly)throw new Error(t('工作表只读','Read-only sheet'));
    expected??=stamp;
    for(const item of records(page.items))
      if(['note','threadedComment','hyperlink'].includes(String(item.kind)))objects.push(item);
    if(page.nextOffset===undefined)return {objects,expected};
    const next=Number(page.nextOffset);
    if(!Number.isSafeInteger(next)||next<=offset)throw new Error(t('读取分页失败','Invalid page offset'));
    offset=next;
  }
}
type Snapshot=Awaited<ReturnType<typeof annotationObjects>>;
const verify=(read:Read,sheetId:string,expected:Fields)=>
  read({view:'xlsx-agent-ast',expected,selector:{scope:'sheet',sheetId,limit:1}});

function localRange(text:string,t:Label){
  const range=sheetRange(text);
  if(!range||range.sheet!==undefined)throw new Error(t('请选择当前工作表内的区域','Choose a range on this worksheet'));
  return range;
}
function columnRange(text:string,t:Label,rows:Area){
  const match=/^\$?([a-z]{1,3})(?::\$?\1)?$/iu.exec(text.trim());
  const range=localRange(match?match[1]+String(rows.start.row)+':'+match[1]+String(rows.end.row):text,t);
  if(range.start.column!==range.end.column)throw new Error(t('请选择一列','Choose a single column'));
  return range;
}

export async function insertNotes(read:Read,snapshot:Snapshot,sheetId:string,target:string,source:string,
  replace:boolean,author:string,t:Label):Promise<Plan>{
  const to=localRange(target,t),from=columnRange(source,t,to);
  if(to.start.column!==to.end.column||to.start.row!==from.start.row||to.end.row!==from.end.row)
    throw new Error(t('来源列与目标列必须使用相同的起止行','Source and target must be single columns with the same rows'));
  if(to.end.row-to.start.row>=1000)throw new Error(t('每批最多处理 1000 行','Select at most 1,000 rows per batch'));
  const notes=new Map(snapshot.objects.filter(x=>x.kind==='note').map(x=>[x.reference,x]));
  const threads=new Set(snapshot.objects.filter(x=>x.kind==='threadedComment').map(x=>x.reference));
  const rows:string[][]=[],commands:SingleEdit[]=[];
  for(let row=from.start.row;row<=from.end.row;row+=500){
    const last=Math.min(row+499,from.end.row),column=from.start.column;
    const range=address(column,row)+':'+address(column,last);
    const data=object((await read({view:'foreign-clipboard',sheet:sheetId,range,expected:snapshot.expected})).content);
    const cells=records(data.cells);
    if(cells.length!==last-row+1)throw new Error(t('未完整读取来源列','Incomplete source column'));
    for(const [i,item] of cells.entries()){
      const cell=address(to.start.column,row+i),src=address(column,row+i);
      if(item.row!==row+i||item.column!==column||item.unavailable)throw new Error(t('无法读取批注内容','Source unavailable')+' · '+src);
      const value=object(item.content);
      const text=value.kind==='blank'?'':stringValue(item.display??object(value.value).text??value.value??value.code);
      const prior=notes.get(cell);
      let action:string;
      if(!text.trim())action=t('跳过空值','Skip blank');
      else if(threads.has(cell))action=t('保留讨论','Keep thread');
      else if(prior&&!replace)action=t('保留已有批注','Keep note');
      else{
        commands.push({kind:'sheet.setComment',sheetId,cell,author,text:{kind:'plain',text},...(typeof prior?.id==='string'&&{noteId:prior.id})});
        action=prior?t('替换批注','Replace note'):t('插入批注','Insert note');
      }
      rows.push([cell,src,text,action]);
    }
  }
  return {rows,commands,summary:t('将写入批注','Notes to write')+' '+commands.length+' / '+rows.length};
}

// Keep links outside the selected area even if one link spans several cells.
function subtract(area:Area,cut:Area):Area[]{
  const {start:a,end:b}=area;
  const top=Math.max(a.row,cut.start.row),bottom=Math.min(b.row,cut.end.row);
  const left=Math.max(a.column,cut.start.column),right=Math.min(b.column,cut.end.column);
  if(top>bottom||left>right)return [area];
  const remaining:Area[]=[];
  const keep=(r:number,c:number,y:number,x:number)=>{
    if(r<=y&&c<=x)remaining.push({sheet:undefined,start:{row:r,column:c},end:{row:y,column:x}});
  };
  keep(a.row,a.column,top-1,b.column);keep(bottom+1,a.column,b.row,b.column);
  keep(top,a.column,bottom,left-1);keep(top,right+1,bottom,b.column);
  return remaining;
}

export function removeAnnotations(mode:'note'|'hyperlink',snapshot:Snapshot,sheetId:string,ranges:string[],t:Label):Plan{
  const selected=ranges.map(s=>localRange(s,t)),commands:SingleEdit[]=[],rows:string[][]=[];
  for(const item of snapshot.objects){
    if(item.kind!==mode)continue;
    const range=stringValue(item.reference),area=localRange(range,t);
    const remaining=selected.reduce<Area[]>((parts,cut)=>parts.flatMap(part=>subtract(part,cut)),[area]);
    if(remaining.length===1&&remaining[0]===area)continue;
    if(mode==='note'){
      commands.push({kind:'sheet.deleteComment',sheetId,cell:range,...optionalField('noteId',typeof item.id==='string'?item.id:undefined)});
      rows.push([range,stringValue(item.text)]);
    }else{
      if(remaining.length&&(item.truncated||item.activation==='blocked'))
        throw new Error(t('请选中完整链接范围','Select the whole link range')+' · '+range);
      commands.push({kind:'sheet.deleteHyperlink',sheetId,range});
      const {target,location,display,tooltip}=item;
      for(const part of remaining)commands.push({kind:'sheet.setHyperlink',sheetId,range:reference(part),...optionalField('target',typeof target==='string'?target:undefined),
            ...optionalField('location',typeof location==='string'?location:undefined),
            ...optionalField('display',typeof display==='string'?display:undefined),
            ...optionalField('tooltip',typeof tooltip==='string'?tooltip:undefined)});
      rows.push([range,stringValue(target??location),remaining.length?t('仅移除选中部分','Selection only'):t('移除','Remove')]);
    }
  }
  const summary=rows.length?(mode==='note'?t('确认删除选区中的批注？','Delete notes from the selection?'):
    t('确认删除选区中的超链接？','Delete links from the selection?'))+' · '+rows.length:
    mode==='note'?t('选区内没有批注','No notes in the selection'):t('选区内没有超链接','No links in the selection');
  return {rows,commands,summary};
}

export function sheetAnnotationTools(tools:SheetTools,selected:()=>SheetSelection|undefined,read:Read,
  batch:(commands:SingleEdit[])=>Promise<void>,pick?:RangePicker):MenuAction[]{
  const t:Label=(zh,en)=>tools.label([zh,en]);
  async function open(mode:Mode,title:string){
    const selection=selected();
    if(!selection)throw new Error(t('请选择单元格','Select cells'));
    const sheetId=selection.sheet,ranges=selection.ranges?.length?[...selection.ranges]:[selection.range];
    const snapshot=await annotationObjects(sheetId,read,t);
    const dialog=element('dialog','sheet-settings sheet-local-dialog');
    dialog.style.inlineSize='min(510px,94vw)';dialog.setAttribute('aria-label',title);
    const body=element('div','sheet-local-body'),status=element('div','muted');
    status.setAttribute('role','status');status.style.overflowWrap='anywhere';
    const scroll=element('div');scroll.style.maxHeight='31vh';scroll.style.overflowY='auto';
    const table=element('table','sheet-range-preview');scroll.append(table);
    const footer=element('div','sheet-settings-actions');
    const cancel=button(tools.app.tr('cancel'),()=>dialog.close());
    const apply=button(tools.app.tr('confirm'),()=>void commit(),undefined,'primary-button');
    footer.append(cancel,apply);
    dialog.append(element('strong','',title),body,status,scroll,footer);
    let timer=0,generation=0,busy=false,picking=false,plan:Plan|undefined;
    const error=(e:unknown)=>{status.textContent=e instanceof Error?e.message:String(e)};
    async function commit(){
      if(!plan?.commands.length||busy)return;
      busy=true;body.inert=true;cancel.disabled=apply.disabled=true;
      try{
        await verify(read,sheetId,snapshot.expected);
        if(!dialog.open)return;
        await batch(plan.commands);dialog.close();
      }catch(e){error(e)}
      finally{busy=false;body.inert=false;cancel.disabled=apply.disabled=false}
    }
    const render=(next:Plan)=>{
      if(next.commands.length>1000)throw new Error(t('单次最多支持 1000 条编辑，请缩小选区','Reduce the selection to at most 1,000 edits'));
      const rows=mode==='insert'?[[t('目标','Target'),t('来源','Source'),t('批注内容','Note'),t('处理','Action')],...next.rows]:next.rows;
      for(const values of rows){
        const tr=table.insertRow();
        for(const value of values){const td=tr.insertCell();td.title=td.textContent=value}
      }
      status.textContent=next.summary;plan=next;apply.disabled=!plan.commands.length;
    };
    if(mode==='insert'){
      if(ranges.length>1)throw new Error(t('请选择一个连续目标列','Select one continuous destination column'));
      const bounds=localRange(selection.range,t);
      const sourceColumn=bounds.start.column===16384?16383:bounds.start.column+1;
      const target=input(t('目标列','Target column'),selection.range);
      const source=input(t('选择一列，作为批注内容','Use this column as notes'),
        address(sourceColumn,bounds.start.row)+':'+address(sourceColumn,bounds.end.row));
      const existing=element('select'),caption=t('已有批注','Existing notes');
      existing.setAttribute('aria-label',caption);
      existing.append(new Option(t('保留','Keep'),'keep'),new Option(t('替换','Replace'),'replace'));
      const refresh=()=>{
        const ticket=++generation;
        window.clearTimeout(timer);apply.disabled=true;plan=undefined;table.replaceChildren();status.textContent='';
        timer=window.setTimeout(async()=>{
          try{
            const result=await insertNotes(read,snapshot,sheetId,target.value,source.value,existing.value==='replace',
              'mokrew',t);
            if(ticket===generation)render(result);
          }catch(e){if(ticket===generation)error(e)}
        },100);
      };
      for(const control of [target,source]){
        const label=field(control.placeholder,control);
        if(pick){
          const choose=button(t('从网格选择','Pick from grid')+' · '+control.placeholder,()=>{
            const dock=element('div','sheet-setup-picker');
            const value=input(control.placeholder,control.value);value.readOnly=true;value.style.minInlineSize='0';
            let restore:void|(()=>void);
            const finish=(ok:boolean)=>{
              if(ok)control.value=value.value;
              restore?.();dock.remove();picking=false;dialog.showModal();control.focus();refresh();
            };
            dock.append(value,button(tools.app.tr('confirm'),()=>finish(true)),button(tools.app.tr('cancel'),()=>finish(false)));
            document.body.append(dock);picking=true;dialog.close();
            restore=pick(v=>{const range=sheetRange(v);if(range)value.value=reference(range)});
            if(!restore)finish(false);
          },'scan');
          const row=element('div','sheet-range-footer');control.style.flex='1';row.append(control,choose);label.append(row);
        }
        body.append(label);
      }
      body.append(field(caption,existing));body.oninput=refresh;refresh();
    }else{
      const area=element('div','muted',ranges.join('、'));area.style.overflowWrap='anywhere';body.append(area);
      apply.disabled=true;
      try{render(removeAnnotations(mode,snapshot,sheetId,ranges,t))}catch(e){error(e)}
    }
    dialog.oncancel=event=>{if(busy)event.preventDefault()};
    dialog.onclose=()=>{if(!picking&&!dialog.open){generation++;window.clearTimeout(timer);dialog.remove()}};
    document.body.append(dialog);dialog.showModal();
  }
  const action=(mode:Mode,label:string):MenuAction=>({label,run:()=>tools.app.act(()=>open(mode,label))});
  return [action('insert',t('插入指定批注','Insert notes from column')),
    action('note',t('删除批注','Delete notes')),action('hyperlink',t('删除超链接','Remove hyperlinks'))];
}
