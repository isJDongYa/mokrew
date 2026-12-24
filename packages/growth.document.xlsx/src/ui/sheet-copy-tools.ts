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
import { readSheetLayout } from './sheet-grid-results.js';
import { itemAt, isList } from '@mokrew/contracts/field-values';
import type { SheetSelection } from './sheet-workbench.js';
import { sheetAddress, sheetAxes, sheetColumn, sheetLimits, sheetRange, type SheetLayout } from '@mokrew/document/sheet-layout';
import { button, element, field, input, type MenuAction } from '@mokrew/workbench/ui/elements';
import { object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import type { RangePicker } from './sheet-page-setup.js';
import { annotationObjects } from './sheet-annotation-tools.js';

type Read=(request:Fields)=>Promise<Fields>;
type Label=(zh:string,en:string)=>string;
type Mode='multi'|'visible'|'dimensions';
type Address={row:number;column:number};
type Area={start:Address;end:Address};
type Transfer={source:Area;target:Area};
const layers=[
  ['all','全部','All'],['formulas','公式','Formulas'],['values','数值','Values'],['formats','格式','Formats'],
  ['comments','批注','Comments'],['except-borders','边框除外','All except borders'],['widths','列宽','Column widths'],
  ['formula-number','公式和数字格式','Formulas and number formats'],['value-number','值和数字格式','Values and number formats'],
  ['validation','有效性验证','Data validation'],
] as const;
type Layer=typeof layers[number][0];
type Request={mode:Mode;ranges:readonly string[];target:string;layer?:Layer;replace?:boolean};
const ref=(p:Address)=>sheetColumn(p.column)+p.row;
const address=(area:Area)=>ref(area.start)===ref(area.end)?ref(area.start):ref(area.start)+':'+ref(area.end);
const height=(a:Area)=>a.end.row-a.start.row+1;
const width=(a:Area)=>a.end.column-a.start.column+1;
const overlaps=(a:Area,b:Area)=>a.start.row<=b.end.row&&a.end.row>=b.start.row&&a.start.column<=b.end.column&&a.end.column>=b.start.column;
const move=(source:Area,start:Address):Transfer=>({source,target:{start,end:{row:start.row+height(source)-1,column:start.column+width(source)-1}}});

function visibleRuns(first:number,last:number,size:(index:number)=>number) {
  const runs:{first:number;last:number;offset:number}[]=[];
  let count=0;
  for(let n=first;n<=last;n++)if(size(n)>0){
    const prior=runs.at(-1);
    if(prior&&prior.last===n-1)prior.last=n;
    else runs.push({first:n,last:n,offset:count});
    count++;
  }
  return runs;
}
function visibleTransfers(source:Area,target:Address,layout:SheetLayout) {
  const axes=sheetAxes(layout);
  const rows=visibleRuns(source.start.row,source.end.row,n=>axes.rows.size(n));
  const cols=visibleRuns(source.start.column,source.end.column,n=>axes.columns.size(n));
  return rows.flatMap(r=>cols.map(c=>move({start:{row:r.first,column:c.first},end:{row:r.last,column:c.last}},
    {row:target.row+r.offset,column:target.column+c.offset})));
}

async function cells(read:Read,sheet:string,area:Area,t:Label){
  const data:Fields[]=[];
  const step=Math.max(1,Math.floor(500/width(area)));
  for(let row=area.start.row;row<=area.end.row;row+=step)for(let column=area.start.column;column<=area.end.column;column+=500){
    const range=address({start:{row,column},end:{row:Math.min(area.end.row,row+step-1),column:Math.min(area.end.column,column+499)}});
    const page=object((await read({view:'foreign-clipboard',range,sheet})).content);
    data.push(...records(page.cells));
  }
  if(data.length!==width(area)*height(area))throw new Error(t('读取区域不完整，请重试','Incomplete range. Try again.'));
  return data;
}

// A target can cover a different source block. Consume that block first so an overlapping
// translation cannot cascade freshly pasted values into the remaining copies.
function orderTransfers(items:Transfer[],t:Label) {
  const pending=new Set(items),ordered:Transfer[]=[];
  while(pending.size){
    const count=pending.size;
    for(const item of pending){
      if([...pending].some(other=>item!==other&&overlaps(item.target,other.source)))continue;
      pending.delete(item);ordered.push(item);
    }
    if(pending.size===count)throw new Error(t('目标交叉覆盖源区域，请换一个位置','Cyclic overlap. Choose a different destination.'));
  }
  return ordered;
}

export async function planSheetCopy(read:Read,sheet:string,request:Request,t:Label){
  const multi=request.mode==='multi',layer=multi?request.layer??'all':'all';
  const replace=multi&&request.replace;
  if(!request.ranges.length||!multi&&request.ranges.length!==1)throw new Error(t('请先选择一个连续区域','Select a contiguous area'));
  const areas=request.ranges.map(value=>{
    const a=sheetRange(value);
    if(!a||a.sheet)throw new Error(t('请选择当前工作表内的区域','Select ranges on this sheet'));
    return a;
  });
  if(areas.reduce((n,a)=>n+width(a)*height(a),0)>1000)throw new Error(t('单次复制最多 1000 格','Copy up to 1,000 cells at once'));
  if(areas.some((a,i)=>areas.slice(0,i).some(b=>overlaps(a,b))))throw new Error(t('源区域相互重叠，请重新选择','Source ranges overlap. Select again.'));
  const corner={row:Math.min(...areas.map(a=>a.start.row)),column:Math.min(...areas.map(a=>a.start.column))};
  const dest=replace?corner:sheetAddress(request.target);
  if(!dest)throw new Error(t('请指定一个目标单元格','Choose one destination cell'));
  const snapshot=await annotationObjects(sheet,read,t);
  const workbook=object((await read({view:'workbench'})).workbook);
  const model=records(workbook.sheets).find(s=>s.id===sheet);
  if(!model)throw new Error(t('找不到工作表','Worksheet unavailable'));
  const layout=readSheetLayout(model.layout) ?? {};
  const transfers=request.mode==='visible'?visibleTransfers(itemAt(areas, 0),dest,layout):
    areas.map(a=>move(a,{row:dest.row+a.start.row-corner.row,column:dest.column+a.start.column-corner.column}));
  if(!transfers.length)throw new Error(t('选区没有可见单元格','The selection has no visible cells'));
  if(transfers.some(({target})=>target.end.column>sheetLimits.columns||target.end.row>sheetLimits.rows))
    throw new Error(t('目标超出工作表范围','The destination exceeds worksheet limits'));
  const overlap=transfers.some(({target})=>areas.some(source=>overlaps(target,source)));
  if(!multi&&overlap)throw new Error(t('目标与源区域重叠，请选其他位置以保留源数据','Choose a destination outside the source'));
  const preview=transfers.map(({source,target})=>[address(source),height(source)+' × '+width(source),address(target)]);
  const commands:Fields[]=[],occupied:string[]=[],dimensions:string[]=[];
  const notes=new Set(snapshot.objects.filter(o=>o.kind==='note'||o.kind==='threadedComment').map(o=>o.reference));
  const validations=records(model.dataValidations).flatMap(v=>isList(v.ranges)?v.ranges.map(x=>sheetRange(String(x))).filter(a=>!!a):[]);
  const columnSizes=new Map<number,number>(),rowSizes=new Map<number,number>();
  const digit=layout.columnDigitWidth??7;
  const defaultWidth=layout.defaultColumnWidth??Math.floor(((layout.baseColumnWidth??8)+5/digit)*256)/256;
  for(const {source,target} of orderTransfers(transfers,t)){
    const range=address(source),destinationCell=ref(target.start);
    const same=destinationCell===ref(source.start);
    if(layer==='widths'||request.mode==='dimensions'){
      for(let j=0;j<width(source);j++){
        const column=source.start.column+j,to=target.start.column+j;
        const size=layout.columns?.find(c=>c.min<=column&&column<=c.max)?.width??defaultWidth;
        if(column!==to)columnSizes.set(to,size);
      }
      if(layer==='widths')continue;
      for(let i=0;i<height(source);i++){
        const row=source.start.row+i,to=target.start.row+i;
        const size=layout.rows?.find(r=>r.row===row)?.height??layout.defaultRowHeight??15;
        if(row!==to)rowSizes.set(to,size);
      }
    }
    if(same){
      if(layer==='values'||layer==='value-number'){
        const data=await cells(read,sheet,source,t);
        for(const c of data){
          if(!c.formula)continue;
          if(c.unavailable)throw new Error(t('公式尚未计算','Some formulas have not been calculated'));
          const content=object(c.content);
          const frozen=content.kind==='formulaString'?{kind:'inlineString',value:{kind:'plain',text:content.value}}:content;
          commands.push({kind:'sheet.setTypedCell',sheetId:sheet,cell:sheetColumn(Number(c.column))+c.row,content:frozen});
        }
      }
      continue;
    }
    const destination=await cells(read,sheet,target,t);
    for(const c of destination){
      const p={row:Number(c.row),column:Number(c.column)},cell=ref(p);
      const taken=layer==='comments'?notes.has(cell):layer==='validation'?validations.some(a=>overlaps(a,{start:p,end:p})):
        object(c.content).kind!=='blank'||!!c.formula||notes.has(cell);
      if(taken)occupied.push(cell);
    }
    const paste=layer==='except-borders'?'all':layer==='formula-number'?'formulas':layer==='value-number'?'values':layer;
    commands.push({kind:'sheet.copyRange',sourceSheetId:sheet,destinationSheetId:sheet,range,destinationCell,paste});
    if(layer==='value-number'||layer==='formula-number'||layer==='except-borders'){
      const origin=await cells(read,sheet,source,t);
      for(const [i,c] of destination.entries()){
        const style=object(itemAt(origin, i).style);
        const keep=layer==='except-borders';
        commands.push({kind:'sheet.setRangeStyle',sheetId:sheet,range:sheetColumn(Number(c.column))+c.row,
          style:keep?{...style,border:object(c.style).border??{}}:{numberFormat:stringValue(style.numberFormat)||'General'},
          ...(keep?{replace:true}:{})});
      }
    }
  }
  for(const [column,size] of columnSizes){
    dimensions.push(sheetColumn(column)+' → '+size);
    commands.push({kind:'sheet.setColumnProperties',sheetId:sheet,min:column,max:column,width:size,bestFit:false});
  }
  for(const [row,height] of rowSizes){
    dimensions.push(row+' → '+height);
    commands.push({kind:'sheet.setRowProperties',sheetId:sheet,row,height});
  }
  if(commands.length>1000)throw new Error(t('批量操作超过 1000 条，请缩小选区','Reduce the selection to fit 1,000 edits'));
  await read({view:'xlsx-agent-ast',expected:snapshot.expected,selector:{scope:'sheet',sheetId:sheet,limit:1}});
  return {commands,preview,occupied,dimensions,overlap,expected:snapshot.expected};
}
type Plan=Awaited<ReturnType<typeof planSheetCopy>>;

export function sheetCopyTools(tools:OfficeTools,selected:()=>SheetSelection|undefined,read:Read,batch:(commands:Fields[])=>Promise<void>,pick?:RangePicker):MenuAction[] {
  const t:Label=(zh,en)=>tools.label([zh,en]);
  const commands:readonly [Mode,string,string][]=[
    ['multi','多区域复制','Copy multiple ranges'],['visible','复制可见区域到','Copy visible cells to'],
    ['dimensions','复制到并包含行高列宽','Copy with row heights and column widths'],
  ];
  return commands.map(([mode,zh,en])=>({label:t(zh,en),run:()=>tools.app.act(async()=>{
    const selection=selected();
    if(!selection)throw new Error(t('请先选择数据','Select the source data first'));
    const sheet=selection.sheet,ranges=selection.ranges?.length?selection.ranges:[selection.range];
    if(mode!=='multi'&&ranges.length!==1)throw new Error(t('请先选择一个连续区域','Select a contiguous area'));
    const dialog=element('dialog','sheet-settings sheet-copy-tools');
    dialog.setAttribute('aria-label',t(zh,en));dialog.style.inlineSize=mode==='multi'?'min(514px,94vw)':'min(420px,94vw)';
    const form=element('div','sheet-local-body sheet-range-fields'),footer=element('div','sheet-settings-actions');
    const params=element('div','sheet-local-body sheet-range-fields');
    const table=element('table','sheet-range-preview'),summary=element('div','muted');
    summary.style.overflowWrap='anywhere';summary.setAttribute('role','status');
    const cancel=t('取消','Cancel'),confirm=t('确定','OK');
    let layer:Layer='all',current:Plan|undefined,timer=0,tick=0,busy=false;
    const radio=(name:string,group:string,checked=false)=>{
      const label=element('label'),control=input(name,'','radio');
      control.name=group;control.checked=checked;
      label.append(control,' '+name);return {label,control};
    };
    const same=radio(t('替换源数据','Replace source'),'location'),other=radio(t('存放新位置','New location'),'location',true);
    if(mode==='multi'){
      const grid=element('div');
      grid.style.cssText='display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:5px;overflow-wrap:anywhere';
      const radios=new Map<Layer,HTMLInputElement>();
      for(const [i,[id,cn,english]] of layers.entries()){
        const item=radio(t(cn,english),'layer',id==='all');
        item.label.style.gridArea=(i%5+1)+' / '+(1+Math.floor(i/5));
        item.control.oninput=()=>{layer=id;if(id!=='values'&&id!=='value-number')other.control.checked=true};
        radios.set(id,item.control);grid.append(item.label);
      }
      same.control.oninput=()=>{
        if(layer!=='value-number'){layer='values';const radio=radios.get(layer);if(radio)radio.checked=true}
      };
      params.append(element('strong','',t('粘贴选项','Paste options')),grid,element('strong','',t('存放位置','Location')),same.label,other.label);
    }
    const target=input(t('粘贴到（选一个单元格）','Paste to (one cell)'));
    target.style.flex='1';
    const line=element('div','sheet-range-footer');line.append(target);
    if(pick)line.append(button(t('从网格选择','Pick from grid'),()=>{
      const dock=element('div','sheet-setup-picker'),choice=input(target.placeholder,target.value);
      choice.readOnly=true;choice.style.minInlineSize='0';dock.style.maxInlineSize='calc(100vw - 28px)';
      const done=(accept:boolean)=>{
        restore?.();dock.remove();dialog.showModal();if(accept)target.value=choice.value;
        target.focus();schedule();
      };
      dock.append(choice,button(confirm,()=>done(true)),button(cancel,()=>done(false)));
      document.body.append(dock);dialog.close();
      const restore=pick(v=>{const a=sheetRange(v);if(a)choice.value=ref(a.start)});
      if(!restore)done(false);
    },'scan'));
    params.append(line);
    const review=input(t('确认覆盖','Allow replacement'),'','checkbox');
    const warning=field(review.placeholder,review);
    const close=()=>{tick++;window.clearTimeout(timer);dialog.close();dialog.remove()};
    const dismiss=button(cancel,close),submit=button(confirm,()=>void apply(),undefined,'primary-button');
    const request=():Request=>({mode,layer,ranges,replace:same.control.checked,target:target.value});
    const verify=()=>{if(selected()?.sheet!==sheet)throw new Error(t('请回到原工作表','Return to the original worksheet'))};
    const render=(plan:Plan)=>{
      current=plan;table.replaceChildren();
      for(const line of plan.preview){
        const row=table.insertRow();
        for(const s of line){const c=row.insertCell();c.textContent=c.title=s}
      }
      const fields: string[]=[];
      if(!plan.commands.length)fields.push(t('当前选项不会更改数据','No changes for these options'));
      if(plan.overlap)fields.push(same.control.checked?t('将用当前值替换源公式','Replace source formulas with values'):t('目标与源区域重叠','Source and destination overlap'));
      if(plan.occupied.length)fields.push(t('目标已有内容 ','Occupied targets ')+plan.occupied.join('、'));
      if(plan.dimensions.length)fields.push(t('将更改行高或列宽 ','Dimensions to change ')+plan.dimensions.join('、'));
      summary.textContent=fields.join(' · ');
      warning.hidden=!plan.overlap&&!plan.occupied.length;
      submit.disabled=!plan.commands.length||!warning.hidden&&!review.checked;
    };
    function schedule(){
      if(busy)return;
      const token=++tick;
      window.clearTimeout(timer);current=undefined;review.checked=false;warning.hidden=true;line.hidden=same.control.checked;
      table.replaceChildren();summary.textContent='';submit.disabled=true;
      if(!same.control.checked&&!target.value)return;
      timer=window.setTimeout(async()=>{
        try{
          verify();
          const plan=await planSheetCopy(read,sheet,request(),t);
          if(token===tick)render(plan);
        }catch(error){if(token===tick)summary.textContent=error instanceof Error?error.message:String(error)}
      },125);
    }
    async function apply(){
      if(busy||submit.disabled||!current)return;
      busy=true;form.inert=true;submit.disabled=true;dismiss.disabled=true;
      try{
        verify();
        const latest=await planSheetCopy(read,sheet,request(),t);
        verify();
        if(!dialog.open)return;
        if(JSON.stringify(current)!==JSON.stringify(latest)){
          review.checked=false;render(latest);
          summary.textContent=t('数据已更改，请重新核对预览。','Data changed. Review the preview again. ')+summary.textContent;
          return;
        }
        await batch(latest.commands);close();
      }catch(error){summary.textContent=error instanceof Error?error.message:String(error)}
      finally{busy=false;form.inert=false;dismiss.disabled=false;submit.disabled=!current.commands.length||!warning.hidden&&!review.checked}
    }
    params.oninput=schedule;
    review.oninput=()=>{if(current)render(current)};
    footer.append(dismiss,submit);
    const heading=element('small','muted',ranges.join('、'));heading.style.overflowWrap='anywhere';
    form.append(heading,params,table,summary,warning);
    dialog.append(element('h3','',t(zh,en)),form,footer);
    dialog.oncancel=event=>{event.preventDefault();if(!busy)close()};
    document.body.append(dialog);dialog.showModal();schedule();target.focus();
  })}));
}
