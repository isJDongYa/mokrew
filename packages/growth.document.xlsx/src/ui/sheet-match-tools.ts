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
import { sheetRevision } from './sheet-inputs.js';
import { worksheetNameIssue } from '@mokrew/xlsx-shared/worksheet-name';
import type { RangePicker } from './sheet-page-setup.js';
import type { SheetSelection } from './sheet-workbench.js';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import { sheetColumn, sheetLimits, sheetRange } from '@mokrew/document/sheet-layout';
import { button, element, field, input, type MenuAction } from '@mokrew/workbench/ui/elements';
import { omitUndefined, itemAt, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';

type Read=(request:Fields)=>Promise<Fields>;
type Label=(zh:string,en:string)=>string;
type Value=string|number|boolean|null;
type MatchRequest={first:string;second:string;left?:number;right?:number;name?:string;duplicates?:'skip'|'first'|'last';common?:boolean};
const normalize=(v:Value)=>stringValue(v).trim().toLowerCase();
const asValue=(cell:Fields):Value=>{
  const c=object(cell.content);
  if(c.kind==='blank')return null;
  if(c.kind==='number' && typeof c.value==='number' || c.kind==='boolean' && typeof c.value==='boolean')return c.value;
  return stringValue(object(c.value).text??c.value??c.code??cell.display);
};

async function readTable(read:Read,active:string,sheets:Fields[],range:string,t:Label){
  const area=sheetRange(range);
  if(!area||area.end.row===area.start.row||area.end.column===area.start.column)
    throw new Error(t('请为两表选择包含标题的至少两行两列','Include headers and at least two rows and columns in each table'));
  const sheet=sheets.find(item=>area.sheet?normalize(stringValue(item.name))===normalize(area.sheet):item.id===active);
  if(!sheet)throw new Error(t('在当前工作簿找不到该表','Sheet not found in the current workbook'));
  const {start,end}=area,w=end.column-start.column+1,h=end.row-start.row+1;
  if(w*h>50000)throw new Error(t('每个区域最多支持 50000 格','Select up to 50,000 cells in each area'));
  const rows:Value[][]=Array.from({length:h},()=>[]);
  const step=Math.max(1,Math.floor(500/w));
  for(let row=start.row;row<=end.row;row+=step)for(let column=start.column;column<=end.column;column+=500){
    const bottom=Math.min(end.row,row+step-1),last=Math.min(end.column,column+499);
    const range=sheetColumn(column)+row+':'+sheetColumn(last)+bottom;
    const cells=records(object((await read({view:'foreign-clipboard',range,sheet:sheet.id})).content).cells);
    if(cells.length!==(bottom-row+1)*(last-column+1))throw new Error(t('区域未读取完整','Incomplete range'));
    for(const c of cells){
      if(c.unavailable)throw new Error(sheetColumn(Number(c.column))+c.row+t(' 的公式尚未计算',' has a pending formula'));
      itemAt(rows, Number(c.row)-start.row).push(asValue(c));
    }
  }
  const fields=itemAt(rows, 0).map((v,i)=>({name:stringValue(v).trim(),column:sheetColumn(start.column+i)}));
  return {fields,rows:rows.slice(1),first:start.row+1};
}

function nextName(sheets:Fields[]){
  const names=new Set(sheets.map(s=>normalize(stringValue(s.name))));
  let i=sheets.length+1;
  while(names.has('sheet'+i))i++;
  return 'Sheet'+i;
}

export async function planSheetMatch(read:Read,sheet:string,request:MatchRequest,t:Label) {
  const selector={scope:'sheet',sheetId:sheet,limit:1};
  const snap=await read({view:'xlsx-agent-ast',selector,pinAst:true});
  const stamp=sheetRevision(snap.astStamp);
  if(!stamp||object(snap.xlsx).readOnly)
    throw new Error(t('无法读取可编辑的工作簿','An editable workbook is required'));
  const expected=stamp;
  const book=object((await read({view:'workbench'})).workbook),sheets=records(book.sheets);
  if(object(book.protection).lockStructure)throw new Error(t('工作簿结构受保护，不能新增工作表','Workbook protection prevents adding sheets'));
  const name=request.name?.trim()??nextName(sheets);
  if(worksheetNameIssue(name) || sheets.some(s=>normalize(stringValue(s.name))===normalize(name)))
    throw new Error(t('请输入可用且不重复的工作表名称','Choose an unused, valid sheet name'));
  const base=await readTable(read,sheet,sheets,request.first,t);
  const extra=await readTable(read,sheet,sheets,request.second,t);
  await read({view:'xlsx-agent-ast',selector,expected});

  const leftNames=base.fields.map(h=>normalize(h.name)),rightNames=extra.fields.map(h=>normalize(h.name));
  const common=leftNames.map(n=>n?rightNames.indexOf(n):-1);
  const preferred=leftNames.findIndex((n,i)=>['key','id','编号','编码','序号','标识'].includes(n)&&itemAt(common, i)>=0);
  const left=request.left??(preferred>=0?preferred:Math.max(0,common.findIndex(i=>i>=0)));
  const right=request.right??Math.max(0,common[left]??-1);
  if(!base.fields[left]||!extra.fields[right])throw new Error(t('请重新选择匹配列','Select valid key columns'));
  const pairs:[[number,number],...[number,number][]]=[[left,right]];
  if(request.common)common.forEach((j,i)=>{
    if(i!==left&&j>=0&&j!==right&&leftNames.indexOf(itemAt(leftNames, i))===leftNames.lastIndexOf(itemAt(leftNames, i))&&
      rightNames.indexOf(itemAt(rightNames, j))===rightNames.lastIndexOf(itemAt(rightNames, j)))pairs.push([i,j]);
  });
  const additions=extra.fields.flatMap((_,i)=>pairs.some(([,index])=>index===i)?[]:[i]);
  const warnings:string[]=[],seen=new Set<string>();
  function title(header:{name:string;column:string}){
    const base=header.name||t('列 ','Column ')+header.column;
    let label=base;
    for(let n=2;seen.has(normalize(label));n++)label=base+'_'+n;
    if(label!==base)warnings.push(t('同名字段 ','Duplicate field ')+base+' → '+label);
    if(!header.name)warnings.push(t('空标题 ','Empty header ')+header.column+' → '+label);
    seen.add(normalize(label));return label;
  }
  const headings=[...base.fields.map(title),...additions.map(i=>title(itemAt(extra.fields, i)))];
  if(headings.length>sheetLimits.columns||headings.length*(base.rows.length+1)>50000)
    throw new Error(t('合并结果超过 50000 格，请缩小选区','Reduce the selection to fit 50,000 output cells'));
  function keys(data:typeof base,side:0|1) {
    const label=t('区域 ','Area ')+(side+1)+' · ';
    const values=new Map<string,{parts:string[];indexes:number[]}>();
    const ids=data.rows.map((row,index)=>{
      const parts=pairs.map(p=>normalize(itemAt(row, p[side])));
      const addr=itemAt(data.fields, pairs[0][side]).column+(data.first+index);
      if(parts.some(part=>!part)){
        warnings.push(label+addr+t(' 空键',' empty key'));return '';
      }
      const id=JSON.stringify(parts);
      const group=values.get(id);
      if (group) group.indexes.push(index);
      else values.set(id,{parts,indexes:[index]});
      return id;
    });
    for(const {parts,indexes} of values.values())if(indexes.length>1){
      const cells=indexes.map(i=>itemAt(data.fields, pairs[0][side]).column+(data.first+i));
      warnings.push(label+t('重复键 ','duplicate key ')+parts.join(' / ')+' · '+cells.join('、'));
    }
    return {ids,values};
  }
  const a=keys(base,0),b=keys(extra,1);
  const values:Value[][]=[headings];
  let matched=0;
  for(const [i,row] of base.rows.entries()){
    const id=itemAt(a.ids, i),indexes=b.values.get(id)?.indexes;
    if(id&&!indexes)warnings.push(t('区域 1 未匹配 ','Unmatched in area 1 ')+base.fields[left].column+(base.first+i)+' · '+stringValue(row[left]));
    const index=indexes&&(indexes.length===1||request.duplicates==='first'?indexes[0]:request.duplicates==='last'?indexes.at(-1):undefined);
    if(index!==undefined)matched++;
    values.push([...row,...additions.map(j=>index===undefined?null:itemAt(extra.rows, index)[j]??null)]);
  }
  for(const [i,id] of b.ids.entries())if(id&&!a.values.has(id))
    warnings.push(t('区域 2 多余行 ','Only in area 2 ')+extra.fields[right].column+(extra.first+i)+' · '+stringValue(itemAt(extra.rows, i)[right]));
  return {left,right,leftFields:base.fields,rightFields:extra.fields,matched,warnings,values,expected,name,
    commands:[{kind:'workbook.importDelimitedSheet',name,values}]};
}
type Plan=Awaited<ReturnType<typeof planSheetMatch>>;

export function sheetMatchTools(tools:OfficeTools,selected:()=>SheetSelection|undefined,read:Read,batch:(commands:Fields[])=>Promise<void>,pick?:RangePicker):MenuAction {
  const t:Label=(zh,en)=>tools.label([zh,en]);
  const label=t('按相同列内容匹配两表数据','Match two tables by common fields');
  return {label,run:()=>tools.app.act(async()=>{
    const selection=selected();
    if(!selection)throw new Error(t('请先选择数据区域','Select a source area first'));
    const sheet=selection.sheet;
    const dialog=element('dialog','sheet-settings sheet-match-tools');
    dialog.setAttribute('aria-label',label);dialog.style.inlineSize='min(560px,94vw)';
    const form=element('div','sheet-local-body sheet-range-fields');
    const footer=element('div','sheet-settings-actions'),preview=element('div','sheet-local-body');
    const status=element('div','muted');status.setAttribute('role','status');status.style.overflowWrap='anywhere';
    const cancel=t('取消','Cancel'),confirm=t('确定','OK');
    let tick=0,timer=0,busy=false,current:Plan|undefined;
    const close=()=>{tick++;window.clearTimeout(timer);dialog.close();dialog.remove()};
    const dismiss=button(cancel,close),submit=button(t('合并到新工作表','Merge into a new sheet'),()=>void apply(),undefined,'primary-button');
    function area(name:string,value:string) {
      const control=input(name,value),row=element('div','sheet-range-footer');
      control.style.flex='1';row.append(element('span','',name),control);
      if(pick)row.append(button(t('从网格选择','Pick from grid')+' · '+name,()=>{
        const dock=element('div','sheet-setup-picker'),choice=input(name,control.value);
        choice.readOnly=true;choice.style.minInlineSize='0';dock.style.maxInlineSize='calc(100vw - 28px)';
        const done=(accept:boolean)=>{
          restore?.();dock.remove();dialog.showModal();
          if(accept){control.value=choice.value;resetKeys()}
          control.focus();schedule();
        };
        dock.append(choice,button(confirm,()=>done(true)),button(cancel,()=>done(false)));
        document.body.append(dock);dialog.close();
        const restore=pick(v=>{if(sheetRange(v))choice.value=v});
        if(!restore)done(false);
      },'scan'));
      form.append(row);return control;
    }
    const first=area(t('区域 1','Area 1'),selection.ranges?.[0]??selection.range),second=area(t('区域 2','Area 2'),selection.ranges?.[1]??'');
    const left=element('select'),right=element('select'),method=element('select');
    method.append(new Option(t('留空','Leave blank'),'skip'),new Option(t('采用首条','Use first'),'first'),new Option(t('采用末条','Use last'),'last'));
    const keys=element('div','sheet-local-body');keys.style.gridTemplateColumns='repeat(2,minmax(0,1fr))';
    for(const [index,control] of [left,right].entries()){
      const name=t('匹配列 ','Key ')+(index+1);control.setAttribute('aria-label',name);keys.append(field(name,control));
    }
    const common=input(t('同时匹配其他同名字段','Also match other common fields'),'','checkbox');
    const name=input(t('新工作表名','New sheet name'));
    const policy=t('区域 2 的重复键','Duplicate keys in area 2');method.setAttribute('aria-label',policy);
    const example=element('div','sheet-local-body');
    example.append(element('strong','',t('示例','Example')),element('span','',t('表 1 的编号为 K1、K2，表 2 的编号顺序相反，匹配后按表 1 的顺序补充数量。',
      'The second table lists K2 before K1. Units are added in the first table’s order.')));
    function table(rows:Value[][]){
      const grid=element('table','sheet-range-preview');
      for(const row of rows.slice(0,6)){
        const tr=grid.insertRow();
        for(const value of row.slice(0,6)){const c=tr.insertCell();c.textContent=c.title=stringValue(value)}
        if(row.length>6)tr.insertCell().textContent='…';
      }
      return grid;
    }
    example.append(table([['Key','Score','Units'],['K1',90,11],['K2',80,12]]));
    const guide=t('选区包含标题。按区域 1 的行顺序补充区域 2 的值，源表保持原样。支持输入 工作表名!A1:B5。',
      'Include headers. Append values in area 1 order without changing either source. You can enter Sheet1!A1:B5.');
    form.append(element('small','muted',guide),example,keys,field(common.placeholder,common),field(policy,method),field(name.placeholder,name),preview,status);
    footer.append(dismiss,submit);
    function resetKeys(){left.replaceChildren();right.replaceChildren()}
    function request():MatchRequest {
      const duplicates: MatchRequest['duplicates'] = method.value==='first'||method.value==='last' ? method.value : 'skip';
      return omitUndefined({first:first.value,second:second.value,left:left.value?Number(left.value):undefined,right:right.value?Number(right.value):undefined,
        common:common.checked,duplicates,name:name.value||undefined});
    }
    function show(plan:Plan){
      current=plan;
      name.value=plan.name;
      for(const [control,headers,index] of [[left,plan.leftFields,plan.left],[right,plan.rightFields,plan.right]] as const){
        control.replaceChildren(...headers.map((h,i)=>new Option(h.column+' · '+h.name,String(i))));
        control.value=String(index);
      }
      keys.hidden=false;example.hidden=true;submit.disabled=false;
      const rows=plan.values.length-1;
      preview.replaceChildren(element('strong','',t('已匹配 ','Matched ')+plan.matched+' / '+rows+
        ' · '+itemAt(plan.values, 0).length+t(' 列',' columns')),table(plan.values));
      status.textContent=plan.warnings.join(' · ');
    }
    function verify(){if(selected()?.sheet!==sheet)throw new Error(t('请返回原工作表','Return to the original worksheet'))}
    function schedule(){
      if(busy)return;
      const token=++tick;
      window.clearTimeout(timer);current=undefined;preview.replaceChildren();status.textContent='';
      submit.disabled=true;keys.hidden=!left.options.length;example.hidden=Boolean(second.value);
      if(!first.value.trim()||!second.value.trim())return;
      timer=window.setTimeout(async()=>{
        try{
          verify();const plan=await planSheetMatch(read,sheet,request(),t);
          if(token===tick)show(plan);
        }catch(error){if(token===tick)status.textContent=error instanceof Error?error.message:String(error)}
      },140);
    }
    async function apply(){
      if(busy||!current||submit.disabled)return;
      busy=true;form.inert=true;dismiss.disabled=true;submit.disabled=true;
      try{
        verify();const latest=await planSheetMatch(read,sheet,request(),t);
        verify();if(!dialog.open)return;
        if(JSON.stringify(latest)!==JSON.stringify(current)){
          show(latest);status.textContent=t('源表已变化，请再次核对结果。','Source changed. Review the updated result. ')+status.textContent;return;
        }
        await batch(latest.commands);close();
      }catch(error){status.textContent=error instanceof Error?error.message:String(error)}
      finally{busy=false;form.inert=false;dismiss.disabled=false;submit.disabled=false}
    }
    form.oninput=e=>{if(e.target===first||e.target===second)resetKeys();schedule()};
    dialog.oncancel=e=>{e.preventDefault();if(!busy)close()};
    dialog.append(element('h3','',label),form,footer);document.body.append(dialog);dialog.showModal();schedule();
  })};
}
