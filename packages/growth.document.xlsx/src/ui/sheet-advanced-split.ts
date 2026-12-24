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
import type { RangePicker } from './sheet-page-setup.js';
import type { SheetSelection } from './sheet-workbench.js';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import { sheetAddress, sheetColumn, sheetLimits, sheetRange } from '@mokrew/document/sheet-layout';
import { button, element, field, input, type MenuAction } from '@mokrew/workbench/ui/elements';
import { itemAt, object, records, stringValue, type Fields } from '@mokrew/contracts/field-values';

type Read=(request:Fields)=>Promise<Fields>;
type Label=(zh:string,en:string)=>string;
type Point={column:number;row:number};
type Cell={value:string;formula:string;occupied:boolean};
type SplitRequest={range:string;target?:string;mode:'fixed'|'delimiter'|'type';width?:number;delimiters?:string[]};
type Part={value:string;kind?:string};
type SplitRow={source:string;text:string;parts:Part[];range:string;occupied:string[]};
const ref=({row,column}:Point)=>sheetColumn(column)+row;
const address=(a:Point,b:Point)=>ref(a)===ref(b)?ref(a):ref(a)+':'+ref(b);
const segmenter=new Intl.Segmenter(undefined,{granularity:'grapheme'});

function typeOf(s:string,t:Label) {
  if(/^\s+$/u.test(s))return t('空格','Space');
  if(/^\p{Decimal_Number}/u.test(s))return t('数字','Number');
  if(/^\p{Script=Latin}/u.test(s))return t('英文','Latin');
  if(/^\p{Script=Han}/u.test(s))return t('中文','Chinese');
  return t('符号','Symbol');
}

function splitter(request:SplitRequest,t:Label):(value:string)=>Part[] {
  if(request.mode==='fixed'){
    const width=request.width??1;
    if(!Number.isInteger(width)||width<1||width>32767)throw new Error(t('请输入 1 到 32767 的整数','Enter a width from 1 to 32,767'));
    return value=>{
      const parts:Part[]=[];
      let count=0;
      for(const {segment} of segmenter.segment(value)) {
        if(/^\s+$/u.test(segment))continue;
        if(count++%width===0)parts.push({value:''});
        itemAt(parts,parts.length-1).value+=segment;
      }
      return parts;
    };
  }
  if(request.mode==='delimiter'){
    const separators=[...new Set(request.delimiters?.filter(Boolean))].sort((a,b)=>b.length-a.length);
    if(!separators.length)throw new Error(t('请至少输入一个分隔符','Enter at least one separator'));
    // Match literal strings, including punctuation that would be special in a regular expression.
    return value=>{
      const parts:Part[]=[];
      let start=0;
      for(let i=0;i<value.length;) {
        const delimiter=separators.find(token=>value.startsWith(token,i));
        if(!delimiter){i++;continue}
        parts.push({value:value.slice(start,i)});i+=delimiter.length;start=i;
      }
      parts.push({value:value.slice(start)});
      return parts;
    };
  }
  return value=>{
    const parts:Part[]=[];
    for(const {segment} of segmenter.segment(value)) {
      const kind=typeOf(segment,t);
      if(parts.at(-1)?.kind!==kind)parts.push({value:'',kind});
      itemAt(parts,parts.length-1).value+=segment;
    }
    return parts;
  };
}

// The AST transfer view pages up to 500 cells. Read only bounded portions and check completeness.
async function readCells(read:Read,sheet:string,first:Point,last:Point,t:Label) {
  const width=last.column-first.column+1;
  const rows:Cell[][]=Array.from({length:last.row-first.row+1},()=>[]);
  const step=Math.max(1,Math.floor(500/width));
  for(let row=first.row;row<=last.row;row+=step)for(let column=first.column;column<=last.column;column+=500){
    const end={row:Math.min(last.row,row+step-1),column:Math.min(last.column,column+499)};
    const range=address({row,column},end);
    const cells=records(object((await read({view:'foreign-clipboard',sheet,range})).content).cells);
    if(cells.length!==(end.column-column+1)*(end.row-row+1))throw new Error(t('未能完整读取区域 ','Incomplete range ')+range);
    for(const cell of cells) {
      if(cell.unavailable)throw new Error(sheetColumn(Number(cell.column))+cell.row+t(' 的公式尚未计算',' has a pending formula'));
      const content=object(cell.content);
      itemAt(rows, Number(cell.row)-first.row).push({
        value:stringValue(object(content.value).text??cell.display??content.value),
        formula:stringValue(cell.formula),occupied:content.kind!=='blank'||!!cell.formula,
      });
    }
  }
  return rows;
}

export async function planAdvancedSplit(read:Read,sheet:string,request:SplitRequest,t:Label){
  const area=sheetRange(request.range);
  if(!area||area.sheet||area.start.column!==area.end.column)
    throw new Error(t('只能选择单列，请重新选择','Select a single column'));
  const split=splitter(request,t);
  const {start,end}=area;
  const target=request.target===undefined?start:sheetAddress(request.target);
  if(!target)throw new Error(t('请选择输出首格','Select one output cell'));
  if(end.row-start.row>=50000)throw new Error(t('每次最多处理 50000 行','Process at most 50,000 rows per operation'));
  const source=await readCells(read,sheet,start,end,t);
  const rows:SplitRow[]=[];
  let width=0,writes=0;
  for(const [index,row] of source.entries()){
    const text=itemAt(row, 0).value;
    const parts=text?split(text):[];
    const first={row:target.row+index,column:target.column};
    const last={row:first.row,column:first.column+parts.length-1};
    if(parts.length&&(last.column>sheetLimits.columns||last.row>sheetLimits.rows))
      throw new Error(t('分列结果超出工作表边界','Split results exceed worksheet limits'));
    width=Math.max(width,parts.length);writes+=parts.length;
    rows.push({source:sheetColumn(start.column)+(start.row+index),text,parts,range:parts.length?address(first,last):'',occupied:[]});
  }
  if(!writes)throw new Error(t('没有可分列的内容','There are no values to split'));
  const last={row:target.row+rows.length-1,column:target.column+width-1};
  if(last.row>sheetLimits.rows)throw new Error(t('分列结果超出工作表边界','Split results exceed worksheet limits'));
  if(width*rows.length>50000)throw new Error(t('输出范围超过 50000 格，请分次处理','Limit the output area to 50,000 cells per operation'));
  const existing=await readCells(read,sheet,target,last,t);
  const commands:Fields[]=[],previous:Cell[]=[];
  let occupied=0;
  // Ragged rows must not clear unrelated cells at the right edge of the bounding box.
  for(let i=0;i<rows.length;){
    const n=itemAt(rows, i).parts.length;
    if(!n){i++;continue}
    const first={row:target.row+i,column:target.column},values:string[][]=[];
    while(i<rows.length&&itemAt(rows, i).parts.length===n){
      const row=itemAt(rows, i);
      values.push(row.parts.map(part=>part.value));
      for(let j=0;j<n;j++){
        const cell=itemAt(itemAt(existing, i), j),location=sheetColumn(target.column+j)+(target.row+i);
        if(cell.occupied&&(location!==row.source||cell.formula)) {
          row.occupied.push(location);occupied++;previous.push(cell);
        }
      }
      i++;
    }
    commands.push({kind:'sheet.setRange',sheet,startCell:ref(first),values});
  }
  if(commands.length>1000)throw new Error(t('不等宽的输出行组超过 1000，请缩小选区','Reduce the range to 1,000 contiguous groups of equal width'));
  return {commands,rows,occupied,previous,writes,range:address(target,last)};
}
type Plan=Awaited<ReturnType<typeof planAdvancedSplit>>;

export function sheetAdvancedSplit(tools:OfficeTools,selected:()=>SheetSelection|undefined,read:Read,batch:(commands:Fields[])=>Promise<void>,pick?:RangePicker):MenuAction {
  const t:Label=(zh,en)=>tools.label([zh,en]);
  const label=t('高级分列','Advanced text to columns');
  return {label,run:()=>tools.app.act(async()=>{
    const selection=selected(),bounds=selection&&sheetRange(selection.range);
    if(!selection||!bounds||bounds.start.column!==bounds.end.column||(selection.ranges?.length??1)!==1)
      throw new Error(t('只能选择单列，请重新选择','Select a single column'));
    const sheet=selection.sheet;
    const dialog=element('dialog','sheet-settings sheet-advanced-split');
    dialog.setAttribute('aria-label',label);
    dialog.style.inlineSize='min(514px,94vw)';
    const form=element('div','sheet-local-body sheet-range-fields');
    const actions=element('div','sheet-settings-actions');
    const status=element('div','muted');status.setAttribute('role','status');
    const preview=element('div','sheet-local-body');
    const review=input(t('确认覆盖已有内容','Allow replacing existing values'),'','checkbox');
    const warning=field(review.placeholder,review);
    const cancel=t('取消','Cancel'),confirm=t('确定','OK');
    let generation=0,busy=false,timer=0,page=0,current:Plan|undefined;
    const close=()=>{generation++;window.clearTimeout(timer);dialog.close();dialog.remove()};
    const dismiss=button(cancel,close);
    const submit=button(confirm,()=>void apply(),undefined,'primary-button');
    const inline=()=>{
      const row=element('div','sheet-settings-actions');
      row.style.justifyContent='start';row.style.alignItems='center';row.style.margin='0';return row;
    };
    function chooseRange(name:string,source:string,one:boolean) {
      const control=input(name,source),line=inline();
      control.style.flex='1';
      line.append(element('span','',name),control);
      if(pick)line.append(button(t('从网格选择','Pick from grid')+' · '+name,()=>{
        const dock=element('div','sheet-setup-picker'),value=input(name,source);
        value.readOnly=true;value.value=control.value;value.style.minInlineSize='0';dock.style.maxInlineSize='calc(100vw - 28px)';
        const done=(accept:boolean)=>{
          restore?.();dock.remove();dialog.showModal();
          if(accept)control.value=value.value;
          control.focus();schedule();
        };
        dock.append(value,button(confirm,()=>done(true)),button(cancel,()=>done(false)));
        document.body.append(dock);dialog.close();
        const restore=pick(raw=>{
          const area=sheetRange(raw);
          if(area)value.value=one?ref(area.start):address(area.start,area.end);
        });
        if(!restore)done(false);
      },'scan'));
      form.append(line);
      return control;
    }
    const source=chooseRange(t('源区域','Source'),selection.range,false);
    const target=chooseRange(t('输出首格','Output cell'),ref(bounds.start),true);
    form.append(element('strong','',t('分割规则','Split rule')));
    function rule(name:string,checked=false) {
      const row=inline(),label=element('label'),radio=input(name,'','radio');
      radio.name='split-rule';radio.checked=checked;label.append(radio,' '+name);row.append(label);form.append(row);
      return {row,radio};
    }
    const fixed=rule(t('固定','Every'),true),width=input(t('字符数','Characters'),'1','number');
    width.style.width='68px';width.min='1';width.max='32767';
    function adjust(delta:number){
      fixed.radio.checked=true;width.value=String(Math.max(1,Math.min(32767,(Number(width.value)||1)+delta)));schedule();
    }
    const minus=button(t('减少字符数','Decrease width'),()=>adjust(-1)),plus=button(t('增加字符数','Increase width'),()=>adjust(1));
    minus.textContent='−';plus.textContent='+';
    fixed.row.append(minus,width,plus,element('span','',t('个字符为一段，忽略空白','characters, excluding spaces')));
    const delimiter=rule(t('遇到','Split at'));
    const separators=Array.from({length:6},(_,i)=>{
      const control=input(t('分隔符 ','Separator ')+(i+1),i?'':',');
      control.placeholder='';control.style.width='34px';control.maxLength=16;
      control.onfocus=()=>{if(!delimiter.radio.checked){delimiter.radio.checked=true;schedule()}};
      delimiter.row.append(control);
      return control;
    });
    delimiter.row.append(element('span','',t('就分割','')));
    width.onfocus=()=>{if(!fixed.radio.checked){fixed.radio.checked=true;schedule()}};
    const typed=rule(t('按字符类型分割（空格、数字、符号、英文、中文）','Group by type (spaces, digits, symbols, Latin, Chinese)'));
    function request():SplitRequest {
      return {range:source.value,target:target.value,mode:typed.radio.checked?'type':delimiter.radio.checked?'delimiter':'fixed',
        width:Number(width.value),delimiters:separators.map(c=>c.value)};
    }
    function render(plan:Plan) {
      current=plan;
      const pages=Math.ceil(plan.rows.length/6);
      preview.replaceChildren();
      const heading=inline();
      heading.append(element('strong','',t('输出范围 ','Output area ')+plan.range),element('span','',plan.writes+t(' 格',' cells')));
      if(pages>1){
        const prev=button(t('上一页','Previous'),()=>{page--;render(plan)}),next=button(t('下一页','Next'),()=>{page++;render(plan)});
        prev.disabled=page===0;next.disabled=page===pages-1;heading.append(prev,(page+1)+' / '+pages,next);
      }
      preview.append(heading);
      for(const row of plan.rows.slice(page*6,page*6+6)){
        const entry=element('div');
        entry.style.overflowWrap='anywhere';
        entry.append(element('strong','',row.source+' → '+(row.range||t('跳过','Skip'))+'  '));
        row.parts.forEach(({kind,value},i)=>{
          const display=value.replace(/\s/gu,'␣')||t('空值','Empty');
          if(i)entry.append('  │  ');
          entry.append((kind?kind+' · ':'')+display);
        });
        if(row.occupied.length)entry.append(element('div','muted',t('将覆盖 ','Replace ')+row.occupied.join('、')));
        preview.append(entry);
      }
      status.textContent=plan.occupied?t('将覆盖已有内容的单元格 ','Occupied cells to replace ')+plan.occupied:
        t('输出范围内的其他单元格保持不变。','Cells outside the indicated row spans stay unchanged.');
      warning.hidden=!plan.occupied;submit.disabled=Boolean(plan.occupied&&!review.checked);
    }
    function verifySheet(){
      if(selected()?.sheet!==sheet)throw new Error(t('请返回原工作表重试','Return to the original sheet'));
    }
    function schedule(){
      if(busy)return;
      const token=++generation;
      current=undefined;preview.replaceChildren();status.textContent='';page=0;
      submit.disabled=true;review.checked=false;warning.hidden=true;window.clearTimeout(timer);
      timer=window.setTimeout(async()=>{
        try{
          verifySheet();
          const plan=await planAdvancedSplit(read,sheet,request(),t);
          if(token===generation)render(plan);
        }catch(error){if(token===generation)status.textContent=error instanceof Error?error.message:String(error)}
      },120);
    }
    async function apply(){
      if(busy||submit.disabled||!current)return;
      busy=true;form.inert=true;dismiss.disabled=true;submit.disabled=true;
      try{
        verifySheet();
        const latest=await planAdvancedSplit(read,sheet,request(),t);
        verifySheet();
        if(!dialog.open)return;
        if(JSON.stringify(current)!==JSON.stringify(latest)){
          review.checked=false;page=0;render(latest);
          status.textContent=t('区域已变化，请重新核对预览。','Values changed. Review the updated preview.');
          return;
        }
        await batch(latest.commands);
        close();
      }catch(error){status.textContent=error instanceof Error?error.message:String(error)}
      finally{form.inert=false;busy=false;dismiss.disabled=false;submit.disabled=Boolean(current.occupied&&!review.checked)}
    }
    actions.append(dismiss,submit);
    form.append(preview,status,warning);
    form.addEventListener('input',event=>{
      if(event.target===review)submit.disabled=Boolean(current?.occupied&&!review.checked);
      else schedule();
    });
    dialog.append(element('h3','',label),form,actions);
    dialog.oncancel=event=>{event.preventDefault();if(!busy)close()};
    document.body.append(dialog);dialog.showModal();schedule();
  })};
}
