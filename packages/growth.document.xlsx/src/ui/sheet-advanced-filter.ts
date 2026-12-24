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
import type { SingleEdit, SheetTools } from './sheet-workbench.js';
import { sheetColumn,sheetLimits,sheetRange } from '@mokrew/document/sheet-layout';
import { button, element, input, icon } from '@mokrew/workbench/ui/elements';
import { optionalField, itemAt, object, records, type Fields } from '@mokrew/contracts/field-values';

import { gridPickButton } from './sheet-tool-controls.js';
import type { RangePicker } from './sheet-page-setup.js';

type Scalar=string|number|boolean|null;
type Point={row:number;column:number};
type Area={start:Point;end:Point};
type Options={
  tools:SheetTools;anchor:HTMLElement;sheetId:string;sheetName:string;reference:string;tableId:unknown;
  prior:SingleEdit[];pick:RangePicker;read:(request:Fields)=>Promise<Fields>;scalar:(cell:Fields)=>Scalar;
  verify:()=>void;batch:(commands:SingleEdit[])=>Promise<void>;
};
type Label=(zh:string,en:string)=>string;
type Draft={list:string;condition:string;out:string;unique:boolean;copy:boolean;expand:boolean};
const remembered=new WeakMap<SheetTools['app'],{document?:string;sheet:string;reference:string;condition:string;out:string}>();
const point=(p:Point)=>sheetColumn(p.column)+p.row;
const range=(a:Area)=>point(a.start)+(point(a.end)===point(a.start)?'':':'+point(a.end));
const width=(a:Area)=>a.end.column-a.start.column+1;
const height=(a:Area)=>a.end.row-a.start.row+1;
const overlaps=(a:Area,b:Area)=>a.start.row<=b.end.row&&a.end.row>=b.start.row&&a.start.column<=b.end.column&&a.end.column>=b.start.column;
const folded=(v:Scalar)=>String(v??'').toLocaleLowerCase('und');
const collator=new Intl.Collator('und',{sensitivity:'accent'});

function local(value:string,sheetName:string,t:Label):Area {
  const parsed=sheetRange(value);
  if(!parsed||parsed.sheet!==undefined&&folded(parsed.sheet)!==folded(sheetName))
    throw new Error(t('请选择当前工作表内的连续区域','Select a continuous range on this sheet'));
  return parsed;
}

function absolute(sheetName:string,ref:string) {
  if(!ref)return '';
  const sheet=/^[\p{L}_][\p{L}\p{N}_.]*$/u.test(sheetName)?sheetName:"'"+sheetName.replaceAll("'","''")+"'";
  return sheet+'!'+ref.replace(/([A-Z]+)(\d+)/gu,(_,column: string,row: string)=>'$'+column+'$'+row);
}

// The clipboard AST projection returns at most 500 cells per request, including empty cells.
async function matrix(options:Options,area:Area,t:Label,current:()=>boolean,destination=false) {
  const {read,sheetId,scalar}=options;
  if(width(area)*height(area)>100_000)throw new Error(t('区域超过 100,000 格，请缩小范围','Select at most 100,000 cells'));
  const rows=Array.from({length:height(area)},()=>Array<Scalar>(width(area)));
  const step=Math.max(1,Math.floor(500/width(area)));
  for(let row=area.start.row;row<=area.end.row;row+=step)for(let column=area.start.column;column<=area.end.column;column+=500){
    if(!current())throw new Error(t('筛选设置已更改','Filter settings have changed'));
    const page={start:{row,column},end:{row:Math.min(area.end.row,row+step-1),column:Math.min(area.end.column,column+499)}};
    const data=await read({view:'foreign-clipboard',sheet:sheetId,range:range(page)});
    const cells=records(object(data.content).cells);
    if(cells.length!==width(page)*height(page))throw new Error(t('读取区域不完整，请重试','Incomplete range. Try again.'));
    for(const cell of cells){
      if(destination){
        if(cell.formula||object(cell.content).kind!=='blank')throw new Error(t('目标区域已有数据。请另选位置，或允许覆盖。','Destination occupied. Move it or allow overwriting.'));
      }else{
        if(cell.unavailable)throw new Error(t('区域内有尚未计算的公式','The range contains unevaluated formulas'));
        itemAt(rows, Number(cell.row)-area.start.row)[Number(cell.column)-area.start.column]=scalar(cell);
      }
    }
  }
  return rows;
}

// Excel wildcards, including escaped * and ?. User strings never become regular expressions.
function pattern(value:string) {
  const parts=folded(value).match(/~[~*?]|./gsu)??[];
  return (candidate:string)=>{
    const text=Array.from(folded(candidate));
    let i=0,j=0,star=-1,backtrack=0;
    while(i<text.length){
      const token=parts[j];
      if(token==='*'){star=j++;backtrack=i}
      else if(token==='?'||token?.replace(/^~(?=.)/u,'')===text[i]){i++;j++}
      else if(star>=0){i=++backtrack;j=star+1}
      else return false;
    }
    return parts.slice(j).every(p=>p==='*');
  };
}

const operators:Record<string,string>={'=':'equal','<>':'notEqual','>':'greaterThan','<':'lessThan','>=':'greaterThanOrEqual','<=':'lessThanOrEqual'};
function criterion(columnId:number,condition:Scalar) {
  const [,op='',term='']=/^(<>|>=|<=|=|>|<)?(.*)$/su.exec(String(condition))??[];
  const value=!op&&typeof condition==='string'?term+'*':term;
  const number=value.trim()?Number(value):NaN;
  const wildcard=(!op||op==='='||op==='<>')&&/[*?~]/u.test(value)?pattern(value):undefined;
  const match=(v:Scalar)=>{
    if(wildcard)return wildcard(String(v??''))!==(op==='<>');
    if(Number.isFinite(number)&&typeof v!=='number')return false;
    const d=Number.isFinite(number)?Number(v)-number:collator.compare(String(v??''),value);
    return op==='<'?d<0:op==='>'?d>0:op==='<='?d<=0:op==='>='?d>=0:op==='<>'?d!==0:d===0;
  };
  return {columnId,condition:{operator:operators[op||'=']??'equal',value},match};
}

async function plan(options:Options,draft:Draft,t:Label,current:()=>boolean) {
  const {sheetId,sheetName,tableId,reference,prior}=options;
  const list=local(draft.list,sheetName,t),test=draft.condition?local(draft.condition,sheetName,t):undefined;
  if(height(list)<2||test&&height(test)<2)throw new Error(t('区域应包含标题和数据','Include headers and data'));
  if(!draft.copy&&tableId&&range(list)!==reference)throw new Error(t('就地筛选需保留表格的完整范围','Use the full table for in-place filtering'));
  const [header,...rows]=await matrix(options,list,t,current);
  const [names,...criteria]=test?await matrix(options,test,t,current):[[]];
  if(!names || !header)throw new Error(t('区域应包含标题和数据','Include headers and data'));
  const indexes=names.map(h=>header.findIndex(name=>folded(name)===folded(h)&&folded(h)!==''));
  if(indexes.includes(-1))throw new Error(t('条件标题与列表列名不匹配','A criteria header does not match the list'));
  const alternatives=criteria.map(line=>line.flatMap((v,i)=>v===null||v===''?[]:[criterion(itemAt(indexes, i),v)]));
  const seen=new Set<string>();
  const selected=rows.map(row=>{
    if(alternatives.length&&!alternatives.some(line=>line.every(rule=>rule.match(row[rule.columnId]??null))))return false;
    if(!draft.unique)return true;
    const id=JSON.stringify(row.map(v=>typeof v==='string'?folded(v):v));
    if(seen.has(id))return false;
    seen.add(id);
    return true;
  });
  const offsets=[0,...selected.flatMap((keep,i)=>keep?[i+1]:[])];
  const result={list:range(list),condition:test?range(test):'',total:rows.length,count:offsets.length-1,out:''};
  const commands:SingleEdit[]=[];
  if(draft.copy){
    if(!draft.out)throw new Error(t('请选择复制位置','Choose a copy destination'));
    const target=local(draft.out,sheetName,t),{start}=target;
    const output={start,end:{row:start.row+result.count,column:start.column+width(list)-1}};
    if(output.end.column>sheetLimits.columns||output.end.row>sheetLimits.rows)throw new Error(t('目标超出工作表范围','Destination exceeds worksheet limits'));
    if(overlaps(output,list)||test&&overlaps(output,test))throw new Error(t('目标不能覆盖列表或条件区域','Destination overlaps the list or criteria'));
    if(!draft.expand){
      if(width(target)*height(target)>1&&(width(output)>width(target)||height(output)>height(target)))
        throw new Error(t('目标区域过小，请扩大区域','Choose a larger destination'));
      await matrix(options,output,t,current,true);
    }
    // Keep cached values and physical cell formats, without relocating formulas or copying table rules.
    for(let i=0;i<offsets.length;){
      const first=i++;
      while(i<offsets.length&&offsets[i]===itemAt(offsets, i-1)+1)i++;
      const block={start:{...list.start,row:list.start.row+itemAt(offsets, first)},end:{...list.end,row:list.start.row+itemAt(offsets, i-1)}};
      for(const paste of ['values','formats'] as const)commands.push({kind:'sheet.copyRange',sourceSheetId:sheetId,destinationSheetId:sheetId,
        range:range(block),destinationCell:point({column:start.column,row:start.row+first}),paste});
    }
    if(commands.length>1000)throw new Error(t('筛选结果过于分散，请缩小列表区域','Too many separate results. Narrow the list.'));
    return {...result,out:range(target),commands};
  }

  // Preserve the actual comparison so Reapply remains live after edits. For a compound
  // predicate only fall back to a value set if it selects exactly the same rows.
  const filters=alternatives.flat();
  const column=filters[0]?.columnId;
  const command={kind:'sheet.setAutoFilterColumn' as const,sheetId,reference:result.list,...(typeof tableId==='string'?{tableId}:{})};
  if(!draft.unique&&column!==undefined&&filters.length<=2&&filters.every(f=>f.columnId===column)&&alternatives.every(line=>line.length)){
    commands.push({...command,columnId:column,criteria:{kind:'custom',conditions:filters.map(f=>f.condition),and:alternatives.length===1&&filters.length===2}});
  }else if(result.count!==result.total){
    const keep=rows.filter((_,i)=>selected[i]);
    const columnId=[...new Set([...indexes,...header.map((_,i)=>i)])].find(i=>{
      const values=new Set(keep.map(row=>folded(row[i]??null)));
      return rows.every((row,n)=>values.has(folded(row[i]??null))===selected[n]);
    });
    if(columnId===undefined||!keep.length)throw new Error(t('该结果无法用单列筛选表示，请使用复制模式','Use copy mode for this result'));
    const values=[...new Set(keep.map(row=>String(row[columnId]??'')))];
    commands.push({...command,columnId,criteria:{kind:'values',dateGroups:[],values:values.filter(Boolean),blank:values.includes('')}});
  }
  return {...result,commands:[...prior,...commands]};
}

export function openAdvancedFilter(options:Options) {
  const {tools,anchor,sheetId,sheetName,reference,pick}=options;
  const app=tools.app,t:Label=(zh,en)=>tools.label([zh,en]);
  const documentId=app.activeEditorFile()?.resource;
  const previous=remembered.get(app);
  const same=previous&&previous.document===documentId&&previous.sheet===sheetId&&previous.reference===reference;
  const panel=element('form','menu sheet-advanced-filter');
  const title=t('高级筛选','Advanced filter');
  const dialog=element('dialog');
  dialog.setAttribute('aria-label',title);
  const styled=<T extends HTMLElement>(node:T,css:string)=>{node.style.cssText=css;return node};
  const size=app.language.startsWith('zh')?266:338;
  styled(dialog,'padding:0;border:0;max-width:calc(100vw - 12px);max-height:calc(100vh - 12px);background:transparent;overflow:visible;margin:max(6px,45vh - 170px) auto auto');
  styled(panel,'position:relative;width:'+size+'px;max-height:calc(100vh - 12px);padding:0;gap:0;border-radius:15px;font-size:13px;line-height:18px;color:var(--text);box-shadow:0 12px 30px #0003,0 1px 5px #0002');
  const bar=styled(element('div','',''),'display:flex;align-items:center;justify-content:center;min-height:29px;background:var(--chrome);border-bottom:1px solid var(--line);font-weight:600');
  const close=styled(button(t('关闭','Close'),()=>cancel.click()),'position:absolute;left:10px;width:12px;height:12px;padding:0;background:#ff6059;box-shadow:20px 0 #cccccc,40px 0 #cccccc');
  close.textContent='';
  bar.append(close,title);
  const body=styled(element('div'),'display:flex;flex-direction:column;padding:14px 16px 16px;gap:0;flex:none');
  const option=(type:'radio'|'checkbox',name:string,caption:string,checked=false)=>{
    const line=styled(element('label'),'display:flex;align-items:center;gap:5px;min-height:24px;letter-spacing:-.25px');
    const control=styled(input(caption,'',type),'accent-color:#286aec;margin:0;width:14px;height:14px;flex:none;padding:0');
    control.name=type==='radio'?'mode':name;
    control.value=name;
    control.checked=checked;
    line.append(control,caption);
    body.append(line);
    return control;
  };
  body.append(styled(element('strong','',t('方式','Action')),'margin-bottom:2px'));
  const place=option('radio','place',t('在原有区域显示筛选结果(F)','Filter the list, in-place (F)'),true);
  const copy=option('radio','copy',t('将筛选结果复制到其它位置(O)','Copy to another location (O)'));
  const workspace=anchor.closest('.document-ribbon')?.parentElement?.querySelector('.office-workspace');
  const outline=styled(element('div'),'position:fixed;z-index:-1;pointer-events:none;border:2px dashed #00a368');
  outline.hidden=true;
  dialog.append(outline);
  const mark=(value:string)=>{
    outline.hidden=true;
    const area=sheetRange(value);
    if(!area||area.sheet&&folded(area.sheet)!==folded(sheetName))return;
    const box=(ref:string)=>workspace?.querySelector('.worksheet-grid:not([hidden]) td[data-cell="'+ref+'"]')?.getBoundingClientRect();
    const a=box(point(area.start)),b=box(point(area.end));
    if(!a||!b)return;
    Object.assign(outline.style,{left:a.left+'px',top:a.top+'px',width:b.right-a.left+'px',height:b.bottom-a.top+'px'});
    outline.hidden=false;
  };
  const fields=styled(element('div'),'display:grid;gap:8px;margin:14px 0 10px');
  body.append(fields);
  // Dragging in the grid dismisses ordinary workbench popups. Keep the dialog
  // mounted while its native modal state is suspended for the local picker.
  const pickOnSheet:RangePicker=change=>{
    const restore=pick(change);
    if(!restore)return;
    dialog.close();
    return ()=>{restore();if(dialog.isConnected)dialog.showModal()};
  };
  const field=(name:string,label:string,caption:string,ref:string)=>{
    const row=styled(element('div'),'display:grid;grid-template-columns:'+(size===266?78:122)+'px minmax(0,1fr);align-items:center;position:relative');
    const entry=styled(input('',absolute(sheetName,ref)),'width:100%;height:28px;padding:3px 25px 3px 6px;font-size:13px;letter-spacing:-.2px');
    entry.setAttribute('aria-label',label);
    entry.name=name;
    entry.autocomplete='off';
    entry.spellcheck=false;
    const select=styled(gridPickButton(app,panel,entry,pickOnSheet),'position:absolute;right:2px;top:2px;width:23px;height:24px;min-height:0');
    select.setAttribute('aria-label',t('选择','Select ')+label);
    const pointer=icon('mouse-pointer-2');
    Object.assign(pointer.style,{position:'absolute',right:'1px',bottom:'0',inlineSize:'11px',blockSize:'11px',background:'var(--text)'});
    select.replaceChildren(icon('grid-2x2'),pointer);
    entry.addEventListener('focus',()=>{entry.style.outline='1px solid #286aec';mark(entry.value)});
    entry.addEventListener('blur',()=>{entry.style.outline='';outline.hidden=true});
    entry.addEventListener('input',()=>mark(entry.value));
    entry.addEventListener('change',()=>{
      try{if(entry.value.trim())entry.value=absolute(sheetName,range(local(entry.value,sheetName,t)))}catch{/* Validate on preview and submit. */}
    });
    const captionNode=styled(element('label','',caption),'cursor:text');
    captionNode.addEventListener('click',()=>entry.focus());
    row.append(captionNode,entry,select);
    fields.append(row);
    return {entry,select,row};
  };
  const list=field('list',t('列表区域','List range'),t('列表区域(L)','List range (L)'),reference);
  const condition=field('condition',t('条件区域','Criteria range'),t('条件区域(C)','Criteria range (C)'),same?previous.condition:'');
  const out=field('out',t('复制到','Copy to'),t('复制到(T)','Copy to (T)'),same?previous.out:'');
  const expand=option('checkbox','expand',t('扩展结果区域，可能覆盖原有数据(V)','Extend output and allow overwriting (V)'));
  const unique=option('checkbox','unique',t('选择不重复的记录(R)','Unique records only (R)'));
  const footer=styled(element('div'),'display:flex;align-items:center;gap:8px;margin-top:14px');
  const preview=styled(element('output'),'margin-right:auto;color:var(--muted);font-variant-numeric:tabular-nums;font-size:12px;white-space:nowrap');
  preview.setAttribute('aria-live','polite');
  const error=styled(element('div','danger'),'overflow-wrap:anywhere');
  error.setAttribute('role','alert');
  const cancel=styled(button(t('取消','Cancel'),()=>{dismiss();anchor.focus()},undefined,'flat-button'),'min-width:72px;min-height:28px;padding:3px 8px;font-weight:400');
  const ok=styled(button(t('确定','OK'),()=>{},undefined,'primary-button'),'min-width:72px;min-height:28px;padding:3px 8px;font-weight:400;background:#2269ed;color:#fff');
  ok.type='submit';
  footer.append(preview,cancel,ok);
  body.append(error,footer);
  panel.append(bar,body);
  const values=():Draft=>({list:list.entry.value.trim(),condition:condition.entry.value.trim(),out:out.entry.value.trim(),
    copy:copy.checked,unique:unique.checked,expand:expand.checked});
  let sequence=0,timer=0;
  const showError=(e:unknown)=>{error.textContent=e instanceof Error?e.message:String(e)};
  const refresh=()=>{
    out.entry.disabled=out.select.disabled=expand.disabled=!copy.checked;
    out.row.style.opacity=copy.checked?'1':'.45';
    if(expand.parentElement)expand.parentElement.style.opacity=out.row.style.opacity;
    const id=++sequence;
    const current=()=>id===sequence&&panel.isConnected;
    clearTimeout(timer);
    error.textContent=preview.textContent=preview.title='';
    timer=window.setTimeout(async()=>{
      try{
        const draft=values();
        if(draft.copy&&!draft.out)return;
        const result=await plan(options,draft,t,current);
        if(!current())return;
        preview.textContent=result.count+' / '+result.total;
        preview.title=t('匹配记录 / 总记录','Matches / total records');
      }catch(e){if(current())showError(e)}
    },180);
  };
  panel.addEventListener('input',refresh);
  panel.addEventListener('change',refresh);
  panel.addEventListener('keydown',event=>{
    if(!event.altKey||event.ctrlKey||event.metaKey)return;
    const controls:Record<string,HTMLInputElement>={f:place,o:copy,l:list.entry,c:condition.entry,t:out.entry,v:expand,r:unique};
    const next=controls[event.key.toLowerCase()];
    if(!next||next.disabled)return;
    event.preventDefault();
    next.focus();
    if(next.type==='text')next.select();else next.click();
  });
  panel.addEventListener('submit',event=>{
    event.preventDefault();
    if(ok.disabled)return;
    ok.disabled=true;
    clearTimeout(timer);
    const id=++sequence,current=()=>id===sequence&&panel.isConnected;
    const draft=values();
    app.act(async()=>{
      try{
        const result=await plan(options,draft,t,current);
        if(!current())return;
        if(app.activeEditorFile()?.resource!==documentId)throw new Error(t('当前工作簿已变更','The workbook has changed'));
        options.verify();
        await options.batch(result.commands);
        remembered.set(app,{...optionalField('document', documentId),sheet:sheetId,reference:result.list,condition:result.condition,out:result.out||(same?previous.out:'')});
        dismiss();
      }catch(e){if(current())showError(e)}
      finally{ok.disabled=false}
    });
  });
  const dismiss=()=>{
    sequence++;clearTimeout(timer);
    dialog.close();dialog.remove();
  };
  dialog.addEventListener('cancel',dismiss);
  dialog.append(panel);
  app.popups.closeAll();
  document.body.append(dialog);
  dialog.showModal();
  list.entry.focus();
  refresh();
}
