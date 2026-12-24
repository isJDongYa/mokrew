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
import {sheetColumn,sheetRange} from '@mokrew/document/sheet-layout';
import { button, element, icon, input } from '@mokrew/workbench/ui/elements';
import { itemAt, stringValue, type Fields } from '@mokrew/contracts/field-values';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import type {RangePicker} from './sheet-page-setup.js';
import {defaultFields,fieldTitle,lookupTables,planEntry,type LookupTable,type Mode,type Pair} from './sheet-lookup-plan.js';

type Label=(zh:string,en:string)=>string;

// The two illustrations explain the ranges and the direction of the mapping.
// They contain no workbook data. The preview tab shows only current AST values.
function illustration(t:Label,fields:boolean) {
  const box=element('div','sheet-lookup-guide');
  const source=t('数据源表','Source'),target=t('待填写表','Destination');
  const headings=[t('班级','Class'),t('姓名','Name'),t('综合','Rating'),t('分数','Score'),t('等级','Grade')];
  const names=[t('张三','Maya'),t('李四','Ian'),t('王五','Jay'),t('赵六','Erin'),t('孙七','Lucy')];
  const lines=[headings,...names.map((name,i)=>[String(i+1)+t('班',''),name,i?t('良','Good'):t('优','Great'),String([100,90,80,80,80][i]),itemAt('ABCCC', i)])];
  if(!fields)box.append(element('strong','',t('从【数据源表】查找数据填写到【待填写表】','Look up data in the source table and fill the destination table.')));
  else{
    const labels=element('div','sheet-lookup-legend');
    labels.append(element('span','',t('查找依据','Match on')),element('span','',t('填写数据','Fill in')));
    box.append(labels);
  }
  const samples=element('div','sheet-lookup-illustrations');
  for(const isOutput of [false,true]){
    const table=element('table');
    const cols=fields?isOutput?[1,3,4]:[1,2,3,4]:isOutput?[0,1,3,4]:[0,1,2,3,4];
    table.createCaption().textContent=isOutput?target:source;
    const rows=fields?isOutput?[0,1,3]:[0,1,2,3]:isOutput?[0,1,4,5]:[0,1,2,3,4,5];
    for(const row of rows){
      const tr=table.insertRow();
      for(const i of cols){
        const cell=tr.insertCell();
        if(!isOutput||!row||i<3)cell.textContent=itemAt(itemAt(lines, row), i);
        if(fields&&i===1)cell.className='match';
        if(fields&&i>2)cell.className='fill';
      }
    }
    const frame=element('div');
    frame.append(table);samples.append(frame);
  }
  box.append(samples);
  return box;
}

function absolute(name:string,ref:string) {
  const area=sheetRange(ref);
  if(!area)return ref;
  const sheet=area.sheet??name;
  const prefix=/^[\p{L}_][\p{L}\d_.]*$/u.test(sheet)?sheet:"'"+sheet.replaceAll("'","''")+"'";
  const cell=({column,row}:typeof area.start)=>'$'+sheetColumn(column)+'$'+row;
  return '='+prefix+'!'+cell(area.start)+':'+cell(area.end);
}

export function openLookupEntry(tools:OfficeTools,sheetId:string,sheets:Fields[],pick:RangePicker,read:(fields:Fields)=>Promise<Fields>){
  const {app}=tools;
  const t:Label=(zh,en)=>tools.label([zh,en]);
  const current=stringValue(sheets.find(s=>s.id===sheetId)?.name);
  const title=t('查找录入','Lookup and fill'),ok=t('确定','OK'),cancel=t('取消','Cancel');
  const dialog=element('dialog','sheet-settings sheet-lookup');
  dialog.setAttribute('aria-label',title);
  const head=element('div','sheet-lookup-head');
  const steps=element('div','sheet-lookup-steps');
  const region=element('div','sheet-lookup-region');
  const feedback=element('div','sheet-lookup-status');
  feedback.setAttribute('role','status');
  const actions=element('div','sheet-lookup-actions');
  let busy=false;
  const close=()=>{if(!busy){dialog.close();dialog.remove()}};
  const exit=button(cancel,close,'x');
  head.append(exit,element('strong','',title));
  const allSteps=[t('01 选择数据区域','01 Select data ranges'),t('02 选择查找字段及录入字段','02 Choose key and output fields')].map(value=>element('strong','',value));
  steps.append(itemAt(allSteps, 0),icon('chevrons-right'),itemAt(allSteps, 1));
  const next=t('下一步','Next'),apply=t('开始录入','Fill matches');
  const back=button(t('上一步','Back'),()=>showRanges());
  const submit=button(next,()=>void run(),undefined,'primary-button');
  actions.append(back,submit);
  dialog.append(head,steps,region,feedback,actions);
  dialog.oncancel=event=>{event.preventDefault();close()};

  function collapse(name:string,field:HTMLInputElement){
    const dock=element('div','sheet-setup-picker sheet-lookup-picker');
    const value=input(name,field.value);
    const stop=pick(ref=>{value.value=absolute(current,ref)});
    if(!stop)return;
    const abort=new AbortController();
    function done(accept:boolean) {
      abort.abort();dock.remove();stop?.();
      if(!dialog.isConnected)return;
      if(accept)field.value=absolute(current,value.value);
      dialog.showModal();field.focus();
    }
    const bar=element('div','sheet-lookup-head');
    bar.append(element('strong','',title),button(cancel,()=>done(false),'x'));
    const row=element('div','sheet-lookup-reference');
    row.append(value,button(ok,()=>done(true),'scan'));
    dock.append(bar,element('strong','',name),row);
    window.addEventListener('keydown',event=>{
      if(event.isComposing||!['Escape','Enter'].includes(event.key))return;
      event.preventDefault();event.stopImmediatePropagation();done(event.key==='Enter');
    },{capture:true,signal:abort.signal});
    dialog.close();document.body.append(dock);
  }
  function reference(name:string,placeholder:string){
    const field=input(placeholder);
    field.ariaLabel=name;
    const box=element('div','sheet-lookup-area');
    const row=element('div','sheet-lookup-reference');
    const label=element('strong','',name);
    const selector=element('select');
    selector.ariaLabel=name+t('工作表',' worksheet');
    selector.add(new Option(t('选择工作表','Worksheet'),''));itemAt(selector.options, 0).disabled=true;
    for(const s of sheets)selector.add(new Option(stringValue(s.name),stringValue(s.name)));
    selector.onchange=()=>{
      const area=sheetRange(field.value);
      const sheet=selector.value;
      field.value=area?absolute(sheet,field.value.slice(field.value.lastIndexOf('!')+1)):
        "='"+sheet.replaceAll("'","''")+"'!";
      selector.selectedIndex=0;field.focus();
    };
    const bar=element('div','sheet-lookup-label');
    bar.append(label,selector);
    field.onchange=()=>{field.value=absolute(current,field.value)};
    row.append(field,button(t('从工作表选择','Select on sheet')+' · '+name,()=>collapse(name,field),'scan'));
    box.append(bar,row);
    return {field,box};
  }

  const source=reference(t('查找表区域','Lookup table'),t('请框选整个查找表区域','Select the entire lookup table'));
  const target=reference(t('录入表区域','Destination table'),t('请框选整个录入表区域','Select the entire destination table'));
  const ranges=element('div','sheet-lookup-pairs');
  ranges.append(source.box,target.box);
  let tables:Awaited<ReturnType<typeof lookupTables>>|undefined;
  let fields:ReturnType<typeof defaultFields>;
  let mode:Mode='replace';
  const choices=new Map<number,number>();
  let expanded=false;
  let lastRanges='';
  function state(second:boolean){
    dialog.dataset.step=second?'2':'1';
    allSteps.forEach((node,i)=>node.classList.toggle('current',i===Number(second)));
    back.hidden=!second;
    submit.textContent=submit.ariaLabel=second?apply:next;
    feedback.textContent='';
  }
  function showRanges(){
    state(false);
    tables=undefined;expanded=false;
    region.replaceChildren(illustration(t,false),ranges);
    source.field.focus();
  }

  const summary=element('button','sheet-lookup-summary');
  summary.type='button';
  const records=element('div','sheet-lookup-records');
  const guide=illustration(t,true);
  const preview=element('div','sheet-lookup-preview');
  const pairs=element('div','sheet-lookup-pairs');
  const modes=element('div','sheet-lookup-modes');
  const options:[Mode,string][]=[['replace',t('完全覆盖','Overwrite')],['insert',t('向左插入新增列','Insert columns on the left')],['blanks',t('仅填空白单元格','Fill empty cells only')]];
  for(const [key,name] of options){
    const box=input(name,'','radio');box.checked=mode===key;box.name='lookupMode';box.value=key;
    const wrap=element('label');wrap.append(box,element('span','',name));
    box.onchange=()=>{if(box.checked){mode=key;refresh()}};
    modes.append(wrap);
  }
  summary.onclick=()=>{expanded=!expanded;refresh()};

  function mapping(output:boolean){
    if (!tables) throw new Error('Missing XLSX lookup tables');
    const {left,right}=tables;
    const rows=output?fields.outputs:fields.keys;
    const name=output?t('录入字段','Output fields'):t('查找字段','Key fields');
    const panel=element('div','sheet-lookup-map');
    const heading=element('strong','',name);
    const header=element('div','sheet-lookup-columns');
    const captions=[t('查找表','Lookup table'),t('录入表','Destination table')];
    for(const text of captions)header.append(element('span','',text));
    const body=element('div','sheet-lookup-fields');
    const footer=element('div','sheet-lookup-controls');
    const clear=button(t('清空','Clear'),()=>{rows.length=0;paint();update()});
    const add=button(t('添加','Add'),()=>{
      const unused=(table:LookupTable,k:keyof Pair)=>itemAt(table.rows, 0).findIndex((_,i)=>![...fields.keys,...fields.outputs].some(pair=>pair[k]===i));
      rows.push({from:unused(left,'from'),to:unused(right,'to')});
      paint();body.scrollTop=body.scrollHeight;update();
    });
    const update=()=>{choices.clear();refresh()};
    function paint(){
      body.replaceChildren();
      rows.forEach((pair,i)=>{
        const row=element('div','sheet-lookup-pair');
        const field=(table:LookupTable,k:keyof Pair)=>{
          const select=element('select');
          select.ariaLabel=name+' '+(i+1)+' · '+captions[k==='from'?0:1];
          select.add(new Option(t('请选择','Select'),'-1'));
          itemAt(table.rows, 0).forEach((_,n)=>select.add(new Option(fieldTitle(table,n)+t('(列',' (')+sheetColumn(table.area.start.column+n)+')',String(n))));
          select.value=String(pair[k]);
          select.onchange=()=>{pair[k]=Number(select.value);update()};
          return select;
        };
        const remove=button(t('删除','Remove')+' '+name+' '+(i+1),()=>{rows.splice(i,1);paint();update()},'x');
        row.append(field(left,'from'),icon(output?'arrow-right':'arrow-left-right'),field(right,'to'),remove);
        body.append(row);
      });
      add.disabled=rows.length>=Math.min(itemAt(left.rows, 0).length,itemAt(right.rows, 0).length)-1;
      clear.disabled=!rows.length;
    }
    footer.append(clear,add);
    panel.append(heading,header,body,footer);
    paint();
    return panel;
  }

  let page=0;
  function plan(){
    if (!tables) throw new Error('Missing XLSX lookup tables');
    return planEntry(tables.left,tables.right,fields.keys,fields.outputs,mode,choices,t);
  }
  function results(result:ReturnType<typeof planEntry>){
    if (!tables) throw new Error('Missing XLSX lookup tables');
    const left=tables.left;
    const table=element('table');
    const top=table.insertRow();
    for(const title of [t('录入行','Target row'),t('查找值','Key'),t('匹配来源','Source row'),t('录入内容','Values')])top.insertCell().textContent=title;
    const size=50,total=Math.ceil(result.rows.length/size);
    for(const record of result.rows.slice(page*size,(page+1)*size)){
      const tr=table.insertRow();
      tr.insertCell().textContent=String(record.row);
      tr.insertCell().textContent=record.label;
      const cell=tr.insertCell();
      const label=(index:number)=>t('第 ','Row ')+(left.area.start.row+index)+t(' 行','')+' · '+
        fields.outputs.map(pair=>String(itemAt(itemAt(left.rows, index), pair.from).value??'')).join(' / ');
      if(record.candidates.length>1){
        const select=element('select');
        select.ariaLabel=t('选择来源行','Choose source row')+' · '+record.row;
        for(const i of record.candidates)select.add(new Option(label(i),String(i)));
        select.value=String(record.selected);
        select.onchange=()=>{
          choices.set(record.row,Number(select.value));
          const scroll=records.scrollTop;
          refresh();records.scrollTop=scroll;
        };
        cell.append(select);
      }else cell.textContent=record.selected?label(record.selected):t('未匹配','No match');
      tr.insertCell().textContent=record.values.join(' · ')||t('保留原值','Unchanged');
    }
    records.replaceChildren(table);
    if(total>1){
      const footer=element('div','sheet-lookup-controls');
      const prev=button(t('上一页','Previous'),()=>{page--;refresh()});
      const nextPage=button(t('下一页','Next'),()=>{page++;refresh()});
      prev.disabled=!page;nextPage.disabled=page===total-1;
      footer.append(prev,element('span','',page+1+' / '+total),nextPage);
      records.append(footer);
    }
  }
  function refresh(){
    feedback.textContent='';
    submit.disabled=true;
    summary.hidden=true;
    preview.replaceChildren(guide);
    try{
      const result=plan();
      const {written,unmatched,duplicates,occupied}=result;
      if(!written)feedback.textContent=result.matched?t('没有可录入的空白单元格','No empty cells to fill.'):t('没有匹配记录。','No matches.');
      summary.textContent=(expanded?t('返回示意图','Show example'):t('查看匹配记录','Review matches'))+' · '+
        t('将录入 ','To fill ')+written+t(' 项，未匹配 ',' cells, unmatched ')+unmatched+
        (duplicates?t('，重复键 ',', duplicate keys ')+duplicates+t(' 行，可选择来源',' rows, choose source'):'')+
        (occupied&&mode==='replace'?t('，覆盖 ',', replace ')+occupied+t(' 项',' cells'):'');
      summary.hidden=false;
      summary.setAttribute('aria-expanded',String(expanded));
      if(expanded){results(result);preview.replaceChildren(records);records.scrollTop=0}
      submit.disabled=false;
    }catch(error){feedback.textContent=error instanceof Error?error.message:String(error)}
  }
  async function run(){
    if(busy||submit.disabled)return;
    busy=true;region.inert=true;actions.inert=true;exit.disabled=true;
    try{
      if(!tables){
        const a=source.field.value,b=target.field.value;
        const data=await lookupTables(read,a,b,sheetId,t);
        if(!dialog.open)return;
        tables=data;
        const selection=JSON.stringify([a,b,data.expected]);
        if(lastRanges!==selection){
          choices.clear();fields=defaultFields(data.left,data.right);lastRanges=selection;page=0;
        }
        state(true);
        pairs.replaceChildren(mapping(false),mapping(true));
        region.replaceChildren(preview,pairs,modes,summary);
        refresh();
        return;
      }
      const result=plan();
      await read({view:'sheet-organization',expected:tables.expected});
      if(!dialog.open)return;
      if(result.commands.length){
        await tools.dispatch({kind:'document.batch',commands:result.commands});
        // Refresh from the post-edit AST to avoid reusing a stale revision or
        // overwriting cells just filled by the first run.
        const next=await lookupTables(read,source.field.value,target.field.value,sheetId,t);
        tables=next;
        lastRanges=JSON.stringify([source.field.value,target.field.value,next.expected]);
        pairs.replaceChildren(mapping(false),mapping(true));
        refresh();
      }
      const notice=element('dialog','sheet-settings sheet-lookup');
      const done=t('录入完成','Fill complete');
      notice.dataset.step='done';notice.ariaLabel=done;
      const dismiss=()=>notice.close();
      const bar=element('div','sheet-lookup-head');
      bar.append(element('strong','',done),button(t('关闭','Close'),dismiss,'x'));
      const footer=element('div','sheet-lookup-actions');
      footer.append(button(ok,dismiss,undefined,'primary-button'));
      notice.append(bar,element('div','',t('成功录入','Filled ')+result.written+t('项数据',' cells')),footer);
      notice.onclose=()=>{notice.remove();submit.focus()};
      document.body.append(notice);notice.showModal();
    }catch(error){feedback.textContent=error instanceof Error?error.message:String(error)}
    finally{busy=false;region.inert=false;actions.inert=false;exit.disabled=false}
  }
  showRanges();app.popups.closeAll();document.body.append(dialog);dialog.showModal();source.field.focus();
}
