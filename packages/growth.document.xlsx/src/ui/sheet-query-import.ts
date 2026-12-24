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
import { optionalField, itemAt } from '@mokrew/contracts/field-values';
import { button, element, icon } from '@mokrew/workbench/ui/elements';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';

type Rows=(string|number|boolean|null)[][];
export type ImportItem={
  name:string;file:string;text:boolean;size?:number;modified?:number;
  load:(encoding:string,delimiter:string)=>Promise<Rows>;
};
export type ImportSelection={
  indexes:number[];header:number;columns:number[];encoding:string;delimiter:string;skipErrors:boolean;sampleIndex?:number;
};
type Options={
  folder:boolean;items:ImportItem[];
  add?:()=>Promise<ImportItem[]>;
  custom?:(files:string[])=>Promise<void>;
  submit:(selection:ImportSelection[])=>Promise<void>;
};
type Step='sheets'|'filter'|'merge';
type Choice={header:number;omitted:Set<number>;encoding:string;delimiter:string};
type Filter={field:string;operator:string;value:string};
type Book={file:string;indexes:number[];name:string;extension:string;size?:number;modified?:number};
type Translate=(zh:string,en:string)=>string;
type Pair=[value:string,label:string];
const defaults=():Choice=>({header:1,omitted:new Set<number>(),encoding:'auto',delimiter:'auto'});
const width=(rows:Rows)=>rows.reduce((n,row)=>Math.max(n,row.length),0);
const group=(items:ImportItem[])=>{
  const found=new Map<string,Book>();
  items.forEach(({file,modified,size},index)=>{
    const name=file.split(/[/\\]/u).at(-1)??file;
    if(!found.has(file))found.set(file,{file,name,indexes:[],extension:name.match(/\.[^.]+$/u)?.[0]??'',...optionalField('modified', modified),...optionalField('size', size)});
    found.get(file)?.indexes.push(index);
  });
  return [...found.values()];
};
function select(name:string,entries:Pair[],value:string,change:(value:string)=>void){
  const node=element('select');
  node.setAttribute('aria-label',name);
  for(const [key,title] of entries)node.add(new Option(title,key));
  node.value=value;
  node.onchange=()=>change(node.value);
  return node;
}
function checkbox(name:string,checked:boolean,change:(checked:boolean)=>void,mixed=false){
  const node=element('input');
  node.type='checkbox';node.checked=checked;node.indeterminate=mixed;
  node.setAttribute('aria-label',name);
  node.onchange=()=>change(node.checked);
  return node;
}
function label(caption:string,control:HTMLElement,before=true){
  const line=element('label');
  const span=element('span','',caption);
  if(before)line.append(span,control);else line.append(control,span);
  return line;
}
function matches(book:Book,filter:Filter){
  const value=filter.value.trim().toLowerCase();
  if(!value)return true;
  const field=filter.field;
  if(field==='size'||field==='modified'){
    const data=book[field];
    const n=field==='size'?Number(value):Date.parse(value+'T00:00:00');
    if(data===undefined||!Number.isFinite(n))return false;
    if(field==='size')return filter.operator==='lt'?data<n:filter.operator==='gt'?data>n:data===n;
    const end=new Date(n);
    end.setDate(end.getDate()+1);
    return filter.operator==='lt'?data<n:filter.operator==='gt'?data>=end.getTime():data>=n&&data<end.getTime();
  }
  const data=(field==='name'?book.name:book.extension).toLowerCase();
  switch(filter.operator){
    case 'equals':return data===value||field==='extension'&&data==='.'+value;
    case 'excludes':return !data.includes(value);
    case 'starts':return data.startsWith(value);
    case 'ends':return data.endsWith(value);
    default:return data.includes(value);
  }
}

// Only the visible rows are mounted. The sticky row numbers and the checked
// columns use the source coordinates even after scrolling or a header change.
function preview(t:Translate,rows:Rows,choice:Choice,merge:boolean,changed:()=>void){
  const region=element('div','query-import-grid');
  const table=element('table');
  const count=width(rows),rowHeight=merge?36:28;
  const head=table.createTHead().insertRow(),body=table.createTBody();
  const corner=element('th');
  head.append(corner);
  const controls:HTMLInputElement[]=[];
  const visible=merge?rows.slice(1):rows;
  const selectors=()=>{
    const n=count-controls.filter(c=>!c.checked).length;
    if(all){all.checked=n===count;all.indeterminate=n>0&&n<count}
    for(const row of body.rows)if(row.dataset.row && Number(row.dataset.row)>choice.header)
      for(const cell of row.cells)if(cell.cellIndex)cell.classList.toggle('selected',!choice.omitted.has(cell.cellIndex-1));
    changed();
  };
  const all=merge?undefined:checkbox(t('全选列','All columns'),true,checked=>{
    controls.forEach((control,i)=>{
      control.checked=checked;
      if(checked)choice.omitted.delete(i);else choice.omitted.add(i);
    });
    selectors();
  });
  if(all)corner.append(all);
  const make=(v:unknown)=>{
    const text=v==null?'null':String(v);
    const cell=element('td','',text);cell.title=text;return cell;
  };
  for(let i=0;i<count;i++){
    if(merge){head.append(make(rows[0]?.[i]));continue}
    const name=t('第 '+(i+1)+' 列','Column '+(i+1));
    const input=checkbox(name,!choice.omitted.has(i),checked=>{
      if(checked)choice.omitted.delete(i);else choice.omitted.add(i);
      selectors();
    });
    controls.push(input);
    const th=element('th');th.append(input);head.append(th);
  }
  table.style.width=(56+count*128)+'px';
  table.style.setProperty('--row-height',rowHeight+'px');
  region.append(table);
  let previous=-1;
  function draw(){
    const first=Math.max(0,Math.floor(region.scrollTop/rowHeight)-6);
    if(previous===first)return;
    previous=first;
    const last=Math.min(first+42,visible.length);
    const spacer=(n:number)=>{
      if(!n)return;
      const row=body.insertRow();row.className='spacer';
      const cell=row.insertCell();cell.colSpan=count+1;cell.style.height=n*rowHeight+'px';
    };
    body.replaceChildren();spacer(first);
    for(let i=first;i<last;i++){
      const line=body.insertRow();
      line.dataset.row=String(i+1);
      const header=!merge&&i+1===choice.header;
      if(header)line.className='header';
      const number=element('th');
      number.append(header?element('span','',t('表头','Header')):String(i+1));
      line.append(number);
      for(let j=0;j<count;j++){
        const field=make(visible[i]?.[j]);
        if(!merge&&i+1>choice.header&&!choice.omitted.has(j))field.className='selected';
        line.append(field);
      }
    }
    spacer(visible.length-last);
  }
  region.onscroll=draw;
  draw();if(!merge)selectors();
  return region;
}

export function openQueryImport(tools:OfficeTools,options:Options):void{
  const t:Translate=(zh,en)=>tools.label([zh,en]);
  const dialog=element('dialog','sheet-settings sheet-query-import');
  const items=[...options.items];
  const choices=new Map<number,Choice>();
  const selected=new Set<number>(items.length?[0]:[]);
  const collapsed=new Set<string>();
  const filters:Filter[]=[];
  const mergeChoice=defaults();
  let step:Step=options.folder?'filter':'sheets';
  let current=0, generation=0, busy=false, skipErrors=false;
  let books=group(items),matched=books;
  let sample=books[0]?.file??'';
  const error=element('div','query-import-status');
  error.setAttribute('role','status');
  const head=element('div','query-import-head');
  const main=element('div','query-import-main');
  const foot=element('div','query-import-foot');
  const title=element('strong');
  const close=()=>{if(!busy){generation++;dialog.close();dialog.remove()}};
  const exit=button(t('关闭','Close'),close,'x');
  const cancel=button(t('取消','Cancel'),()=>{
    if(busy)return;
    if(step==='merge')render('filter');
    else close();
  });
  head.append(title,exit);dialog.append(head,main,error,foot);
  dialog.oncancel=event=>{event.preventDefault();close()};
  const primary=button('',()=>void submit(),undefined,'primary-button');
  const split=element('div','query-import-sources');
  const right=element('div','query-import-preview');
  const choiceFor=(index:number)=>{
    if(step==='merge')return mergeChoice;
    const choice=choices.get(index)??defaults();
    choices.set(index,choice);
    return choice;
  };
  const active=()=>items[current];
  const activeBook=()=>matched.find(b=>b.file===sample);
  const checked=(row:Book)=>row.indexes.filter(n=>selected.has(n)).length;
  const fail=(e:unknown)=>{error.textContent=e instanceof Error?e.message:String(e)};
  const setBusy=(state:boolean)=>{
    busy=state;main.inert=state;foot.inert=state;exit.disabled=state;
    dialog.setAttribute('aria-busy',String(state));
  };
  let ready=false;
  const enable=()=>{
    if(step==='filter')primary.disabled=!matched.length;
    else if(step==='merge')primary.disabled=!ready;
    else primary.disabled=!selected.size||selected.has(current)&&!ready;
  };
  function setSelection(indexes:number[],on:boolean){
    for(const i of indexes)if(on)selected.add(i);else selected.delete(i);
    if(on && indexes.length===1)current=itemAt(indexes, 0);
    sources();enable();
    if(on && indexes.length===1)void showPreview();
  }
  function focusItem(index:number){
    current=index;
    sources();void showPreview();
  }
  function sources(){
    const list=element('div','query-import-list');
    const prior=split.querySelector('.query-import-list')?.scrollTop??0;
    split.replaceChildren();
    if(step==='sheets'){
      const top=element('div','query-import-line');
      top.append(element('strong','',t('已添加文件','Added files')),
        element('span','',t('已选'+selected.size+'项',selected.size+' selected')));
      const all=checkbox(t('全选','Select all'),selected.size===items.length,on=>setSelection(items.map((_,i)=>i),on),
        selected.size>0&&selected.size!==items.length);
      list.append(label(t('全选','Select all')+' ('+books.length+')',all,false));
      split.append(top,list);
    }else{
      const picker=select(t('示例文件','Sample file'),matched.map(b=>[b.file,b.name]),sample,value=>{
        const name=active()?.name;
        sample=value;
        const book=activeBook();
        if (!book) throw new Error('Missing query workbook');
        focusItem(book.indexes.find(i=>itemAt(items, i).name===name)??itemAt(book.indexes, 0));
      });
      split.append(label(t('示例文件','Sample file'),picker),element('strong','',t('工作表','Worksheets')),list);
    }
    for(const book of step==='merge'?matched.filter(b=>b.file===sample):books){
      if(step==='sheets'){
        const row=element('div','query-import-book');
        const toggle=button((collapsed.has(book.file)?t('展开 ','Expand '):t('折叠 ','Collapse '))+book.name,()=>{
          if(collapsed.has(book.file))collapsed.delete(book.file);else collapsed.add(book.file);
          sources();
        },collapsed.has(book.file)?'chevron-right':'chevron-down');
        const control=checkbox(t('文件 ','File ')+book.name,checked(book)===book.indexes.length,on=>setSelection(book.indexes,on),
          checked(book)>0&&checked(book)<book.indexes.length);
        row.append(toggle,label(book.name,control,false));list.append(row);
        if(collapsed.has(book.file))continue;
      }
      for(const i of book.indexes){
        const item=itemAt(items, i),row=element('div','query-import-item');
        if(i===current)row.classList.add('current');
        const choose=checkbox(t('工作表 ','Worksheet ')+(i+1),step==='merge'?i===current:selected.has(i),
          on=>step==='merge'?focusItem(i):setSelection([i],on));
        if(step==='merge'){choose.type='radio';choose.name='example';choose.checked=i===current}
        const open=button(item.name,()=>focusItem(i));
        open.setAttribute('aria-label',t('预览工作表 ','Preview worksheet ')+(i+1));
        open.title=item.name;
        row.append(choose,open);list.append(row);
      }
    }
    list.scrollTop=prior;
  }
  function textOptions(choice:Choice){
    const bar=element('div','query-import-text');
    const auto=t('自动','Automatic');
    const update=(key:'encoding'|'delimiter')=>(value:string)=>{
      choice[key]=value;
      if(key==='delimiter')choice.omitted.clear();
      void showPreview();
    };
    const encoding=t('编码','Encoding'),delimiter=t('分隔符','Delimiter');
    bar.append(label(encoding,select(encoding,[['auto',auto],['utf-8','UTF-8'],['gb18030','GB18030'],
      ['utf-16le','UTF-16 LE'],['utf-16be','UTF-16 BE'],['big5','Big5'],['windows-1252','Windows-1252']],choice.encoding,update('encoding'))),
      label(delimiter,select(delimiter,[['auto',auto],[',',t('逗号','Comma')],['\t',t('制表符','Tab')],
        [';',t('分号','Semicolon')],['|',t('竖线','Pipe')],[' ',t('空格','Space')]],choice.delimiter,update('delimiter'))));
    return bar;
  }
  async function showPreview(){
    const version=++generation;
    ready=false;enable();
    const item=active(),choice=choiceFor(current);
    error.textContent='';
    const merge=step==='merge';
    const caption=element('strong','',merge?t('【预览】','Preview ')+item?.name:t('选择数据区域','Select data range'));
    right.replaceChildren(caption);
    if(!item){fail(t('请选择要导入的文件。','Choose a file to import.'));return}
    if(item.text)right.append(textOptions(choice));
    const hint=element('span','muted',t('正在读取…','Loading…'));right.append(hint);
    try{
      const rows=await item.load(choice.encoding,choice.delimiter);
      if(version!==generation||!dialog.open)return;
      hint.remove();
      const n=width(rows);
      if(!n)throw Error(t('没有可供导入的数据。','No data to import.'));
      if(choice.header>rows.length)choice.header=1;
      const count=element('span');
      const toolbar=element('div','query-import-line');
      const update=()=>{
        const size=n-[...choice.omitted].filter(i=>i<n).length;
        count.textContent=t('已选'+size+'列',size+' columns selected');
        ready=size>0;
        enable();
      };
      function paint(){
        const grid=preview(t,rows,choice,merge,update);
        right.querySelector('.query-import-grid')?.remove();right.append(grid);
        if(!merge&&choice.header>12)grid.scrollTop=28*(choice.header-3);
      }
      if(!merge){
        const header=element('input');
        header.type='number';header.min='1';header.max=String(rows.length);header.step='1';header.value=String(choice.header);
        header.setAttribute('aria-label',t('标题行','Header row'));
        header.onchange=()=>{
          const value=Number(header.value);
          if(!Number.isSafeInteger(value)||value<1||value>rows.length){
            header.value=String(choice.header);
            fail(t('请输入 1 至 '+rows.length+' 的标题行。','Enter a header row from 1 to '+rows.length+'.'));return;
          }
          choice.header=value;error.textContent='';paint();
        };
        const region=element('label');
        region.append(t('设定数据区域为 第 ','Read records after row '),header,t(' 行之后',''));
        toolbar.append(region,count);right.append(toolbar);
      }
      paint();update();
    }catch(e){
      if(version!==generation)return;
      hint.remove();
      const retry=button(t('重试','Retry'),()=>void showPreview());
      right.append(retry);fail(e);
    }
  }

  function showFilters(){
    const bar=element('div','query-import-filters');
    const rules=element('div','query-import-rules');
    const list=element('div','query-import-files');
    const summary=element('span','muted');
    const table=element('table'),thead=table.createTHead().insertRow(),body=table.createTBody();
    const names=[t('名称','Name'),t('扩展名','Extension'),t('修改时间','Modified'),t('大小（B）','Size (B)')];
    for(const name of names)thead.append(element('th','',name));
    const custom=button(t('自定义转换','Custom transform'),()=>void submit(true));
    const show=()=>{
      matched=books.filter(book=>filters.every(f=>matches(book,f)));
      body.replaceChildren();
      for(const book of matched){
        const row=body.insertRow();
        const name=row.insertCell();
        name.append(icon('file'),book.name);name.title=book.name;
        row.insertCell().textContent=book.extension;
        row.insertCell().textContent=book.modified==null?'—':new Date(book.modified).toLocaleString();
        row.insertCell().textContent=book.size==null?'—':String(book.size);
      }
      summary.textContent=t(matched.length+' 个文件',matched.length+' files');
      custom.disabled=!matched.length;
      error.textContent=!matched.length?t('没有符合条件的文件。','No matching files.'):'';
      enable();
    };
    const paint=()=>{
      rules.replaceChildren();
      filters.forEach((filter,i)=>{
        const line=element('div');
        const fields:Pair[]=[['extension',itemAt(names, 1)],['name',itemAt(names, 0)]];
        if(books.some(b=>b.modified!=null))fields.push(['modified',itemAt(names, 2)]);
        if(books.some(b=>b.size!=null))fields.push(['size',itemAt(names, 3)]);
        const field=select(t('筛选字段 ','Filter field ')+(i+1),fields,filter.field,value=>{
          filter.field=value;filter.value='';filter.operator=['size','modified'].includes(value)?'equals':'contains';paint();
        });
        const numeric=['size','modified'].includes(filter.field);
        const ops:Pair[]=numeric?[['equals',t('等于','Equals')],['gt',t('大于','Greater than')],['lt',t('小于','Less than')]]:
          [['contains',t('包含','Contains')],['equals',t('等于','Equals')],['excludes',t('不包含','Does not contain')],
            ['starts',t('开头是','Starts with')],['ends',t('结尾是','Ends with')]];
        const operator=select(t('筛选关系 ','Condition ')+(i+1),ops,filter.operator,value=>{filter.operator=value;show()});
        const control=element('input');
        control.type=filter.field==='modified'?'date':numeric?'number':'text';
        control.setAttribute('aria-label',t('筛选值 ','Filter value ')+(i+1));control.value=filter.value;
        control.oninput=control.onchange=()=>{filter.value=control.value;show()};
        const remove=button(t('删除筛选条件 ','Remove filter ')+(i+1),()=>{filters.splice(i,1);paint()},'x');
        line.append(field,operator,control,remove);rules.append(line);
      });
      show();
    };
    const add=button(t('添加筛选条件','Add filter'),()=>{
      filters.push({field:'extension',operator:'contains',value:''});paint();
      rules.querySelector<HTMLInputElement>('div:last-child input')?.focus();
    });
    add.replaceChildren(icon('plus'),t('添加','Add'));
    bar.append(element('strong','',t('筛选条件','Filters')),add,summary);
    list.append(table);
    main.replaceChildren(bar,rules,list);
    foot.replaceChildren(cancel);
    if(options.custom)foot.append(custom);
    foot.append(primary);
    paint();
  }
  async function addFiles(){
    if(!options.add||busy)return;
    // Keep this dialog's selections in memory while the file picker owns
    // the modal layer. Cancelling the picker must restore this same window.
    generation++;
    setBusy(true);dialog.close();
    let errorMessage:unknown;
    try{
      const incoming=await options.add();
      if(incoming.length){
        current=items.length;
        items.push(...incoming);
        selected.add(current);
        collapsed.delete(itemAt(items, current).file);
        books=group(items);
      }
    }catch(e){errorMessage=e}
    finally{
      setBusy(false);
      if(dialog.isConnected){
        dialog.showModal();sources();void showPreview();
        if(errorMessage)fail(errorMessage);
      }
    }
  }
  let outputSample=true;
  function render(next:Step){
    generation++;step=next;
    error.textContent='';
    dialog.dataset.step=step;
    title.textContent=step==='sheets'?t('选择需要导入的工作表','Select worksheets to import'):
      step==='filter'?t('筛选导入文件','Filter files'):t('选择合并工作表','Select worksheets to combine');
    dialog.setAttribute('aria-label',title.textContent);
    primary.textContent=step==='sheets'?t('导入','Import'):step==='filter'?t('选择合并工作表','Select worksheets to combine'):
      t('开始合并','Combine');
    primary.setAttribute('aria-label',primary.textContent);
    if(step==='filter'){showFilters();return}
    main.replaceChildren(split,right);
    foot.replaceChildren();
    if(step==='merge'){
      const skip=t('跳过出错文件','Skip files with errors');
      const example=t('输出转换示例文件','Load sample transform');
      foot.append(label(skip,checkbox(skip,skipErrors,v=>{skipErrors=v}),false),
        label(example,checkbox(example,outputSample,v=>{outputSample=v}),false),
        button(t('上一步','Back'),()=>render('filter')));
    }else if(options.add){
      const add=button(t('添加文件','Add files'),()=>void addFiles());
      add.prepend(icon('plus'));foot.append(add);
    }
    if(step==='merge')foot.append(cancel,primary);else foot.append(primary,cancel);
    sources();void showPreview();
  }
  function matchingIndexes(){
    const item=active(),example=activeBook();
    if (!item||!example) throw new Error('Missing query example');
    const indexes:number[]=[];
    for(const book of matched){
      let index=book.indexes.find(i=>item.text?itemAt(items, i).text:!itemAt(items, i).text&&itemAt(items, i).name===item.name);
      if(book.file===example.file)index=current;
      if(index===undefined){
        if(skipErrors)continue;
        throw Error(t(book.name+' 中没有匹配的工作表。',book.name+' has no matching worksheet.'));
      }
      indexes.push(index);
    }
    return indexes;
  }
  async function submit(custom=false){
    if(busy||primary.disabled)return;
    if(step==='filter'&&!custom){
      if(!activeBook())sample=itemAt(matched, 0).file;
      const book=activeBook();
      if (!book)return;
      current=itemAt(book.indexes,0);
      render('merge');return;
    }
    setBusy(true);error.textContent=t('正在处理…','Preparing…');
    let failing=current;
    try {
      if(custom&&options.custom)await options.custom(matched.map(b=>b.file));
      else {
        const selections:ImportSelection[]=[];
        for(const index of step==='merge'?[current]:[...selected].sort((a,b)=>a-b)){
          failing=index;
          const {header,omitted,encoding,delimiter}=choiceFor(index);
          const rows=await itemAt(items, index).load(encoding,delimiter);
          const columns=Array.from({length:width(rows)},(_,i)=>i).filter(i=>!omitted.has(i));
          if(!columns.length||header>rows.length)throw Error(t('请检查标题行并选择至少一列。','Check the header and select at least one column.'));
          selections.push({indexes:step==='merge'?matchingIndexes():[index],header,columns,encoding,delimiter,skipErrors,
            ...(step==='merge'&&outputSample?{sampleIndex:index}:{})});
        }
        await options.submit(selections);
      }
      setBusy(false);close();
    }catch(e){
      setBusy(false);
      if(failing!==current)focusItem(failing);
      fail(e);
    }
  }
  document.body.append(dialog);
  dialog.showModal();render(step);
}
