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
import type { EditOf } from './sheet-workbench.js';
import { itemAt, strings, records, stringValue, type Fields } from '@mokrew/contracts/field-values';
import { sheetColumn, sheetRange } from '@mokrew/document/sheet-layout';
import { button, element, input, textButton } from '@mokrew/workbench/ui/elements';
import type { Workbench } from '@mokrew/growth.web/ui/web';

type DialogSort = {
  preview:(range:string)=>(()=>void)|undefined;
  sheetId:string; range:string; tableId?:string; hasHeader:boolean; headers:string[]; saved:Fields;
  palette:(column:number,hasHeader:boolean)=>Promise<Fields>;
  dispatch:(command:EditOf<'sheet.sortRange'>)=>Promise<unknown>;
};
type Level = {column:string; order:string; basis:string; source:string; list:string};
type Label = (zh:string,en:string)=>string;

function dialog(title:string, css:string) {
  const node=element('dialog','sheet-sort-dialog '+css);
  node.setAttribute('aria-label',title);
  const dismiss=()=>{node.close();node.remove()};
  const heading=element('header','sheet-sort-heading',title);
  const close=button('×',dismiss,undefined,'sheet-sort-close');
  close.setAttribute('aria-label',title.startsWith('Sort')?'Close':'关闭');
  heading.prepend(close);
  node.append(heading);
  node.addEventListener('cancel',e=>{e.preventDefault();dismiss()});
  return {node,dismiss,open:()=>{document.body.append(node);node.showModal()}};
}

function check(label:string,checked:boolean,type='checkbox'){
  const target=element('input');
  target.type=type;
  target.checked=checked;
  target.setAttribute('aria-label',label);
  const row=element('label','sheet-sort-choice');
  row.append(target,document.createTextNode(label));
  return {row,target};
}

export function warnSortScope(app:Workbench,range:string,expanded:string,choose:(ref:string)=>void) {
  const t:Label=(zh,en)=>app.language.startsWith('zh')?zh:en;
  const modal=dialog(t('排序警告','Sort Warning'),'sheet-sort-warning');
  const expand=check(t('扩展选定区域','Expand the selection'),true,'radio');
  const only=check(t('以当前选定区域排序','Continue with the current selection'),false,'radio');
  for(const [choice,ref] of [[expand,expanded],[only,range]] as const){
    choice.target.name='scope';
    choice.target.value=ref;
    choice.row.append(element('span','muted',ref));
  }
  const form=element('form');
  const submit=element('button','primary-button',t('排序','Sort'));
  submit.type='submit';
  const actions=element('div','actions');
  actions.append(button(t('取消','Cancel'),modal.dismiss),submit);
  form.append(element('p','',t('选定区域旁边还有数据。仅排序当前区域会改变它与相邻数据的对应关系。',
    'The selection has adjacent data. Sorting just this selection can separate related values.')),
    element('strong','',t('给出排序依据','What would you like to do?')),expand.row,only.row,actions);
  form.onsubmit=e=>{e.preventDefault();modal.dismiss();choose(expand.target.checked?expanded:range)};
  modal.node.append(form);
  modal.open();
  expand.target.focus();
}

function sortPreferences(t:Label,initial:{caseSensitive:boolean;sortMethod:string},done:(options:typeof initial)=>void){
  const modal=dialog(t('排序选项','Sort Options'),'sheet-sort-preferences');
  const match=check(t('区分大小写','Case sensitive'),initial.caseSensitive);
  const pinyin=check(t('拼音排序','Pinyin'),initial.sortMethod!=='stroke','radio');
  const stroke=check(t('笔画排序','Stroke count'),initial.sortMethod==='stroke','radio');
  pinyin.target.name=stroke.target.name='method';
  const form=element('form'),actions=element('div','actions');
  const submit=element('button','primary-button',t('确定','OK'));
  submit.type='submit';
  actions.append(button(t('取消','Cancel'),modal.dismiss),submit);
  form.append(match.row,element('strong','',t('方向','Orientation')),element('span','',t('按列排序','Sort top to bottom')),
    element('strong','',t('方式','Method')),pinyin.row,stroke.row,actions);
  form.onsubmit=e=>{
    e.preventDefault();
    done({caseSensitive:match.target.checked,sortMethod:stroke.target.checked?'stroke':'pinYin'});
    modal.dismiss();
  };
  modal.node.append(form);
  modal.open();
  match.target.focus();
}

export function openSheetSort(app:Workbench,options:DialogSort) {
  const t:Label=(zh,en)=>app.language.startsWith('zh')?zh:en;
  const bounds=sheetRange(options.range);
  if(!bounds)return;
  const {saved}=options;
  const first=bounds.start.column, width=bounds.end.column-first+1;
  const modal=dialog(t('排序','Sort'),'sheet-sort-main');
  const panel=element('div','form-popover sheet-multilevel-sort');
  const form=element('form'),bar=element('div','sheet-sort-toolbar'),heading=element('div','sheet-sort-labels');
  const list=element('ol','sheet-sort-priority');
  const error=element('span','sheet-sort-error');
  error.setAttribute('role','alert');
  const header=check(t('数据包含标题','My data has headers'),options.hasHeader);
  header.target.disabled=!!options.tableId;
  const fresh=():Level=>({column:width===1?String(first):'',order:'ascending',basis:'value',source:'',list:''});
  const levels:Level[]=records(saved.conditions).map(key=>{
    const range=sheetRange(stringValue(key.reference));
    return {column:range?String(range.start.column):'',order:key.descending?'descending':'ascending',
      basis:stringValue(key.sortBy)||'value',source:key.sortBy==='icon'?String(key.iconSet??'3Arrows')+':'+key.iconId:stringValue(key.color),
      list:stringValue(key.customList)};
  });
  if(!levels.length)levels.push(fresh());
  let selected=0,saving=false;
  let settings={caseSensitive:saved.caseSensitive===true,sortMethod:stringValue(saved.sortMethod)||'none'};
  const more=button(t('选项','Options'),()=>sortPreferences(t,settings,value=>{settings=value}));
  const add=textButton(t('添加条件','Add Level'),()=>insert(fresh()),'plus');
  const copy=textButton(t('复制条件','Copy Level'),()=>insert({...itemAt(levels, selected)}),'copy');
  const remove=textButton(t('删除条件','Delete Level'),()=>{
    levels.splice(selected,1);
    if(!levels.length)levels.push(fresh());
    selected=Math.min(selected,levels.length-1);
    draw(true);
  },'trash-2');
  const up=button(t('上移一级','Move level up'),()=>move(-1),'chevron-up');
  const down=button(t('下移一级','Move level down'),()=>move(1),'chevron-down');
  const submit=element('button','primary-button',t('确定','OK'));
  submit.type='submit';
  function insert(level:Level){
    if(levels.length>=64)return;
    levels.splice(++selected,0,level);
    draw(true);
  }
  function move(delta:number) {
    if(selected+delta<0||selected+delta>=levels.length)return;
    const [level]=levels.splice(selected,1);
    selected+=delta;
    if(!level)return;
    levels.splice(selected,0,level);
    draw(true);
  }
  function highlight(i:number){
    selected=i;
    Array.from(list.children).forEach((el,index)=>el.toggleAttribute('data-current',index===i));
    up.disabled=i===0;
    down.disabled=i===levels.length-1;
    copy.disabled=add.disabled=levels.length>=64;
  }
  const cache=new Map<string,Promise<Fields>>();
  function fillSource(level:Level,source:HTMLSelectElement) {
    const field=level.basis==='icon'?'icons':level.basis==='cellColor'?'fill':'font';
    if(!level.column)return;
    const id=level.column+'/'+String(header.target.checked);
    let pending=cache.get(id);
    if(!pending){
      pending=options.palette(Number(level.column),header.target.checked);
      cache.set(id,pending);
    }
    source.disabled=true;
    pending.then(values=>{
      if(!source.isConnected)return;
      const entries=values[field];
      const choices=strings(entries)?entries.slice():[];
      if(level.source&&!choices.includes(level.source))choices.unshift(level.source);
      if(!choices.length){
        source.add(new Option(t('无可用项目','No available items'),''));
        return;
      }
      for(const choice of choices){
        const option=new Option(choice,choice);
        if(field!=='icons')option.style.backgroundColor=choice;
        source.add(option);
      }
      level.source=source.value=level.source||itemAt(choices, 0);
      source.disabled=false;
      const swatch=()=>{
        level.source=source.value;
        if(field!=='icons')source.style.borderInlineStart='14px solid '+level.source;
      };
      source.onchange=swatch;
      swatch();
    }).catch((reason: unknown)=>{
      cache.delete(id);
      if(source.isConnected)error.textContent=String(reason);
    });
  }
  function draw(focus=false){
    list.replaceChildren();
    error.textContent='';
    levels.forEach((level,i)=>{
      const row=element('li','sheet-sort-level');
      row.onpointerdown=()=>highlight(i);
      row.addEventListener('focusin',()=>highlight(i));
      const column=element('select'),basis=element('select'),direction=element('select');
      column.setAttribute('aria-label',t('排序列','Sort column'));
      basis.setAttribute('aria-label',t('排序依据','Sort on'));
      direction.setAttribute('aria-label',t('顺序','Order'));
      if(width>1)column.add(new Option('',''));
      for(let offset=0;offset<width;offset++){
        const letter=sheetColumn(first+offset);
        const name=header.target.checked&&options.headers[offset];
        column.add(new Option(name||t('列 '+letter,'Column '+letter),String(first+offset)));
      }
      column.value=level.column;
      basis.append(new Option(t('数值','Values'),'value'),new Option(t('单元格颜色','Cell color'),'cellColor'),
        new Option(t('字体颜色','Font color'),'fontColor'),new Option(t('条件格式图标','Conditional formatting icon'),'icon'));
      basis.value=level.basis;
      const order=element('div','sheet-sort-order');
      row.append(element('span','',i?t('次要关键字','Then by'):t('主要关键字','Sort by')),column,basis,order);
      const rebuild=()=>{
        order.replaceChildren();
        const values=level.basis==='value';
        if(!values){
          const source=element('select');
          source.setAttribute('aria-label',t('颜色或图标','Color or icon'));
          order.append(source);
          fillSource(level,source);
        }
        direction.replaceChildren(new Option(values?t('升序','Ascending'):t('在顶端','On top'),'ascending'),
          new Option(values?t('降序','Descending'):t('在底端','On bottom'),'descending'));
        if(values)direction.add(new Option(t('自定义序列…','Custom list…'),'list'));
        direction.value=level.list?'list':level.order;
        order.append(direction);
        if(direction.value==='list'){
          const custom=input(t('自定义序列（逗号分隔）','Custom list, comma separated'),level.list);
          custom.oninput=()=>{level.list=custom.value};
          order.append(custom);
        }
      };
      column.onchange=()=>{level.column=column.value;level.source='';rebuild()};
      basis.onchange=()=>{level.basis=basis.value;level.source='';level.list='';rebuild()};
      direction.onchange=()=>{
        if(direction.value==='list'){
          level.order='ascending';
          level.list=level.list||' ';
          rebuild();
          const custom=order.querySelector('input');
          if (!custom) throw new Error('Missing worksheet sort input');
          custom.focus();custom.select();
        }else{level.list='';level.order=direction.value;rebuild()}
      };
      list.append(row);
      rebuild();
    });
    highlight(selected);
    if(focus)list.children[selected]?.querySelector('select')?.focus();
  }
  header.target.onchange=()=>draw();
  bar.append(add,remove,copy,up,down,more,header.row);
  heading.append(element('span','',t('列','Column')),element('span','',t('排序依据','Sort on')),element('span','',t('次序','Order')));
  const actions=element('div','actions');
  const cancel=button(t('取消','Cancel'),modal.dismiss);
  actions.append(error,element('span','muted',options.range),cancel,submit);
  form.append(bar,heading,list,actions);
  form.onsubmit=async e=>{
    e.preventDefault();
    if(saving)return;
    error.textContent='';
    const names=new Set<string>();
    type SortKey=EditOf<'sheet.sortRange'>['keys'][number];
    const keys:SortKey[]=[];
    for(const [i,level] of levels.entries()){
      const reject=(msg:string)=>{highlight(i);list.children[i]?.querySelector('select')?.focus();error.textContent=msg};
      if(!level.column||names.has(level.column)){
        reject(t('排序引用无效。请选择关键字，排序列不能重复。','Choose a column for every level without duplicates.'));return;
      }
      names.add(level.column);
      const key:SortKey={column:Number(level.column)-first+1,order:level.order==='descending'?'descending':'ascending',
        sortBy:level.basis==='cellColor'||level.basis==='fontColor'||level.basis==='icon'?level.basis:'value'};
      if(level.basis!=='value'){
        if(!level.source){reject(t('请选择颜色或图标。','Select a color or icon.'));return}
        if(level.basis==='icon'){
          const [set,id]=level.source.split(':');
          if(set)key.iconSet=set;key.iconId=Number(id);
        }else key.color=level.source;
      }
      if(level.list||list.children[i]?.querySelector('input')){
        const items=level.list.split(/[,，]/u).map(v=>v.trim());
        if(items.some(v=>!v)||new Set(items).size!==items.length){reject(t('请填写不重复的序列项。','Enter distinct list items.'));return}
        key.customList=items.join(',');
      }
      keys.push(key);
    }
    saving=true;submit.disabled=true;
    try{
      await options.dispatch({kind:'sheet.sortRange',sheetId:options.sheetId,range:options.range,keys,
        ...(options.tableId&&{tableId:options.tableId}),hasHeader:header.target.checked,
        ...(settings.caseSensitive&&{caseSensitive:true}),...((settings.sortMethod==='pinYin'||settings.sortMethod==='stroke')&&{sortMethod:settings.sortMethod})});
      modal.dismiss();
    }catch(reason){error.textContent=reason instanceof Error?reason.message:String(reason)}
    finally{saving=false;submit.disabled=false}
  };
  panel.append(form);
  modal.node.append(panel);
  draw();
  const restore=options.preview(options.range);
  if(restore)modal.node.addEventListener('close',restore,{once:true});
  modal.open();
  list.querySelector('select')?.focus();
}
