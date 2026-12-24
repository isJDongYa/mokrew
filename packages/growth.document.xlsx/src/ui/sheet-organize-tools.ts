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
import { isOrganization } from './sheet-action-results.js';
import { itemAt } from '@mokrew/contracts/field-values';
import { worksheetNameIssue } from '@mokrew/xlsx-shared/worksheet-name';
import type { SheetSelection } from './sheet-workbench.js';
import type { OfficeTools } from '@mokrew/document/ui/office-ribbon';
import { sheetAddress,sheetColumn,sheetLimits } from '@mokrew/document/sheet-layout';
import { button, element, field, input, type MenuAction } from '@mokrew/workbench/ui/elements';
import type { Fields } from '@mokrew/contracts/field-values';

type Sheet = {
  id:string;name:string;visible:boolean;blank?:boolean;unavailable?:boolean;protectedSheet?:boolean;
  outputConflict?:string;backConflict?:string;
};
type Book = {sheets:Sheet[];expected:Fields;locked:boolean;nextSheetId:string};
type Label = (zh:string,en:string)=>string;
type Rename = {mode:'add'|'remove'|'replace';suffix:boolean;from:string;to:string};
type Directory = {destination:string;name:string;start:string;back:string};
type Page = 'directory'|'sort'|'rename'|'cleanup';
const key=(name:string)=>name.toLocaleLowerCase('und');

function checkName(name:string,names:Set<string>,t:Label){
  if(!name.trim())throw new Error(t('工作表名称不能为空','Sheet names cannot be empty'));
  const issue = worksheetNameIssue(name);
  if(issue==='length')throw new Error(t('名称不能超过 31 个字符','Limit names to 31 characters')+' · '+name);
  if(issue==='characters' || /[\u0000-\u001f]/u.test(name))
    throw new Error(t('工作表名称包含禁用字符','Invalid characters in sheet name')+' · '+name);
  if(names.has(key(name)))throw new Error(t('工作表名称重复','Duplicate sheet name')+' · '+name);
  names.add(key(name));
}
export function renamePreview(sheets:Sheet[],{mode,suffix,from,to}:Rename){
  return sheets.map(s=>{
    if(s.unavailable)return s.name;
    if(mode==='add')return suffix?s.name+to:to+s.name;
    return from?s.name.split(from).join(mode==='remove'?'':to):s.name;
  });
}
export function renamePlan(sheets:Sheet[],preview:string[],t:Label){
  const reserved=new Set<string>();
  for(const name of preview)checkName(name,reserved,t);
  // Move a name's current owner first. Break a cycle through a private name
  // within the same transaction, keeping all formula rewrites on sheet IDs.
  const current=new Map(sheets.map(s=>[key(s.name),s.id]));
  const pending=new Map<string,Sheet&{target:string}>();
  sheets.forEach((s,i)=>{if(s.name!==preview[i])pending.set(s.id,{...s,target:itemAt(preview, i)})});
  const commands:Fields[]=[];
  let suffix=0;
  while(pending.size){
    let item=Array.from(pending.values()).find(s=>!current.has(key(s.target))||current.get(key(s.target))===s.id);
    let name:string;
    if(item){name=item.target;pending.delete(item.id)}
    else {
      const next=pending.values().next();
      if(next.done)break;
      item=next.value;
      do name='_Mokrew_'+(++suffix);while(current.has(key(name))||reserved.has(key(name)));
    }
    commands.push({kind:'workbook.renameSheet',sheetId:item.id,name});
    current.delete(key(item.name));current.set(key(name),item.id);item.name=name;
  }
  return commands;
}
export function sortPlan(sheets:Sheet[],order:Sheet[]){
  const current=sheets.map(s=>s.id),commands:Fields[]=[];
  order.forEach(({id},position)=>{
    const index=current.indexOf(id);
    if(index===position)return;
    current.splice(index,1);current.splice(position,0,id);
    commands.push({kind:'workbook.moveSheet',sheetId:id,position});
  });
  return commands;
}
export function blankCandidates(sheets:Sheet[],active:string){
  const visible=sheets.filter(s=>s.visible);
  const keep=visible.every(s=>s.blank)?(visible.find(s=>s.id===active)??visible[0]):undefined;
  return visible.filter(s=>s.blank&&s!==keep);
}
export function directoryPlan(book:Book,options:Directory,t:Label){
  const {destination,back}=options;
  const target=book.sheets.find(s=>s.id===destination);
  const id=target?.id??book.nextSheetId,name=target?.name??options.name;
  if(destination&&(!target?.visible||target.unavailable))throw new Error(t('目录位置不可用','Destination unavailable'));
  if(!target)checkName(name,new Set(book.sheets.map(s=>key(s.name))),t);
  const entries=book.sheets.filter(s=>s.visible&&s.id!==id);
  if(!entries.length)throw new Error(t('没有可列出的其他工作表','No other visible worksheets'));
  const start=sheetAddress(options.start),point=sheetAddress(back);
  if(!start||start.row+entries.length>sheetLimits.rows||back&&!point)
    throw new Error(t('请输入有效的单元格地址，确保目录未超出工作表','Enter valid cells and keep the directory within the worksheet'));
  const conflicts:string[]=[];
  if(target?.outputConflict)conflicts.push(name+'!'+target.outputConflict);
  if(target?.protectedSheet)conflicts.push(name);
  if(point)for(const s of entries){
    if(s.backConflict)conflicts.push(s.name+'!'+s.backConflict);
    else if(s.protectedSheet||s.unavailable)conflicts.push(s.name);
  }
  if(conflicts.length)throw new Error(t('以下位置已占用或受保护，请更换位置','These locations are occupied or protected')+' · '+conflicts.join('、'));
  const ref=(line:number)=>sheetColumn(start.column)+(start.row+line);
  const location=(sheet:string,cell:string)=>"'"+sheet.replaceAll("'","''")+"'!"+cell;
  const commands:Fields[]=[];
  if(!target)commands.push({kind:'workbook.addSheet',name});
  commands.push({kind:'sheet.setRange',sheet:id,startCell:ref(0),values:[[t('工作表目录','Worksheet directory')],...entries.map(s=>[s.name])]});
  entries.forEach((s,index)=>{
    commands.push({kind:'sheet.setHyperlink',sheetId:id,range:ref(index+1),location:location(s.name,'A1')});
    if(point){
      const cell=sheetColumn(point.column)+point.row;
      commands.push({kind:'sheet.setCell',sheet:s.id,cell,value:t('返回目录','Back to directory')},
        {kind:'sheet.setHyperlink',sheetId:s.id,range:cell,location:location(name,ref(index+1))});
    }
  });
  return commands;
}

export function sheetOrganizeTools(tools:OfficeTools,active:()=>SheetSelection|undefined,read:(request:Fields)=>Promise<Fields>,
  batch:(commands:Fields[])=>Promise<void>):MenuAction[]{
  const t:Label=(zh,en)=>tools.label([zh,en]);
  const load=async(fields:Fields={})=>{
    const result=await read({view:'sheet-organization',...fields});
    const book=result.content??result;
    if(!isOrganization(book))throw new Error(t('工作表列表不可用','Worksheet list unavailable'));
    return book;
  };
  async function open(page:Page,title:string){
    const selection=active();
    if(!selection)throw new Error(t('请选择工作表','Select a worksheet'));
    const book=await load(),{sheets}=book;
    const dialog=element('dialog','sheet-settings sheet-local-dialog');
    dialog.setAttribute('aria-label',title);
    dialog.style.inlineSize='min(480px,94vw)';
    const body=element('div','sheet-local-body'),status=element('div','muted');
    status.setAttribute('role','status');status.style.overflowWrap='anywhere';
    const actions=element('div','sheet-settings-actions');
    const confirm=button(tools.app.tr('confirm'),()=>void submit(),undefined,'primary-button');
    const cancel=button(tools.app.tr('cancel'),()=>dialog.close());
    const preview=element('div');preview.style.maxHeight='32vh';preview.style.overflowY='auto';
    let commands:Fields[]=[],request=0,busy=false;
    const message=(error:unknown)=>{status.textContent=error instanceof Error?error.message:String(error)};
    async function submit(){
      if(busy||!commands.length)return;
      busy=true;confirm.disabled=cancel.disabled=true;body.inert=true;
      try {
        await load({expected:book.expected});
        if(dialog.open){await batch(commands);dialog.close()}
      }catch(error){message(error)}
      finally{busy=false;confirm.disabled=cancel.disabled=false;body.inert=false}
    }
    function plan(build:()=>Fields[],note=''){
      commands=[];confirm.disabled=true;
      try{
        if(book.locked)throw new Error(t('工作簿结构已受保护','Workbook structure is protected'));
        const result=build();
        if(result.length>1000)throw new Error(t('超过单次 1000 条编辑的限制，请减少操作范围','The operation exceeds the limit of 1,000 edits per batch'));
        commands=result;confirm.disabled=!commands.length;
        status.textContent=note;
      }catch(error){message(error)}
    }
    const select=(label:string,items:string[][])=>{
      const control=element('select');control.setAttribute('aria-label',label);
      for(const [id,caption] of items)control.append(new Option(caption,id));
      body.append(field(label,control));
      return control;
    };
    const checkbox=(caption:string,control:HTMLInputElement)=>{
      const label=element('label');
      label.style.display='flex';label.style.alignItems='center';label.style.gap='6px';
      label.style.overflowWrap='anywhere';label.append(control,element('span','',caption));return label;
    };
    const table=(rows:string[][])=>{
      const grid=element('table','sheet-range-preview');
      for(const row of rows){
        const line=grid.insertRow();
        for(const value of row){const cell=line.insertCell();cell.textContent=cell.title=value}
      }
      preview.replaceChildren(grid);
    };
    if(page==='cleanup'){
      const candidates=blankCandidates(sheets,selection.sheet);
      const checked=candidates.map(s=>{
        const box=input(s.name,'','checkbox');box.checked=true;
        preview.append(checkbox(s.name,box));
        return {s,box};
      });
      const refresh=()=>{
        const chosen=checked.filter(c=>c.box.checked);
        plan(()=>chosen.map(({s})=>({kind:'workbook.deleteSheet',sheetId:s.id})),candidates.length?
          t('已选空白工作表','Selected empty worksheets')+' '+chosen.length+' / '+candidates.length:
          t('当前暂无发现空白工作表','No empty worksheets to delete'));
      };
      preview.onchange=refresh;refresh();
    }else if(page==='sort'){
      let order=[...sheets];
      const list=element('select');list.size=Math.min(10,Math.max(4,sheets.length));
      list.setAttribute('aria-label',t('工作表顺序','Worksheet order'));
      const controls=element('div','sheet-settings-actions');
      const up=button(t('上移','Move up'),()=>move(-1)),down=button(t('下移','Move down'),()=>move(1));
      const update=()=>{up.disabled=list.selectedIndex<=0;down.disabled=list.selectedIndex>=order.length-1};
      const refresh=(id=list.value)=>{
        list.replaceChildren(...order.map(s=>new Option(s.name,s.id)));
        list.value=id;update();plan(()=>sortPlan(sheets,order));
      };
      const move=(delta:number)=>{
        const index=list.selectedIndex;
        order.splice(index+delta,0,...order.splice(index,1));refresh();
      };
      const sort=(direction:number)=>{
        const collator=new Intl.Collator(tools.app.language,{numeric:true,sensitivity:'base'});
        order.sort((a,b)=>direction*collator.compare(a.name,b.name));refresh();
      };
      controls.append(up,down,button(t('升序','Ascending'),()=>sort(1)),button(t('降序','Descending'),()=>sort(-1)),
        button(t('重置','Reset'),()=>{order=[...sheets];refresh(selection.sheet)}));
      list.onchange=update;body.append(list,controls);refresh(selection.sheet);
    }else if(page==='rename'){
      const tabs=element('div','sheet-settings-tabs');
      tabs.setAttribute('role','tablist');body.append(tabs);
      const position=select(t('添加位置','Position'),[['before',t('名称前','Before name')],['after',t('名称后','After name')]]);
      const from=input(t('查找内容','Find text')),to=input(t('输入内容','Text'));
      body.append(field(from.placeholder,from),field(to.placeholder,to));
      let mode:Rename['mode']='add';
      const refresh=()=>{
        for(const tab of tabs.children)tab.setAttribute('aria-selected',String((tab as HTMLElement).dataset.mode===mode));
        if(position.parentElement)position.parentElement.hidden=mode!=='add';if(from.parentElement)from.parentElement.hidden=mode==='add';if(to.parentElement)to.parentElement.hidden=mode==='remove';
        const names=renamePreview(sheets,{mode,suffix:position.value==='after',from:from.value,to:to.value});
        table([[t('原名称','Current name'),t('新名称','New name')],...sheets.map((s,i)=>[s.name,itemAt(names, i)])]);
        plan(()=>renamePlan(sheets,names,t));
      };
      for(const [value,caption] of [['add',t('添加','Add')],['remove',t('删除','Remove')],['replace',t('替换','Replace')]] as const){
        const tab=button(caption,()=>{mode=value;refresh()});
        tab.setAttribute('role','tab');tab.dataset.mode=value;tabs.append(tab);
      }
      body.oninput=refresh;refresh();
    }else{
      const destination=select(t('保存位置','Destination'),[['',t('新工作表','New worksheet')],
        ...sheets.filter(s=>s.visible&&!s.unavailable).map(s=>[s.id,s.name])]);
      const taken=new Set(sheets.map(s=>key(s.name)));
      let index=1;while(taken.has('sheet'+index))index++;
      const name=input(t('工作表名','Worksheet name'),'Sheet'+index);
      const start=input(t('目录起始单元格','Directory start'),selection.cell);
      const addBack=input(t('添加返回目录链接','Add back links'),'','checkbox');addBack.checked=true;
      const back=input(t('返回链接位置','Back link cell'),'$A$1');
      body.append(field(name.placeholder,name),field(start.placeholder,start),
        checkbox(addBack.placeholder,addBack),field(back.placeholder,back));
      const refresh=async()=>{
        const ticket=++request;
        if(name.parentElement)name.parentElement.hidden=!!destination.value;if(start.parentElement)start.parentElement.hidden=!destination.value;
        if(back.parentElement)back.parentElement.hidden=!addBack.checked;
        const options={destination:destination.value,name:name.value,start:destination.value?start.value:'A1',back:addBack.checked?back.value:''};
        commands=[];confirm.disabled=true;
        table(sheets.filter(s=>s.visible&&s.id!==destination.value).map(s=>[s.name,s.name+'!A1']));
        try{
          const snapshot=await load({...options,expected:book.expected});
          if(ticket===request)plan(()=>directoryPlan(snapshot,options,t));
        }catch(error){if(ticket===request)message(error)}
      };
      body.oninput=()=>void refresh();void refresh();
    }
    actions.append(cancel,confirm);
    dialog.append(element('strong','',title),body,preview,status,actions);
    dialog.onclose=()=>{request++;dialog.remove()};
    dialog.oncancel=event=>{if(busy)event.preventDefault()};
    document.body.append(dialog);dialog.showModal();
  }
  const item=(page:Page,label:string):MenuAction=>({label,run:()=>tools.app.act(()=>open(page,label))});
  return [item('directory',t('创建表格目录','Create worksheet directory')),item('sort',t('工作表排序','Sort worksheets')),
    item('rename',t('批量改名','Rename worksheets')),item('cleanup',t('删除空白表','Delete empty worksheets'))];
}
